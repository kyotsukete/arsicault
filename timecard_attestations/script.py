import requests
import openpyxl
from openpyxl import Workbook
from datetime import datetime, timedelta
import pytz

# Configuration
SQUARE_ACCESS_TOKEN = "EAAAl_2h87fUIYMoX2bIgL0AkZzXfmfVOPw2EIJDwEJpoVKf0q-qh44x2R1WHdLK"
SQUARE_API_VERSION = "2024-12-18"
OUTPUT_FILE = f"timecards_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

# Use sandbox URL for testing, production URL for live
USE_SANDBOX = False  # Set to True if using sandbox token
BASE_URL = "https://connect.squareupsandbox.com" if USE_SANDBOX else "https://connect.squareup.com"

# Date range for timecard search (default: last 7 days, excluding today)
DAYS_BACK = 7
START_DATE = (datetime.now() - timedelta(days=DAYS_BACK)).isoformat() + "Z"
# Set END_DATE to end of yesterday (23:59:59) to exclude today
END_DATE = (datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)).isoformat() + "Z"

def test_connection():
    """Test API connection by fetching locations"""
    url = f"{BASE_URL}/v2/locations"
    headers = {
        "Square-Version": SQUARE_API_VERSION,
        "Authorization": f"Bearer {SQUARE_ACCESS_TOKEN}",
        "Content-Type": "application/json"
    }
    
    print("Testing API connection...")
    response = requests.get(url, headers=headers)
    
    if response.status_code == 200:
        print("✓ API connection successful")
        locations = response.json().get("locations", [])
        print(f"✓ Found {len(locations)} location(s)")
        return True
    else:
        print(f"✗ API connection failed: {response.status_code}")
        print(f"Response: {response.text}")
        return False

def get_team_members():
    """Fetch all team members from Square API"""
    url = f"{BASE_URL}/v2/team-members/search"
    headers = {
        "Square-Version": SQUARE_API_VERSION,
        "Authorization": f"Bearer {SQUARE_ACCESS_TOKEN}",
        "Content-Type": "application/json"
    }
    
    all_team_members = {}
    cursor = None
    
    print("\nFetching team members...")
    
    while True:
        body = {"limit": 100}
        if cursor:
            body["cursor"] = cursor
        
        response = requests.post(url, headers=headers, json=body)
        
        if response.status_code != 200:
            print(f"✗ Error fetching team members: {response.status_code}")
            print(f"Response: {response.text}")
            return None
        
        data = response.json()
        team_members = data.get("team_members", [])
        
        # Store team members in a dictionary by ID for easy lookup
        for member in team_members:
            member_id = member.get("id")
            all_team_members[member_id] = {
                "first_name": member.get("given_name", ""),
                "last_name": member.get("family_name", ""),
                "email": member.get("email_address", ""),
                "status": member.get("status", "")
            }
        
        print(f"  Retrieved {len(team_members)} team members...")
        
        cursor = data.get("cursor")
        if not cursor:
            break
    
    return all_team_members

def get_timecards(team_members):
    """Fetch timecards (shifts) from Square API"""
    url = f"{BASE_URL}/v2/labor/shifts/search"
    headers = {
        "Square-Version": SQUARE_API_VERSION,
        "Authorization": f"Bearer {SQUARE_ACCESS_TOKEN}",
        "Content-Type": "application/json"
    }
    
    all_shifts = []
    cursor = None
    
    print(f"\nFetching timecards from {START_DATE} to {END_DATE}...")
    
    while True:
        body = {
            "query": {
                "filter": {
                    "start": {
                        "start_at": START_DATE,
                        "end_at": END_DATE
                    }
                }
            },
            "limit": 100
        }
        
        if cursor:
            body["cursor"] = cursor
        
        response = requests.post(url, headers=headers, json=body)
        
        if response.status_code != 200:
            print(f"✗ Error fetching shifts: {response.status_code}")
            print(f"Response: {response.text}")
            return None
        
        data = response.json()
        shifts = data.get("shifts", [])
        all_shifts.extend(shifts)
        
        print(f"  Retrieved {len(shifts)} shifts...")
        
        cursor = data.get("cursor")
        if not cursor:
            break
    
    return all_shifts

def format_datetime(iso_string):
    """Convert ISO 8601 datetime string to readable format"""
    if not iso_string:
        return ""
    try:
        dt = datetime.fromisoformat(iso_string.replace("Z", "+00:00"))
        return dt.strftime("%Y-%m-%d %I:%M %p")
    except:
        return iso_string

def write_to_excel(team_members, shifts):
    """Write timecard data to Excel file"""
    wb = Workbook()
    ws = wb.active
    ws.title = "Timecards"
    
    # Write headers
    headers = [
        "First Name", 
        "Last Name", 
        "Shift Start Time",
        "Shift End Time",
        "Shift Duration (hours)",
        "Break Start Time",
        "Break End Time",
        "Break Duration (min)",
        "Break After 5 Hours?",
        "Employee ID",
        "Shift ID"
    ]
    ws.append(headers)
    
    # Make headers bold
    for cell in ws[1]:
        cell.font = openpyxl.styles.Font(bold=True)
    
    # Prepare data rows for sorting
    data_rows = []
    
    # Write shift data
    for shift in shifts:
        team_member_id = shift.get("team_member_id", "")
        member_info = team_members.get(team_member_id, {})
        
        first_name = member_info.get("first_name", "Unknown")
        last_name = member_info.get("last_name", "Unknown")
        
        shift_start = format_datetime(shift.get("start_at", ""))
        shift_end = format_datetime(shift.get("end_at", ""))
        shift_id = shift.get("id", "")
        
        # Calculate shift duration in hours
        shift_duration = ""
        if shift.get("start_at") and shift.get("end_at"):
            try:
                start = datetime.fromisoformat(shift.get("start_at").replace("Z", "+00:00"))
                end = datetime.fromisoformat(shift.get("end_at").replace("Z", "+00:00"))
                duration_hours = (end - start).total_seconds() / 3600
                shift_duration = f"{duration_hours:.2f}"
            except:
                pass
        
        # Get break information
        breaks = shift.get("breaks", [])
        
        if breaks:
            # Write a row for each break
            for break_info in breaks:
                if break_info.get("is_paid") == False:  # Only unpaid breaks
                    break_start = format_datetime(break_info.get("start_at", ""))
                    break_end = format_datetime(break_info.get("end_at", ""))
                    
                    # Calculate break duration in minutes
                    break_duration = ""
                    if break_info.get("start_at") and break_info.get("end_at"):
                        try:
                            start = datetime.fromisoformat(break_info.get("start_at").replace("Z", "+00:00"))
                            end = datetime.fromisoformat(break_info.get("end_at").replace("Z", "+00:00"))
                            duration = (end - start).total_seconds() / 60
                            break_duration = f"{int(duration)}"
                        except:
                            pass
                    
                    # Check if break started after 5 hours
                    break_after_5hrs = ""
                    if shift.get("start_at") and break_info.get("start_at"):
                        try:
                            shift_start_dt = datetime.fromisoformat(shift.get("start_at").replace("Z", "+00:00"))
                            break_start_dt = datetime.fromisoformat(break_info.get("start_at").replace("Z", "+00:00"))
                            hours_elapsed = (break_start_dt - shift_start_dt).total_seconds() / 3600
                            break_after_5hrs = "YES" if hours_elapsed > 5 else "NO"
                        except:
                            pass
                    
                    data_rows.append([
                        first_name,
                        last_name,
                        shift_start,
                        shift_end,
                        shift_duration,
                        break_start,
                        break_end,
                        break_duration,
                        break_after_5hrs,
                        team_member_id,
                        shift_id
                    ])
        else:
            # No breaks - write shift info with empty break columns
            data_rows.append([
                first_name,
                last_name,
                shift_start,
                shift_end,
                shift_duration,
                "",  # No break start
                "",  # No break end
                "",  # No break duration
                "",  # No break after 5 hours check
                team_member_id,
                shift_id
            ])
    
    # Sort data rows by first name (alphabetically)
    data_rows.sort(key=lambda row: row[0].lower())
    
    # Write sorted data to worksheet
    for row in data_rows:
        ws.append(row)
    
    # Auto-adjust column widths
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(cell.value)
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[column_letter].width = adjusted_width
    
    # Save the workbook
    wb.save(OUTPUT_FILE)
    print(f"\n✓ Successfully saved timecard data to {OUTPUT_FILE}")

def main():
    print("=" * 60)
    print("Square Timecards to Excel Exporter")
    print("=" * 60)
    
    # Test connection first
    if not test_connection():
        print("\n⚠ Please fix the connection issues above before continuing")
        return
    
    # Fetch team members
    team_members = get_team_members()
    if team_members is None:
        print("\n✗ Failed to fetch team members")
        return
    
    print(f"✓ Found {len(team_members)} team members")
    
    # Fetch timecards
    shifts = get_timecards(team_members)
    if shifts is None:
        print("\n✗ Failed to fetch timecards")
        return
    
    if len(shifts) == 0:
        print("\n⚠ No timecards found in the specified date range")
        print(f"   Searched from {START_DATE} to {END_DATE}")
        return
    
    print(f"✓ Found {len(shifts)} shifts")
    
    # Write to Excel
    print("\nWriting to Excel file...")
    write_to_excel(team_members, shifts)
    print("\n✓ Done!")
    print(f"\nExported data for the last {DAYS_BACK} days")

if __name__ == "__main__":
    main()
