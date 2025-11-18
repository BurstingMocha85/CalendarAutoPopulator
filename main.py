import openpyxl
from openpyxl import Workbook, load_workbook
import datetime
import os.path
import re

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

# Modified scope to allow calendar write access
SCOPES = ["https://www.googleapis.com/auth/calendar"]

def parse_meeting_pattern(meeting_pattern):
    """Parse meeting pattern like 'Monday/Wednesday/Friday | 12:00 PM - 1:50 PM | ART 127'"""
    if not meeting_pattern or meeting_pattern == "Online":
        return None, None, None, None
    
    parts = meeting_pattern.split('|')
    if len(parts) < 2:
        return None, None, None, None
    
    days_str = parts[0].strip()
    time_str = parts[1].strip()
    location = parts[2].strip() if len(parts) > 2 else ""
    
    # Parse days
    day_map = {
        'Monday': 'MO', 'Tuesday': 'TU', 'Wednesday': 'WE',
        'Thursday': 'TH', 'Friday': 'FR', 'Saturday': 'SA', 'Sunday': 'SU'
    }
    days = []
    for day_name, day_code in day_map.items():
        if day_name in days_str:
            days.append(day_code)
    
    # Parse times
    time_match = re.search(r'(\d{1,2}):(\d{2})\s*(AM|PM)\s*-\s*(\d{1,2}):(\d{2})\s*(AM|PM)', time_str)
    if not time_match:
        return None, None, None, None
    
    start_hour = int(time_match.group(1))
    start_min = int(time_match.group(2))
    start_period = time_match.group(3)
    end_hour = int(time_match.group(4))
    end_min = int(time_match.group(5))
    end_period = time_match.group(6)
    
    # Convert to 24-hour format
    if start_period == 'PM' and start_hour != 12:
        start_hour += 12
    elif start_period == 'AM' and start_hour == 12:
        start_hour = 0
        
    if end_period == 'PM' and end_hour != 12:
        end_hour += 12
    elif end_period == 'AM' and end_hour == 12:
        end_hour = 0
    
    return days, (start_hour, start_min), (end_hour, end_min), location

# Load Excel data
data = load_workbook('excel_files/View_My_Courses.xlsx')
sheet = data.active

# Extract courses as a list of dictionaries
courses = []
headers = []

# Get headers from row 3
for cell in sheet[3]:
    if cell.value:
        headers.append(cell.value)

# Get course data from rows 4 onwards
for row in sheet.iter_rows(min_row=4, max_row=sheet.max_row):
    course = {}
    for idx, cell in enumerate(row):
        if idx < len(headers):
            course[headers[idx]] = cell.value
    # Only add if course has a name
    if course.get('Course Listing'):
        courses.append(course)

print(f"Found {len(courses)} courses")

# Google Calendar authentication
creds = None
if os.path.exists("token.json"):
    creds = Credentials.from_authorized_user_file("token.json", SCOPES)

if not creds or not creds.valid:
    if creds and creds.expired and creds.refresh_token:
        creds.refresh(Request())
    else:
        flow = InstalledAppFlow.from_client_secrets_file(
            "credentials.json", SCOPES
        )
        creds = flow.run_local_server(port=0)
    with open("token.json", "w") as token:
        token.write(creds.to_json())

try:
    service = build("calendar", "v3", credentials=creds)

    # Create events for each course
    for course in courses:
        course_name = course.get('Course Listing', 'Unknown Course')
        section = course.get('Section', '')
        instructor = course.get('Instructor', 'TBA')
        meeting_pattern = course.get('Meeting Patterns', '')
        delivery_mode = course.get('Delivery Mode', '')
        start_date_str = course.get('Start Date', '')
        end_date_str = course.get('End Date', '')
        
        print(f"\nProcessing: {course_name}")
        
        # Parse dates
        try:
            # Assuming dates are in format like "8/18/2025"
            if start_date_str and isinstance(start_date_str, str):
                start_date = datetime.datetime.strptime(start_date_str, '%m/%d/%Y').date()
            elif isinstance(start_date_str, datetime.datetime):
                start_date = start_date_str.date()
            else:
                start_date = datetime.date.today()
                
            if end_date_str and isinstance(end_date_str, str):
                end_date = datetime.datetime.strptime(end_date_str, '%m/%d/%Y').date()
            elif isinstance(end_date_str, datetime.datetime):
                end_date = end_date_str.date()
            else:
                end_date = start_date + datetime.timedelta(days=120)
        except:
            start_date = datetime.date.today()
            end_date = start_date + datetime.timedelta(days=120)
        
        # Parse meeting pattern
        days, start_time, end_time, location = parse_meeting_pattern(meeting_pattern)
        
        # Build event description
        description = f"Section: {section}\n"
        if instructor:
            description += f"Instructor: {instructor}\n"
        if delivery_mode:
            description += f"Delivery Mode: {delivery_mode}\n"
        if meeting_pattern:
            description += f"Meeting: {meeting_pattern}"
        
        # Create event
        event = {
            'summary': f"{course_name}",
            'description': description,
            'location': location if location else "",
        }
        
        # If we have meeting times, create recurring event
        if days and start_time and end_time:
            # Find first occurrence of the first day
            first_day_map = {'MO': 0, 'TU': 1, 'WE': 2, 'TH': 3, 'FR': 4, 'SA': 5, 'SU': 6}
            target_weekday = first_day_map.get(days[0], 0)
            
            current_date = start_date
            while current_date.weekday() != target_weekday:
                current_date += datetime.timedelta(days=1)
            
            start_datetime = datetime.datetime.combine(current_date, datetime.time(start_time[0], start_time[1]))
            end_datetime = datetime.datetime.combine(current_date, datetime.time(end_time[0], end_time[1]))
            
            event['start'] = {
                'dateTime': start_datetime.isoformat(),
                'timeZone': 'America/Chicago',
            }
            event['end'] = {
                'dateTime': end_datetime.isoformat(),
                'timeZone': 'America/Chicago',
            }
            
            # Add recurrence rule
            event['recurrence'] = [
                f'RRULE:FREQ=WEEKLY;BYDAY={",".join(days)};UNTIL={end_date.strftime("%Y%m%d")}T235959Z'
            ]
        else:
            # Create all-day event if no specific meeting times
            event['start'] = {
                'date': start_date.isoformat(),
                'timeZone': 'America/Chicago',
            }
            event['end'] = {
                'date': end_date.isoformat(),
                'timeZone': 'America/Chicago',
            }
        
        event['reminders'] = {
            'useDefault': False,
            'overrides': [
                {'method': 'popup', 'minutes': 30},
            ],
        }
        
        # Insert event into calendar
        created_event = service.events().insert(calendarId='primary', body=event).execute()
        print(f"✓ Created: {course_name}")
        print(f"  Link: {created_event.get('htmlLink')}")

    print(f"\n Successfully created {len(courses)} course event(s)!")

except HttpError as error:
    print(f"An error occurred: {error}")