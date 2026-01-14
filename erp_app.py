import streamlit as st
import gspread
from gspread.exceptions import WorksheetNotFound
from google.oauth2.service_account import Credentials
import pandas as pd
from datetime import datetime, timedelta
import re
import json
import calendar

# Import backend (optional - for enhanced conflict checking)
try:
    from booking_backend import BookingBackend
    BACKEND_AVAILABLE = True
except ImportError:
    BACKEND_AVAILABLE = False
    st.warning("⚠️ Backend module not available. Install with: pip install openpyxl")

# Page configuration
st.set_page_config(
    page_title="Vehicle Booking ERP System",
    page_icon="🚗",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Google Sheets configuration
SCOPE = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]

SPREADSHEET_ID = "1EscbzBbn9SJ2ydjAIJZGa76sIMBxVxk1aEwkz7uRp3c"
BOOKING_DATA_SHEET = "Booking_Data"
CALENDAR_VIEW_SHEET = "Calendar_View"
VEHICLE_DATA_SHEET = "Vehicle_Data"

# Initialize session state
if 'selected_date' not in st.session_state:
    st.session_state.selected_date = None
if 'selected_vehicle' not in st.session_state:
    st.session_state.selected_vehicle = None
if 'edit_booking_id' not in st.session_state:
    st.session_state.edit_booking_id = None
if 'hover_info' not in st.session_state:
    st.session_state.hover_info = None
if 'refresh_key' not in st.session_state:
    st.session_state.refresh_key = 0
if 'booking_submitted' not in st.session_state:
    st.session_state.booking_submitted = False
if 'last_booking_id' not in st.session_state:
    st.session_state.last_booking_id = None
if 'last_booking_action' not in st.session_state:
    st.session_state.last_booking_action = None
if 'form_cleared' not in st.session_state:
    st.session_state.form_cleared = False
if 'form_selected_vehicle_id' not in st.session_state:
    st.session_state.form_selected_vehicle_id = None

@st.cache_resource
def init_google_sheets():
    """Initialize Google Sheets connection"""
    try:
        try:
            if hasattr(st, 'secrets') and 'gcp_service_account' in st.secrets:
                creds_dict = st.secrets['gcp_service_account']
                creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPE)
                client = gspread.authorize(creds)
                return client
        except:
            pass
        
        import os
        creds_path = "credentials.json"
        if not os.path.exists(creds_path):
            raise FileNotFoundError(f"credentials.json not found in {os.getcwd()}")
        
        creds = Credentials.from_service_account_file(creds_path, scopes=SCOPE)
        client = gspread.authorize(creds)
        return client
    except Exception as e:
        st.error(f"❌ Error initializing Google Sheets: {str(e)}")
        return None

def get_or_create_sheet(client, sheet_name):
    """Get existing sheet or create if it doesn't exist"""
    try:
        spreadsheet = client.open_by_key(SPREADSHEET_ID)
        
        # Get all sheet names to check what exists
        all_sheets = [sheet.title for sheet in spreadsheet.worksheets()]
        
        # Debug: Show available sheets (only in error cases)
        debug_info = f"Available sheets: {', '.join(all_sheets)}"
        
        # Try exact match first
        if sheet_name in all_sheets:
            try:
                worksheet = spreadsheet.worksheet(sheet_name)
                return worksheet
            except Exception as e:
                st.error(f"Error accessing existing sheet '{sheet_name}': {str(e)}")
                st.info(debug_info)
                return None
        
        # Try case-insensitive match
        matching_sheet = None
        for sheet_title in all_sheets:
            if sheet_title.strip().lower() == sheet_name.strip().lower():
                matching_sheet = sheet_title
                break
        
        if matching_sheet:
            try:
                worksheet = spreadsheet.worksheet(matching_sheet)
                st.info(f"ℹ️ Using sheet '{matching_sheet}' (case-insensitive match for '{sheet_name}')")
                return worksheet
            except Exception as e:
                st.error(f"Error accessing sheet '{matching_sheet}': {str(e)}")
                return None
        
        # Sheet doesn't exist, create it
        try:
            worksheet = spreadsheet.add_worksheet(title=sheet_name, rows=1000, cols=26)
            st.success(f"✅ Created new sheet: '{sheet_name}'")
            return worksheet
        except Exception as create_error:
            error_str = str(create_error).lower()
            if "already exists" in error_str or "addsheet" in error_str:
                # Sheet was created between check and creation, try to get it
                try:
                    worksheet = spreadsheet.worksheet(sheet_name)
                    return worksheet
                except:
                    # Try case-insensitive again
                    for sheet_title in all_sheets:
                        if sheet_title.strip().lower() == sheet_name.strip().lower():
                            try:
                                return spreadsheet.worksheet(sheet_title)
                            except:
                                pass
                    st.error(f"Sheet '{sheet_name}' exists but cannot be accessed.")
                    st.info(debug_info)
                    return None
            else:
                st.error(f"Could not create sheet '{sheet_name}': {str(create_error)}")
                st.info(debug_info)
                return None
                
    except Exception as e:
        error_msg = str(e)
        st.error(f"Error with sheet '{sheet_name}': {error_msg}")
        # Try to show available sheets for debugging
        try:
            spreadsheet = client.open_by_key(SPREADSHEET_ID)
            all_sheets = [sheet.title for sheet in spreadsheet.worksheets()]
            st.info(f"Available sheets in spreadsheet: {', '.join(all_sheets)}")
        except:
            pass
        return None

def get_vehicle_data(client):
    """Get vehicle data from Vehicle_Data sheet"""
    try:
        worksheet = get_or_create_sheet(client, VEHICLE_DATA_SHEET)
        if not worksheet:
            return pd.DataFrame(columns=['Vehicle_ID', 'Model']), {}
        
        # Get all records
        records = worksheet.get_all_records()
        
        if not records:
            return pd.DataFrame(columns=['Vehicle_ID', 'Model']), {}
        
        df = pd.DataFrame(records)
        
        # Normalize column names (handle case-insensitive matching)
        df.columns = [str(col).strip() for col in df.columns]
        
        # Find Vehicle_ID and Model columns (case-insensitive)
        vehicle_id_col = None
        model_col = None
        
        for col in df.columns:
            col_lower = col.lower().strip()
            if 'vehicle_id' in col_lower or 'vehicle id' in col_lower or 'vehicleid' in col_lower:
                vehicle_id_col = col
            if 'model' in col_lower:
                model_col = col
        
        # If columns not found, return empty
        if not vehicle_id_col or not model_col:
            return pd.DataFrame(columns=['Vehicle_ID', 'Model']), {}
        
        # Rename columns to standard format
        df = df.rename(columns={vehicle_id_col: 'Vehicle_ID', model_col: 'Model'})
        
        # Filter out empty rows
        df = df[df['Vehicle_ID'].notna() & (df['Vehicle_ID'] != '')]
        
        # Convert to string and strip whitespace
        df['Vehicle_ID'] = df['Vehicle_ID'].astype(str).str.strip()
        df['Model'] = df['Model'].astype(str).str.strip()
        
        # Remove rows where Vehicle_ID is empty after cleaning
        df = df[df['Vehicle_ID'] != '']
        
        # Create a dictionary for quick lookup: {Vehicle_ID: Model}
        vehicle_dict = {}
        for idx, row in df.iterrows():
            vid = str(row['Vehicle_ID']).strip()
            model = str(row['Model']).strip()
            if vid:  # Only add non-empty Vehicle IDs
                vehicle_dict[vid] = model
        
        return df, vehicle_dict
    except Exception as e:
        # Return empty on error (don't show error on every render)
        return pd.DataFrame(columns=['Vehicle_ID', 'Model']), {}

def get_booking_data(client):
    """Get all booking data from Booking_Data sheet"""
    try:
        worksheet = get_or_create_sheet(client, BOOKING_DATA_SHEET)
        if not worksheet:
            return pd.DataFrame()
        
        # Ensure headers exist
        all_values = worksheet.get_all_values()
        expected_headers = [
            'Booking_ID', 'Model', 'Vehicle_ID', 'From_Date', 'To_Date',
            'Next_Free_Date', 'Trip From', 'Trip To', 'Customer', 'Mobile', 'Status'
        ]
        
        if not all_values or len(all_values) == 0:
            # Empty sheet, add headers
            worksheet.append_row(expected_headers)
            return pd.DataFrame(columns=expected_headers)
        
        # Check if first row is headers or data
        if len(all_values) == 1:
            # Only one row - check if it's headers
            existing_headers = [str(h).strip() for h in all_values[0]]
            # Check if it matches expected headers (case-insensitive)
            existing_lower = [h.lower() for h in existing_headers]
            expected_lower = [h.lower() for h in expected_headers]
            
            if existing_lower == expected_lower:
                # Headers match, no data
                return pd.DataFrame(columns=expected_headers)
            else:
                # Headers don't match - might be data row, add headers
                worksheet.insert_row(expected_headers, 1)
                return pd.DataFrame(columns=expected_headers)
        
        # Try to get records (assumes first row is headers)
        try:
            data = worksheet.get_all_records()
            df = pd.DataFrame(data)
            
            # If DataFrame is empty, return with proper structure
            if df.empty:
                return pd.DataFrame(columns=expected_headers)
            
            # Normalize column names (strip whitespace, handle case)
            df.columns = [str(col).strip() for col in df.columns]
            
            # Check if we have the required columns (case-insensitive)
            df_lower_cols = {col.lower(): col for col in df.columns}
            expected_lower = {col.lower(): col for col in expected_headers}
            
            # Rename columns to match expected format
            column_mapping = {}
            for expected_col in expected_headers:
                expected_lower_key = expected_col.lower()
                if expected_lower_key in df_lower_cols:
                    actual_col = df_lower_cols[expected_lower_key]
                    if actual_col != expected_col:
                        column_mapping[actual_col] = expected_col
            
            if column_mapping:
                df = df.rename(columns=column_mapping)
            
            # Check if Vehicle_ID column exists after mapping
            if 'Vehicle_ID' not in df.columns:
                # Try manual parsing
                if len(all_values) > 1:
                    headers = [str(h).strip() for h in all_values[0]]
                    # Normalize headers
                    header_mapping = {}
                    for i, header in enumerate(headers):
                        header_lower = header.lower()
                        for expected in expected_headers:
                            if expected.lower() == header_lower:
                                header_mapping[i] = expected
                                break
                    
                    # Create DataFrame with normalized headers
                    data_rows = all_values[1:]
                    normalized_headers = []
                    for i, h in enumerate(headers):
                        if i in header_mapping:
                            normalized_headers.append(header_mapping[i])
                        else:
                            normalized_headers.append(h)
                    
                    df = pd.DataFrame(data_rows, columns=normalized_headers)
                    
                    # Ensure all expected columns exist
                    for col in expected_headers:
                        if col not in df.columns:
                            df[col] = ''
                else:
                    return pd.DataFrame(columns=expected_headers)
            
            # Ensure all expected columns exist, fill missing with empty strings
            for col in expected_headers:
                if col not in df.columns:
                    df[col] = ''
            
            return df
            
        except Exception as e:
            # If get_all_records fails, try manual parsing
            if len(all_values) > 1:
                # Use first row as headers
                headers = [str(h).strip() for h in all_values[0]]
                data_rows = all_values[1:]
                
                # Try to map headers to expected format
                normalized_headers = []
                for h in headers:
                    h_lower = h.lower()
                    matched = False
                    for expected in expected_headers:
                        if expected.lower() == h_lower:
                            normalized_headers.append(expected)
                            matched = True
                            break
                    if not matched:
                        normalized_headers.append(h)
                
                df = pd.DataFrame(data_rows, columns=normalized_headers)
                
                # Ensure all expected columns exist
                for col in expected_headers:
                    if col not in df.columns:
                        df[col] = ''
                
                return df
            else:
                return pd.DataFrame(columns=expected_headers)
                
    except Exception as e:
        st.error(f"Error reading booking data: {str(e)}")
        return pd.DataFrame(columns=['Booking_ID', 'Model', 'Vehicle_ID', 'From_Date', 'To_Date',
                                     'Next_Free_Date', 'Trip From', 'Trip To', 'Customer', 'Mobile', 'Status'])

def save_booking_data(client, df):
    """Save booking data to Google Sheets"""
    try:
        worksheet = get_or_create_sheet(client, BOOKING_DATA_SHEET)
        if not worksheet:
            return False
        
        # Clear existing data
        worksheet.clear()
        
        # Add headers
        headers = [
            'Booking_ID', 'Model', 'Vehicle_ID', 'From_Date', 'To_Date',
            'Next_Free_Date', 'Trip From', 'Trip To', 'Customer', 'Mobile', 'Status'
        ]
        worksheet.append_row(headers)
        
        # Add data rows
        for _, row in df.iterrows():
            worksheet.append_row([
                str(row.get('Booking_ID', '')),
                str(row.get('Model', '')),
                str(row.get('Vehicle_ID', '')),
                str(row.get('From_Date', '')),
                str(row.get('To_Date', '')),
                str(row.get('Next_Free_Date', '')),
                str(row.get('Trip From', '')),
                str(row.get('Trip To', '')),
                str(row.get('Customer', '')),
                str(row.get('Mobile', '')),
                str(row.get('Status', 'BOOKED'))
            ])
        
        return True
    except Exception as e:
        st.error(f"Error saving booking data: {str(e)}")
        return False

def delete_booking(client, booking_id):
    """Delete a booking by ID"""
    try:
        df = get_booking_data(client)
        if df.empty:
            return False
        
        # Remove the booking
        df = df[df['Booking_ID'] != booking_id]
        
        # Save back to sheet
        return save_booking_data(client, df)
    except Exception as e:
        st.error(f"Error deleting booking: {str(e)}")
        return False

def create_dummy_data(client):
    """Create sample/dummy booking data for testing"""
    try:
        df = get_booking_data(client)
        
        # Sample bookings
        today = datetime.now().date()
        dummy_bookings = [
            {
                'Booking_ID': 'BK_ID1',
                'Model': 'Maruti Swift',
                'Vehicle_ID': 'V01',
                'From_Date': format_date_for_sheet(today),
                'To_Date': format_date_for_sheet(today + timedelta(days=2)),
                'Next_Free_Date': format_date_for_sheet(today + timedelta(days=3)),
                'Trip From': 'Solapur',
                'Trip To': 'Pune',
                'Customer': 'ABC',
                'Mobile': '720893789',
                'Status': 'BOOKED'
            },
            {
                'Booking_ID': 'BK_ID2',
                'Model': 'Honda City',
                'Vehicle_ID': 'V05',
                'From_Date': format_date_for_sheet(today + timedelta(days=1)),
                'To_Date': format_date_for_sheet(today + timedelta(days=3)),
                'Next_Free_Date': format_date_for_sheet(today + timedelta(days=4)),
                'Trip From': 'Solapur',
                'Trip To': 'Pune',
                'Customer': 'DEF',
                'Mobile': '720893767',
                'Status': 'BOOKED'
            },
            {
                'Booking_ID': 'BK_ID3',
                'Model': 'Toyota Innova',
                'Vehicle_ID': 'V02',
                'From_Date': format_date_for_sheet(today + timedelta(days=5)),
                'To_Date': format_date_for_sheet(today + timedelta(days=7)),
                'Next_Free_Date': format_date_for_sheet(today + timedelta(days=8)),
                'Trip From': 'Mumbai',
                'Trip To': 'Delhi',
                'Customer': 'XYZ',
                'Mobile': '9876543210',
                'Status': 'BOOKED'
            },
            {
                'Booking_ID': 'BK_ID4',
                'Model': 'Hyundai Creta',
                'Vehicle_ID': 'V03',
                'From_Date': format_date_for_sheet(today),
                'To_Date': format_date_for_sheet(today + timedelta(days=1)),
                'Next_Free_Date': format_date_for_sheet(today + timedelta(days=2)),
                'Trip From': 'Bangalore',
                'Trip To': 'Chennai',
                'Customer': 'GHI',
                'Mobile': '9988776655',
                'Status': 'BOOKED'
            }
        ]
        
        # Check if bookings already exist
        existing_ids = df['Booking_ID'].dropna().tolist() if not df.empty else []
        
        # Only add bookings that don't exist
        new_bookings = [b for b in dummy_bookings if b['Booking_ID'] not in existing_ids]
        
        if not new_bookings:
            return True, "Dummy data already exists!"
        
        # Add new bookings to DataFrame
        new_df = pd.DataFrame(new_bookings)
        if df.empty:
            df = new_df
        else:
            df = pd.concat([df, new_df], ignore_index=True)
        
        # Save to Google Sheets
        if save_booking_data(client, df):
            return True, f"✅ Created {len(new_bookings)} dummy bookings!"
        else:
            return False, "❌ Error saving dummy data"
            
    except Exception as e:
        return False, f"❌ Error creating dummy data: {str(e)}"

def validate_booking_entry(df, vehicle_id, from_date, to_date, exclude_booking_id=None):
    """
    Comprehensive validation for booking entries with detailed rules
    
    Validation Rules:
    1. Duplicate Entry Prevention: Same vehicle + overlapping dates = REJECT
    2. Same Vehicle, Different Date: Same vehicle + non-overlapping dates = ACCEPT
    3. Different Vehicle, Same Date: Different vehicle + same dates = ACCEPT
    4. Same Vehicle, Same Date: Same vehicle + exact same dates = REJECT
    5. Date Overlap Check: Same vehicle with overlapping dates = REJECT
    
    Returns:
        (is_valid, message, conflict_booking_id)
        - is_valid: True if entry should be accepted, False if rejected
        - message: Detailed reason for acceptance or rejection
        - conflict_booking_id: ID of conflicting booking if any
    """
    if df.empty:
        return True, "Entry Accepted - No existing bookings", None
    
    # Parse dates
    try:
        from_dt = pd.to_datetime(from_date, format='%d-%b-%Y')
        to_dt = pd.to_datetime(to_date, format='%d-%b-%Y')
    except:
        try:
            from_dt = pd.to_datetime(from_date, format='%d-%b-%y')
            to_dt = pd.to_datetime(to_date, format='%d-%b-%y')
        except:
            try:
                from_dt = pd.to_datetime(from_date)
                to_dt = pd.to_datetime(to_date)
            except:
                return False, "Invalid date format", None
    
    # Validate date range
    if to_dt < from_dt:
        return False, "To Date must be greater than or equal to From Date", None
    
    # Filter bookings for same vehicle
    vehicle_bookings = df[df['Vehicle_ID'].astype(str).str.strip() == str(vehicle_id).strip()].copy()
    
    # Exclude current booking if editing
    if exclude_booking_id:
        vehicle_bookings = vehicle_bookings[
            vehicle_bookings['Booking_ID'].astype(str).str.strip() != str(exclude_booking_id).strip()
        ]
    
    # If no bookings for this vehicle, accept
    if vehicle_bookings.empty:
        return True, "Entry Accepted - No existing bookings for this vehicle", None
    
    # Check each existing booking for conflicts
    for _, booking in vehicle_bookings.iterrows():
        try:
            existing_from = pd.to_datetime(booking['From_Date'], format='%d-%b-%Y', errors='coerce')
            existing_to = pd.to_datetime(booking['To_Date'], format='%d-%b-%Y', errors='coerce')
            
            if pd.isna(existing_from) or pd.isna(existing_to):
                # Try alternative format
                existing_from = pd.to_datetime(booking['From_Date'], format='%d-%b-%y', errors='coerce')
                existing_to = pd.to_datetime(booking['To_Date'], format='%d-%b-%y', errors='coerce')
            
            if pd.isna(existing_from) or pd.isna(existing_to):
                continue
            
            existing_booking_id = str(booking.get('Booking_ID', 'N/A'))
            
            # Rule 4: Same Vehicle, Same Date (Exact Match)
            if existing_from == from_dt and existing_to == to_dt:
                return False, f"Duplicate / Conflicting Entry Detected - Same vehicle ({vehicle_id}) already booked for exact same date range ({from_date} to {to_date}). Booking ID: {existing_booking_id}", existing_booking_id
            
            # Rule 5: Date Overlap Check
            # Overlap condition: New From Date ≤ Existing To Date AND New To Date ≥ Existing From Date
            if from_dt <= existing_to and to_dt >= existing_from:
                # Determine overlap type
                if from_dt >= existing_from and to_dt <= existing_to:
                    overlap_type = "completely within"
                elif from_dt <= existing_from and to_dt >= existing_to:
                    overlap_type = "completely overlaps"
                elif from_dt < existing_from:
                    overlap_type = "starts before and overlaps"
                else:
                    overlap_type = "ends after and overlaps"
                
                return False, f"Duplicate / Conflicting Entry Detected - Same vehicle ({vehicle_id}) has overlapping booking dates. New booking ({from_date} to {to_date}) {overlap_type} existing booking ({existing_from.strftime('%d-%b-%Y')} to {existing_to.strftime('%d-%b-%Y')}). Booking ID: {existing_booking_id}", existing_booking_id
            
        except Exception as e:
            continue
    
    # Rule 2: Same Vehicle, Different Date (Non-overlapping)
    # If we reach here, same vehicle but dates don't overlap
    return True, f"Entry Accepted - Same vehicle ({vehicle_id}) but different non-overlapping date range", None


def check_overlap(df, vehicle_id, from_date, to_date, exclude_booking_id=None):
    """
    Check if booking dates overlap with existing bookings
    Uses the comprehensive validation function
    """
    is_valid, message, conflict_id = validate_booking_entry(df, vehicle_id, from_date, to_date, exclude_booking_id)
    return not is_valid, conflict_id  # Return (has_conflict, conflict_id)

def format_date_for_sheet(date_obj):
    """Format date to dd-mmm-yyyy format"""
    try:
        if isinstance(date_obj, str):
            date_obj = pd.to_datetime(date_obj)
        return date_obj.strftime('%d-%b-%Y')
    except:
        return date_obj

def validate_mobile_number(mobile):
    """
    Validate mobile number:
    - Must be exactly 10 digits
    - Should not be sequential (e.g., 1234567890, 9876543210)
    - Should not be all same digits (e.g., 1111111111)
    """
    if not mobile:
        return False, "Mobile number is required"
    
    # Remove any spaces, dashes, or other characters
    mobile_clean = ''.join(filter(str.isdigit, str(mobile)))
    
    # Check if exactly 10 digits
    if len(mobile_clean) != 10:
        return False, "Mobile number must be exactly 10 digits"
    
    # Check if all digits are the same (e.g., 1111111111, 0000000000)
    if len(set(mobile_clean)) == 1:
        return False, "Mobile number cannot be all same digits (e.g., 1111111111)"
    
    # Check for sequential numbers (ascending)
    is_sequential_asc = True
    for i in range(len(mobile_clean) - 1):
        if int(mobile_clean[i+1]) != (int(mobile_clean[i]) + 1) % 10:
            is_sequential_asc = False
            break
    
    # Check for sequential numbers (descending)
    is_sequential_desc = True
    for i in range(len(mobile_clean) - 1):
        if int(mobile_clean[i+1]) != (int(mobile_clean[i]) - 1) % 10:
            is_sequential_desc = False
            break
    
    if is_sequential_asc or is_sequential_desc:
        return False, "Mobile number cannot be sequential (e.g., 1234567890 or 9876543210)"
    
    # Check for common invalid patterns (all zeros, etc.)
    if mobile_clean == '0000000000':
        return False, "Invalid mobile number"
    
    return True, "Valid mobile number"

def parse_date(date_str):
    """Parse date string in various formats"""
    try:
        return pd.to_datetime(date_str, format='%d-%b-%Y')
    except:
        try:
            return pd.to_datetime(date_str, format='%d-%b-%y')
        except:
            try:
                return pd.to_datetime(date_str)
            except:
                return None

def get_calendar_data(df, start_date, num_days=30):
    """Generate calendar data structure"""
    if df.empty:
        return {}, [], []
    
    # Check if required columns exist
    required_columns = ['Vehicle_ID', 'From_Date', 'To_Date']
    missing_columns = [col for col in required_columns if col not in df.columns]
    
    if missing_columns:
        # Return empty calendar if columns are missing
        return {}, [], []
    
    # Get unique vehicles
    try:
        vehicles = sorted(df['Vehicle_ID'].dropna().unique().tolist())
    except KeyError:
        return {}, [], []
    
    # Generate date range
    dates = [start_date + timedelta(days=i) for i in range(num_days)]
    date_strings = [d.strftime('%d-%b-%Y') for d in dates]
    
    # Build calendar dictionary: {(vehicle_id, date): booking_info}
    calendar = {}
    
    for _, booking in df.iterrows():
        try:
            # Safely get vehicle_id
            vehicle_id = booking.get('Vehicle_ID', '')
            if not vehicle_id or pd.isna(vehicle_id):
                continue
                
            from_date = parse_date(booking.get('From_Date', ''))
            to_date = parse_date(booking.get('To_Date', ''))
            
            if not from_date or not to_date:
                continue
            
            # Mark all dates in range as booked
            current_date = from_date
            while current_date <= to_date:
                date_key = current_date.strftime('%d-%b-%Y')
                if date_key in date_strings:
                    calendar[(str(vehicle_id), date_key)] = {
                        'booking_id': str(booking.get('Booking_ID', '')),
                        'customer': str(booking.get('Customer', '')),
                        'mobile': str(booking.get('Mobile', '')),
                        'from_date': str(booking.get('From_Date', '')),
                        'to_date': str(booking.get('To_Date', '')),
                        'trip_from': str(booking.get('Trip From', '')),
                        'trip_to': str(booking.get('Trip To', '')),
                        'model': str(booking.get('Model', ''))
                    }
                current_date += timedelta(days=1)
        except Exception as e:
            continue
    
    return calendar, vehicles, date_strings

def render_calendar_view(client):
    """Render the calendar view with month-wise selection and color highlighting"""
    st.header("📅 Calendar View")
    
    # Month and Year Selection
    col_control1, col_control2, col_control3, col_control4 = st.columns([1, 1, 1, 3])
    
    with col_control1:
        if st.button("🔄 Refresh", key=f"refresh_{st.session_state.refresh_key}", use_container_width=True):
            st.session_state.refresh_key += 1
            st.rerun()
    
    with col_control2:
        # Month selector
        current_date = datetime.now()
        selected_month = st.selectbox(
            "Month",
            options=list(range(1, 13)),
            index=current_date.month - 1,
            format_func=lambda x: calendar.month_name[x],
            key="calendar_month"
        )
    
    with col_control3:
        # Year selector
        current_year = current_date.year
        year_options = list(range(current_year - 1, current_year + 3))
        selected_year = st.selectbox(
            "Year",
            options=year_options,
            index=year_options.index(current_year),
            key="calendar_year"
        )
    
    # Calculate start and end dates for selected month
    first_day = datetime(selected_year, selected_month, 1)
    last_day_num = calendar.monthrange(selected_year, selected_month)[1]
    last_day = datetime(selected_year, selected_month, last_day_num)
    
    # Generate all dates in the selected month (1st to last day)
    dates_list = []
    current_date_check = first_day
    while current_date_check <= last_day:
        dates_list.append(current_date_check.date())
        current_date_check += timedelta(days=1)
    
    date_strings = [d.strftime('%d-%b-%Y') for d in dates_list]
    
    # Get booking data
    df = get_booking_data(client)
    
    if df.empty:
        st.info("📋 No bookings found. Create your first booking using the Booking Form tab or add dummy data.")
        return {}, [], []
    
    # Generate calendar data for the selected month
    start_date = first_day.date()
    calendar_dict, vehicles, _ = get_calendar_data(df, start_date, num_days=len(dates_list))
    
    # Get unique vehicles from bookings
    if not df.empty and 'Vehicle_ID' in df.columns:
        vehicles = sorted(df['Vehicle_ID'].dropna().unique().tolist())
    else:
        vehicles = []
    
    if not vehicles:
        st.info("📋 No vehicles found in bookings. Create your first booking to see vehicles in the calendar.")
        return {}, [], []
    
    # Display selected month and year
    month_name = calendar.month_name[selected_month]
    st.subheader(f"📅 {month_name} {selected_year}")
    
    # Calendar Grid with color highlighting
    st.markdown("### Calendar Grid")
    
    # Header row with day names and dates
    header_cols = st.columns([2] + [1] * len(date_strings))
    with header_cols[0]:
        st.markdown("**Vehicle ID**")
    
    for i, date_str in enumerate(date_strings):
        with header_cols[i + 1]:
            date_obj = datetime.strptime(date_str, '%d-%b-%Y')
            day_name = date_obj.strftime('%a')  # Mon, Tue, etc.
            day_num = date_obj.strftime('%d')    # 01, 02, etc.
            # Highlight today's date
            is_today = date_obj.date() == datetime.now().date()
            if is_today:
                st.markdown(f"<div style='background-color: #FFE5B4; padding: 5px; border-radius: 5px; text-align: center;'><b>{day_name}<br>{day_num}</b></div>", unsafe_allow_html=True)
            else:
                st.markdown(f"**{day_name}<br>{day_num}**", unsafe_allow_html=True)
    
    # Vehicle rows with color-coded booking status
    for vehicle_id in vehicles:
        row_cols = st.columns([2] + [1] * len(date_strings))
        
        with row_cols[0]:
            st.markdown(f"**{vehicle_id}**")
        
        for i, date_str in enumerate(date_strings):
            with row_cols[i + 1]:
                key = (str(vehicle_id), date_str)
                if key in calendar_dict:
                    booking_info = calendar_dict[key]
                    # Booked cell - RED background with hover info
                    tooltip = (
                        f"🔴 BOOKED\n\n"
                        f"Customer: {booking_info['customer']}\n"
                        f"Mobile: {booking_info['mobile']}\n"
                        f"From: {booking_info['from_date']}\n"
                        f"To: {booking_info['to_date']}\n"
                        f"Trip: {booking_info['trip_from']} → {booking_info['trip_to']}\n"
                        f"Model: {booking_info['model']}\n"
                        f"Booking ID: {booking_info['booking_id']}"
                    )
                    if st.button("🔴", key=f"booked_{vehicle_id}_{date_str}_{i}_{st.session_state.refresh_key}", 
                                help=tooltip, use_container_width=True):
                        st.session_state.edit_booking_id = booking_info['booking_id']
                        st.session_state.selected_date = date_str
                        st.session_state.selected_vehicle = vehicle_id
                        st.rerun()
                else:
                    # Available cell - GREEN background
                    date_obj = datetime.strptime(date_str, '%d-%b-%Y')
                    is_past = date_obj.date() < datetime.now().date()
                    if is_past:
                        # Past dates - gray
                        if st.button("⚪", key=f"past_{vehicle_id}_{date_str}_{i}_{st.session_state.refresh_key}", 
                                   help=f"Past date: {date_str}", use_container_width=True):
                            pass
                    else:
                        # Future dates - green
                        if st.button("🟢", key=f"avail_{vehicle_id}_{date_str}_{i}_{st.session_state.refresh_key}", 
                                   help=f"Available on {date_str}", use_container_width=True):
                            st.session_state.edit_booking_id = None
                            st.session_state.selected_date = date_str
                            st.session_state.selected_vehicle = vehicle_id
                            st.rerun()
    
    # Legend
    st.markdown("---")
    st.markdown("### Legend")
    col_leg1, col_leg2, col_leg3, col_leg4 = st.columns(4)
    with col_leg1:
        st.markdown("🔴 **Booked** - Vehicle is booked")
    with col_leg2:
        st.markdown("🟢 **Available** - Vehicle is available")
    with col_leg3:
        st.markdown("🟡 **Today** - Current date highlighted")
    with col_leg4:
        st.markdown("⚪ **Past** - Past dates (gray)")
    
    # Statistics for selected month
    st.markdown("---")
    st.markdown("### Statistics for Selected Month")
    col_stat1, col_stat2, col_stat3, col_stat4 = st.columns(4)
    
    # Count bookings in selected month
    month_bookings = 0
    month_vehicles = set()
    for key, booking_info in calendar_dict.items():
        month_bookings += 1
        vehicle_id = key[0]
        month_vehicles.add(vehicle_id)
    
    with col_stat1:
        st.metric("Total Bookings", month_bookings)
    with col_stat2:
        st.metric("Vehicles with Bookings", len(month_vehicles))
    with col_stat3:
        st.metric("Total Vehicles", len(vehicles))
    with col_stat4:
        available_days = len(date_strings) - month_bookings
        st.metric("Available Days", available_days)
    
    return calendar_dict, vehicles, date_strings

def render_booking_form(client):
    """Render booking form"""
    st.header("📝 Booking Form")
    
    # Show success message if booking was just submitted
    if st.session_state.booking_submitted:
        action = st.session_state.last_booking_action or 'saved'
        booking_id = st.session_state.last_booking_id or 'N/A'
        st.success(f"✅ Booking {action} successfully! Booking ID: {booking_id}")
        st.balloons()
        # Reset the flag
        st.session_state.booking_submitted = False
        st.session_state.last_booking_id = None
        st.session_state.last_booking_action = None
    
    # Get vehicle data for dropdown
    vehicle_df, vehicle_dict = get_vehicle_data(client)
    vehicle_ids = []
    if not vehicle_df.empty:
        vehicle_ids = sorted(vehicle_df['Vehicle_ID'].dropna().unique().tolist())
    
    # Debug: Show vehicle data (can be removed later)
    with st.expander("🔍 Debug: Vehicle Data from Sheet", expanded=False):
        if not vehicle_df.empty:
            st.success(f"✅ Found {len(vehicle_df)} vehicles in Vehicle_Data sheet")
            st.dataframe(vehicle_df, use_container_width=True, hide_index=True)
            st.write("**Vehicle Dictionary (for auto-population):**")
            st.json(vehicle_dict)
            st.write(f"**Vehicle IDs available:** {vehicle_ids}")
        else:
            st.warning("⚠️ Vehicle_Data sheet is empty or cannot be accessed")
            st.info("💡 Make sure you have a sheet named 'Vehicle_Data' with columns: Sr.No., Vehicle_ID, Model")
    
    df = get_booking_data(client)
    
    # Check if editing existing booking (only if not just cleared)
    editing = (st.session_state.edit_booking_id is not None and 
               not st.session_state.get('form_cleared', False))
    booking_data = None
    
    if editing:
        booking_row = df[df['Booking_ID'] == st.session_state.edit_booking_id]
        if not booking_row.empty:
            booking_data = booking_row.iloc[0]
            st.info(f"✏️ Editing Booking: {st.session_state.edit_booking_id}")
    
    # Reset form_cleared flag after showing
    if st.session_state.get('form_cleared', False):
        st.session_state.form_cleared = False
    
    # Vehicle selection outside form for auto-update
    st.markdown("### 🚗 Vehicle Selection")
    
    # Debug info (can be removed later)
    if not vehicle_ids:
        st.warning("⚠️ No vehicle data found. Please add vehicles to Vehicle_Data sheet with columns: Sr.No., Vehicle_ID, Model")
    
    col_vehicle1, col_vehicle2 = st.columns(2)
    
    with col_vehicle1:
        # Determine default vehicle ID value
        if editing and booking_data is not None:
            default_vehicle_id = str(booking_data.get('Vehicle_ID', '')).strip()
            default_vehicle_model = str(booking_data.get('Model', '')).strip()
        elif st.session_state.selected_vehicle and not st.session_state.get('form_cleared', False):
            default_vehicle_id = str(st.session_state.selected_vehicle).strip()
            default_vehicle_model = vehicle_dict.get(default_vehicle_id, '')
        else:
            default_vehicle_id = ''
            default_vehicle_model = ''
        
        # Vehicle ID Dropdown (outside form for auto-update)
        if vehicle_ids:
            # Add empty option at the beginning
            vehicle_options = [''] + vehicle_ids
            selected_index = 0
            
            # Find the index of default vehicle
            if default_vehicle_id:
                default_vehicle_id_clean = str(default_vehicle_id).strip()
                if default_vehicle_id_clean in vehicle_ids:
                    selected_index = vehicle_ids.index(default_vehicle_id_clean) + 1
            
            vehicle_id = st.selectbox(
                "Vehicle ID *",
                options=vehicle_options,
                index=selected_index,
                disabled=editing,
                key="vehicle_id_select"
            )
        else:
            # Fallback to text input if no vehicle data available
            vehicle_id = st.text_input(
                "Vehicle ID *",
                value=default_vehicle_id,
                disabled=editing,
                key="vehicle_id_input"
            )
    
    with col_vehicle2:
        # Vehicle Model (auto-populated, updates immediately when vehicle_id changes)
        # Initialize model_value and vehicle_id_clean
        model_value = ''
        vehicle_id_clean = ''
        
        if vehicle_id and str(vehicle_id).strip():
            vehicle_id_clean = str(vehicle_id).strip()
            
            # Try direct lookup first
            if vehicle_id_clean in vehicle_dict:
                model_value = vehicle_dict[vehicle_id_clean]
            elif vehicle_id_clean.lower() in vehicle_dict:
                model_value = vehicle_dict[vehicle_id_clean.lower()]
            else:
                # Try case-insensitive lookup by iterating
                for vid, model in vehicle_dict.items():
                    if str(vid).strip().lower() == vehicle_id_clean.lower():
                        model_value = model
                        break
                
                # If still not found and editing, use default
                if not model_value and editing:
                    model_value = default_vehicle_model
        
        # If still empty and editing, use default
        if not model_value and editing:
            model_value = default_vehicle_model
        
        # Use dynamic key based on vehicle_id to force update when vehicle changes
        model_key = f"vehicle_model_{vehicle_id_clean if vehicle_id_clean else 'empty'}"
        vehicle_model = st.text_input(
            "Vehicle Model *",
            value=model_value,
            key=model_key
        )
        
        # Show debug info
        if vehicle_id and str(vehicle_id).strip():
            if model_value:
                st.success(f"✅ Auto-filled: {model_value}")
            else:
                st.error(f"❌ Model not found for Vehicle ID: '{vehicle_id_clean}'")
                if vehicle_ids:
                    st.caption(f"📋 Available IDs: {', '.join(vehicle_ids[:10])}")
                if vehicle_dict:
                    dict_keys = list(vehicle_dict.keys())[:10]
                    st.caption(f"🔑 Dictionary keys: {', '.join([str(k) for k in dict_keys])}")
                st.caption(f"🔍 Looking for: '{vehicle_id_clean}' (type: {type(vehicle_id_clean).__name__})")
    
    st.markdown("---")
    
    with st.form("booking_form", clear_on_submit=True):
        col1, col2 = st.columns(2)
        
        with col1:
            # Store vehicle_id and model in session state for form submission
            st.session_state.form_vehicle_id = vehicle_id
            st.session_state.form_vehicle_model = vehicle_model
            
            # Date inputs
            if editing and booking_data is not None:
                default_from = parse_date(booking_data.get('From_Date', ''))
                if default_from:
                    default_from = default_from.date()
                else:
                    default_from = datetime.now().date()
            elif st.session_state.selected_date and not st.session_state.get('form_cleared', False):
                try:
                    default_from = datetime.strptime(st.session_state.selected_date, '%d-%b-%Y').date()
                except:
                    default_from = datetime.now().date()
            else:
                default_from = datetime.now().date()
            
            from_date = st.date_input("From Date *", value=default_from, key="form_from_date")
            
            if editing and booking_data is not None:
                default_to = parse_date(booking_data.get('To_Date', ''))
                if default_to:
                    default_to = default_to.date()
                else:
                    default_to = default_from
            else:
                default_to = default_from
            
            to_date = st.date_input("To Date *", value=default_to, key="form_to_date")
        
        with col2:
            # Only pre-fill if editing
            if editing and booking_data is not None:
                trip_from_value = booking_data.get('Trip From', '')
                trip_to_value = booking_data.get('Trip To', '')
                customer_name_value = booking_data.get('Customer', '')
                mobile_value = booking_data.get('Mobile', '')
            else:
                trip_from_value = ''
                trip_to_value = ''
                customer_name_value = ''
                mobile_value = ''
            
            trip_from = st.text_input(
                "Trip From *",
                value=trip_from_value,
                key="form_trip_from"
            )
            
            trip_to = st.text_input(
                "Trip To *",
                value=trip_to_value,
                key="form_trip_to"
            )
            
            customer_name = st.text_input(
                "Customer Name *",
                value=customer_name_value,
                key="form_customer"
            )
            
            mobile = st.text_input(
                "Mobile *",
                value=mobile_value,
                key="form_mobile"
            )
        
        # Action buttons
        col_btn1, col_btn2, col_btn3 = st.columns(3)
        
        with col_btn1:
            save_button = st.form_submit_button("💾 Save Booking", type="primary")
        
        with col_btn2:
            if editing:
                delete_button = st.form_submit_button("🗑️ Delete Booking", type="secondary")
            else:
                delete_button = False
        
        with col_btn3:
            cancel_button = st.form_submit_button("❌ Cancel")
        
        if save_button:
            # Get vehicle_id and vehicle_model from form
            vehicle_id = st.session_state.get('form_vehicle_id', '')
            vehicle_model = st.session_state.get('form_vehicle_model', '')
            
            # Validation
            if not all([vehicle_id, vehicle_model, trip_from, trip_to, customer_name, mobile]):
                st.error("❌ Please fill in all required fields!")
            elif to_date < from_date:
                st.error("❌ To Date must be greater than or equal to From Date!")
            else:
                # Validate mobile number
                mobile_valid, mobile_error = validate_mobile_number(mobile)
                if not mobile_valid:
                    st.error(f"❌ Mobile Number: {mobile_error}")
                else:
                    # Format dates
                    from_date_str = format_date_for_sheet(from_date)
                    to_date_str = format_date_for_sheet(to_date)
                    next_free_date = format_date_for_sheet(to_date + timedelta(days=1))
                    
                    # Comprehensive validation check
                    exclude_id = st.session_state.edit_booking_id if editing else None
                    is_valid, validation_message, conflict_id = validate_booking_entry(
                        df, vehicle_id, from_date_str, to_date_str, exclude_id
                    )
                    
                    if not is_valid:
                        st.error(f"❌ {validation_message}")
                        # Show detailed conflict information
                        if conflict_id:
                            conflict_booking = df[df['Booking_ID'] == conflict_id]
                            if not conflict_booking.empty:
                                conflict_row = conflict_booking.iloc[0]
                                with st.expander("📋 View Conflicting Booking Details"):
                                    st.write(f"**Booking ID:** {conflict_row.get('Booking_ID', 'N/A')}")
                                    st.write(f"**Vehicle ID:** {conflict_row.get('Vehicle_ID', 'N/A')}")
                                    st.write(f"**From Date:** {conflict_row.get('From_Date', 'N/A')}")
                                    st.write(f"**To Date:** {conflict_row.get('To_Date', 'N/A')}")
                                    st.write(f"**Customer:** {conflict_row.get('Customer', 'N/A')}")
                                    st.write(f"**Mobile:** {conflict_row.get('Mobile', 'N/A')}")
                                    st.write(f"**Model:** {conflict_row.get('Model', 'N/A')}")
                                    st.write(f"**Trip:** {conflict_row.get('Trip From', 'N/A')} → {conflict_row.get('Trip To', 'N/A')}")
                    else:
                        # Validation passed - proceed with saving
                        # Generate booking ID if new
                        if editing:
                            booking_id = st.session_state.edit_booking_id
                        else:
                            # Find next booking ID
                            existing_ids = df['Booking_ID'].dropna().tolist() if not df.empty else []
                            numbers = []
                            for bid in existing_ids:
                                match = re.search(r'(\d+)$', str(bid))
                                if match:
                                    numbers.append(int(match.group(1)))
                            next_num = max(numbers) + 1 if numbers else 1
                            booking_id = f"BK_ID{next_num}"
                        
                        # Create/update booking
                        new_booking = {
                            'Booking_ID': booking_id,
                            'Model': vehicle_model,
                            'Vehicle_ID': vehicle_id,
                            'From_Date': from_date_str,
                            'To_Date': to_date_str,
                            'Next_Free_Date': next_free_date,
                            'Trip From': trip_from,
                            'Trip To': trip_to,
                            'Customer': customer_name,
                            'Mobile': mobile,
                            'Status': 'BOOKED'
                        }
                        
                        # Update DataFrame
                        if editing:
                            df.loc[df['Booking_ID'] == booking_id] = pd.Series(new_booking)
                        else:
                            df = pd.concat([df, pd.DataFrame([new_booking])], ignore_index=True)
                        
                        # Save to Google Sheets
                        if save_booking_data(client, df):
                            # Mark as successfully submitted
                            st.session_state.booking_submitted = True
                            st.session_state.last_booking_id = booking_id
                            st.session_state.last_booking_action = 'updated' if editing else 'saved'
                            
                            # Reset all state to clear form
                            st.session_state.edit_booking_id = None
                            st.session_state.selected_date = None
                            st.session_state.selected_vehicle = None
                            st.session_state.form_cleared = True
                            st.session_state.refresh_key += 1
                            
                            # Rerun to clear form and show success message
                            st.rerun()
                        else:
                            st.error("❌ Error saving booking to Google Sheets")
        
        elif delete_button and editing:
            # Delete booking
            if delete_booking(client, st.session_state.edit_booking_id):
                st.success(f"✅ Booking {st.session_state.edit_booking_id} deleted successfully!")
                
                # Reset state and refresh
                st.session_state.edit_booking_id = None
                st.session_state.selected_date = None
                st.session_state.selected_vehicle = None
                st.session_state.refresh_key += 1
                st.rerun()
            else:
                st.error("❌ Error deleting booking")
        
        elif cancel_button:
            # Reset state
            st.session_state.edit_booking_id = None
            st.session_state.selected_date = None
            st.session_state.selected_vehicle = None
            st.rerun()

def main():
    # Attractive Professional Design with Light Cream Background
    st.markdown("""
    <style>
        /* Top Header Bar - Light Cream (fix black header) */
        header[data-testid="stHeader"] {
            background-color: #FFF8E7 !important;
            border-bottom: 2px solid #E8D5B7 !important;
        }
        
        header[data-testid="stHeader"] * {
            color: #000000 !important;
        }
        
        /* Main App Background - Light Cream */
        .stApp {
            background-color: #FFF8E7 !important;
        }
        
        /* Main Container - Light Cream */
        .main .block-container {
            background-color: #FFF8E7 !important;
            padding: 2rem;
            margin-top: 1rem;
        }
        
        /* All Headers - Attractive Colors */
        .main .block-container h1 {
            color: #1E3A8A !important;
            font-weight: 700 !important;
            margin-bottom: 1rem !important;
        }
        
        .main .block-container h2 {
            color: #1E40AF !important;
            font-weight: 600 !important;
        }
        
        .main .block-container h3,
        .main .block-container h4,
        .main .block-container h5,
        .main .block-container h6 {
            color: #1E3A8A !important;
            font-weight: 600 !important;
        }
        
        /* All Text - Black */
        .main .block-container p,
        .main .block-container div,
        .main .block-container span,
        .main .block-container label,
        .main .block-container li {
            color: #000000 !important;
        }
        
        /* Sidebar - Light Cream */
        [data-testid="stSidebar"] {
            background-color: #FFF8E7 !important;
        }
        
        [data-testid="stSidebar"] * {
            color: #000000 !important;
        }
        
        /* Form Containers - Attractive Design */
        .stForm {
            background-color: #FFFFFF !important;
            border: 2px solid #E8D5B7 !important;
            border-radius: 12px !important;
            padding: 2rem !important;
            box-shadow: 0 2px 8px rgba(0, 0, 0, 0.08) !important;
        }
        
        /* Input Fields - Attractive Design */
        .stTextInput > div > div > input,
        .stTextArea > div > div > textarea {
            background-color: #FFFFFF !important;
            color: #000000 !important;
            border: 2px solid #D1D5DB !important;
            border-radius: 6px !important;
            padding: 0.75rem !important;
            transition: all 0.3s ease !important;
        }
        
        .stTextInput > div > div > input:focus,
        .stTextArea > div > div > textarea:focus {
            border-color: #1E3A8A !important;
            box-shadow: 0 0 0 3px rgba(30, 58, 138, 0.1) !important;
            outline: none !important;
        }
        
        /* Selectbox/Dropdown - Attractive Design */
        .stSelectbox > div > div {
            background-color: #FFFFFF !important;
            color: #000000 !important;
            border: 2px solid #D1D5DB !important;
            border-radius: 6px !important;
            transition: all 0.3s ease !important;
        }
        
        .stSelectbox > div > div:focus-within {
            border-color: #1E3A8A !important;
            box-shadow: 0 0 0 3px rgba(30, 58, 138, 0.1) !important;
        }
        
        .stSelectbox > div > div > div {
            background-color: #FFFFFF !important;
            color: #000000 !important;
        }
        
        .stSelectbox input {
            background-color: #FFFFFF !important;
            color: #000000 !important;
        }
        
        /* Selectbox dropdown menu */
        .stSelectbox [data-baseweb="select"] {
            background-color: #FFFFFF !important;
            color: #000000 !important;
        }
        
        /* Selectbox popover/dropdown list - Keep white for dropdowns */
        div[data-baseweb="popover"]:not(:has([data-baseweb="calendar"])) {
            background-color: #FFFFFF !important;
            border: 2px solid #D1D5DB !important;
            border-radius: 6px !important;
            box-shadow: 0 4px 12px rgba(0, 0, 0, 0.15) !important;
        }
        
        div[data-baseweb="popover"]:not(:has([data-baseweb="calendar"])) ul {
            background-color: #FFFFFF !important;
        }
        
        div[data-baseweb="popover"]:not(:has([data-baseweb="calendar"])) li {
            background-color: #FFFFFF !important;
            color: #000000 !important;
            padding: 0.75rem 1rem !important;
            transition: all 0.2s ease !important;
        }
        
        div[data-baseweb="popover"]:not(:has([data-baseweb="calendar"])) li:hover {
            background-color: #EFF6FF !important;
            color: #1E3A8A !important;
        }
        
        /* Selectbox selected option */
        .stSelectbox [aria-selected="true"] {
            background-color: #EFF6FF !important;
            color: #1E3A8A !important;
        }
        
        /* Date Input - COMPLETE FIX - White background, black text */
        .stDateInput {
            background-color: transparent !important;
        }
        
        .stDateInput > div {
            background-color: transparent !important;
        }
        
        .stDateInput > div > div {
            background-color: #FFFFFF !important;
            border: 1px solid #CCCCCC !important;
            border-radius: 4px !important;
        }
        
        .stDateInput > div > div > div {
            background-color: #FFFFFF !important;
        }
        
        .stDateInput > div > div > input {
            background-color: #FFFFFF !important;
            color: #000000 !important;
            border: none !important;
        }
        
        .stDateInput input {
            background-color: #FFFFFF !important;
            color: #000000 !important;
        }
        
        .stDateInput input::placeholder {
            color: #999999 !important;
        }
        
        /* Date input value display */
        .stDateInput > div > div > div > div {
            background-color: #FFFFFF !important;
            color: #000000 !important;
        }
        
        /* Date picker calendar popup - New Color Scheme (#F7F9FC background) */
        .stDateInput [data-baseweb="calendar"] {
            background-color: #F7F9FC !important;
            border: 1px solid #D1D5DB !important;
            border-radius: 8px !important;
        }
        
        /* Date picker container - New Color Scheme (only for date pickers) */
        div[data-baseweb="popover"]:has([data-baseweb="calendar"]) {
            background-color: #F7F9FC !important;
            border: 1px solid #D1D5DB !important;
            border-radius: 8px !important;
            box-shadow: 0 4px 12px rgba(0, 0, 0, 0.15) !important;
        }
        
        /* Alternative selector for browsers that don't support :has() */
        div[data-baseweb="popover"][id*="calendar"],
        div[data-baseweb="popover"] [data-baseweb="calendar"] {
            background-color: #F7F9FC !important;
        }
        
        div[data-baseweb="popover"] [data-baseweb="calendar"] ~ * {
            background-color: #F7F9FC !important;
        }
        
        /* Date picker header/navigation - New Color Scheme */
        [data-baseweb="calendar"] > div:first-child {
            background-color: #F7F9FC !important;
            color: #1F2937 !important;
        }
        
        /* Date picker month/year selectors - New Color Scheme */
        [data-baseweb="calendar"] select,
        [data-baseweb="calendar"] button {
            background-color: #F7F9FC !important;
            color: #1F2937 !important;
            border: 1px solid #D1D5DB !important;
        }
        
        /* Date picker navigation arrows */
        [data-baseweb="calendar"] button[aria-label*="previous"],
        [data-baseweb="calendar"] button[aria-label*="next"] {
            background-color: #F7F9FC !important;
            color: #1F2937 !important;
        }
        
        /* Date picker day names (S M T W T F S) - New Color Scheme */
        [data-baseweb="calendar"] [role="columnheader"],
        [data-baseweb="calendar"] th {
            background-color: #E9EEF5 !important;
            color: #1F2937 !important;
            font-weight: bold !important;
        }
        
        /* Date picker day cells - New Color Scheme background */
        [data-baseweb="calendar"] [role="gridcell"],
        [data-baseweb="calendar"] [role="button"],
        [data-baseweb="calendar"] td {
            background-color: #F7F9FC !important;
            color: #1F2937 !important;
        }
        
        /* Date picker day cells hover - Light gray */
        [data-baseweb="calendar"] [role="button"]:hover,
        [data-baseweb="calendar"] td:hover {
            background-color: #E9EEF5 !important;
            color: #1F2937 !important;
        }
        
        /* Date picker selected date - New Color Scheme (NO BLACK CIRCLE) */
        [data-baseweb="calendar"] [role="button"][aria-selected="true"],
        [data-baseweb="calendar"] [aria-selected="true"],
        [data-baseweb="calendar"] td[aria-selected="true"] {
            background-color: #F7F9FC !important;
            background: #F7F9FC !important;
            color: #1F2937 !important;
            border: 2px solid #1F2937 !important;
            border-radius: 50% !important;
            font-weight: bold !important;
        }
        
        /* Date picker today's date - New Color Scheme */
        [data-baseweb="calendar"] [aria-current="date"],
        [data-baseweb="calendar"] td[aria-current="date"] {
            background-color: #F7F9FC !important;
            color: #1F2937 !important;
            border: 2px solid #1F2937 !important;
            border-radius: 50% !important;
        }
        
        /* Previous dates (past dates) - Dull/Faded */
        [data-baseweb="calendar"] [role="button"][aria-disabled="true"],
        [data-baseweb="calendar"] td[aria-disabled="true"],
        [data-baseweb="calendar"] [role="button"].past-date,
        [data-baseweb="calendar"] td.past-date {
            background-color: #F7F9FC !important;
            color: #9CA3AF !important;
            opacity: 0.5 !important;
        }
        
        /* Current month dates - Clear text */
        [data-baseweb="calendar"] [role="button"]:not([aria-disabled="true"]):not([aria-selected="true"]),
        [data-baseweb="calendar"] td:not([aria-disabled="true"]):not([aria-selected="true"]) {
            background-color: #F7F9FC !important;
            color: #1F2937 !important;
        }
        
        /* All calendar-related text - New Color Scheme by default */
        [data-baseweb="calendar"] * {
            color: #1F2937 !important;
        }
        
        /* Override for selected date text */
        [data-baseweb="calendar"] [aria-selected="true"] * {
            color: #1F2937 !important;
        }
        
        /* Date picker dropdown menus - New Color Scheme */
        [data-baseweb="calendar"] [data-baseweb="select"],
        [data-baseweb="calendar"] select {
            background-color: #F7F9FC !important;
            color: #1F2937 !important;
        }
        
        /* Date picker header showing selected date - New Color Scheme */
        [data-baseweb="calendar"] header,
        [data-baseweb="calendar"] [role="banner"] {
            background-color: #F7F9FC !important;
            color: #1F2937 !important;
            padding: 0.75rem !important;
            border-radius: 4px 4px 0 0 !important;
        }
        
        [data-baseweb="calendar"] header *,
        [data-baseweb="calendar"] [role="banner"] * {
            color: #1F2937 !important;
        }
        
        /* Date input wrapper - remove all black backgrounds */
        .stDateInput [data-baseweb="input"] {
            background-color: #FFFFFF !important;
        }
        
        .stDateInput [data-baseweb="input"] > div {
            background-color: #FFFFFF !important;
        }
        
        /* Date input value text - ensure black text */
        .stDateInput span,
        .stDateInput p,
        .stDateInput div {
            color: #000000 !important;
        }
        
        /* Input labels - Black */
        .stTextInput label,
        .stSelectbox label,
        .stDateInput label,
        .stTextArea label {
            color: #000000 !important;
            font-weight: 500 !important;
        }
        
        /* Buttons - Attractive Design */
        .stButton > button {
            background-color: #FFFFFF !important;
            color: #1E3A8A !important;
            border: 2px solid #1E3A8A !important;
            border-radius: 6px !important;
            font-weight: 500 !important;
            transition: all 0.3s ease !important;
            padding: 0.5rem 1.5rem !important;
        }
        
        .stButton > button:hover {
            background-color: #1E3A8A !important;
            color: #FFFFFF !important;
            transform: translateY(-2px) !important;
            box-shadow: 0 4px 8px rgba(30, 58, 138, 0.3) !important;
        }
        
        /* Primary Button - Blue background, white text */
        .stButton > button[kind="primary"] {
            background-color: #1E3A8A !important;
            color: #FFFFFF !important;
            border: 2px solid #1E3A8A !important;
            box-shadow: 0 2px 4px rgba(30, 58, 138, 0.2) !important;
        }
        
        .stButton > button[kind="primary"]:hover {
            background-color: #1E40AF !important;
            border-color: #1E40AF !important;
            transform: translateY(-2px) !important;
            box-shadow: 0 4px 12px rgba(30, 58, 138, 0.4) !important;
        }
        
        /* Secondary Button - White background, blue text */
        .stButton > button[kind="secondary"] {
            background-color: #FFFFFF !important;
            color: #1E3A8A !important;
            border: 2px solid #1E3A8A !important;
        }
        
        .stButton > button[kind="secondary"]:hover {
            background-color: #EFF6FF !important;
            color: #1E40AF !important;
        }
        
        /* Tabs - Attractive Design with Better Colors */
        .stTabs [data-baseweb="tab-list"] {
            background-color: #FFF8E7 !important;
            border-bottom: 2px solid #D4A574 !important;
            padding: 0.5rem 0 !important;
        }
        
        .stTabs [data-baseweb="tab"] {
            background-color: #FFF8E7 !important;
            color: #555555 !important;
            border-radius: 8px 8px 0 0 !important;
            padding: 0.75rem 1.5rem !important;
            font-weight: 500 !important;
            transition: all 0.3s ease !important;
        }
        
        .stTabs [data-baseweb="tab"]:hover {
            background-color: #F5E6D3 !important;
            color: #000000 !important;
        }
        
        .stTabs [aria-selected="true"] {
            background-color: #FFFFFF !important;
            color: #1E3A8A !important;
            border-bottom: 3px solid #1E3A8A !important;
            font-weight: 600 !important;
        }
        
        .stTabs [aria-selected="true"]:hover {
            background-color: #FFFFFF !important;
        }
        
        /* Dataframe - Light Blue Background with Black Text, Gray Headers */
        .dataframe {
            background-color: #E6F2FF !important;
            color: #000000 !important;
            border: 2px solid #B3D9FF !important;
            border-radius: 8px !important;
            overflow: hidden !important;
        }
        
        /* Table container - Light Blue */
        div[data-testid="stDataFrame"] {
            background-color: #E6F2FF !important;
        }
        
        /* Table header - Gray background with gray text */
        .dataframe thead {
            background-color: #808080 !important;
            color: #FFFFFF !important;
        }
        
        .dataframe thead th {
            background-color: #808080 !important;
            color: #FFFFFF !important;
            font-weight: 600 !important;
            padding: 1rem !important;
            border-bottom: 2px solid #606060 !important;
        }
        
        /* Table body - Light Blue background */
        .dataframe tbody {
            background-color: #E6F2FF !important;
        }
        
        /* Table rows - Light Blue with black text */
        .dataframe tbody tr {
            background-color: #E6F2FF !important;
            color: #000000 !important;
            transition: background-color 0.2s ease !important;
        }
        
        .dataframe tbody tr:nth-child(even) {
            background-color: #D1E7FF !important;
        }
        
        .dataframe tbody tr:hover {
            background-color: #B3D9FF !important;
            color: #000000 !important;
        }
        
        /* Table cells - Black text */
        .dataframe tbody td {
            padding: 0.75rem 1rem !important;
            color: #000000 !important;
            background-color: inherit !important;
            border-bottom: 1px solid #B3D9FF !important;
        }
        
        /* Ensure table body text is black */
        .dataframe tbody * {
            color: #000000 !important;
        }
        
        /* Override any global black text rule for headers */
        .dataframe thead * {
            color: #FFFFFF !important;
        }
        
        /* Additional styling for Streamlit dataframe wrapper */
        [data-testid="stDataFrame"] .dataframe {
            background-color: #E6F2FF !important;
        }
        
        [data-testid="stDataFrame"] .dataframe thead th {
            background-color: #808080 !important;
            color: #FFFFFF !important;
        }
        
        [data-testid="stDataFrame"] .dataframe tbody {
            background-color: #E6F2FF !important;
        }
        
        [data-testid="stDataFrame"] .dataframe tbody td {
            background-color: inherit !important;
            color: #000000 !important;
        }
        
        /* Metrics - Light Cream background, black text */
        [data-testid="stMetricValue"] {
            background-color: #FFF8E7 !important;
            color: #000000 !important;
            border: 1px solid #E5E5E5;
            padding: 0.5rem;
        }
        
        [data-testid="stMetricLabel"] {
            color: #000000 !important;
        }
        
        /* Alert Boxes - Light Cream background, black text */
        .stAlert {
            background-color: #FFF8E7 !important;
            border: 1px solid #E5E5E5;
            border-radius: 4px;
            color: #000000 !important;
        }
        
        .stInfo {
            background-color: #FFF8E7 !important;
            border-left: 3px solid #000000 !important;
            color: #000000 !important;
        }
        
        .stSuccess {
            background-color: #FFF8E7 !important;
            border-left: 3px solid #000000 !important;
            color: #000000 !important;
        }
        
        .stError {
            background-color: #FFF8E7 !important;
            border-left: 3px solid #000000 !important;
            color: #000000 !important;
        }
        
        .stWarning {
            background-color: #FFF8E7 !important;
            border-left: 3px solid #000000 !important;
            color: #000000 !important;
        }
        
        /* Markdown - Black text */
        .main .block-container .markdown-text-container {
            color: #000000 !important;
        }
        
        /* Horizontal Rule - Attractive */
        hr {
            border: none;
            border-top: 2px solid #E8D5B7;
            margin: 2rem 0;
        }
        
        /* Additional Selectbox styling for dropdown options */
        [data-baseweb="select"] > div {
            background-color: #FFFFFF !important;
            color: #000000 !important;
        }
        
        [data-baseweb="select"] > div > div {
            background-color: #FFFFFF !important;
            color: #000000 !important;
        }
        
        /* Selectbox option list */
        [role="listbox"] {
            background-color: #FFFFFF !important;
        }
        
        [role="option"] {
            background-color: #FFFFFF !important;
            color: #000000 !important;
        }
        
        [role="option"]:hover {
            background-color: #F0F0F0 !important;
            color: #000000 !important;
        }
        
        [role="option"][aria-selected="true"] {
            background-color: #E0E0E0 !important;
            color: #000000 !important;
        }
        
        /* Calendar buttons - White background, black text */
        button {
            background-color: #FFFFFF !important;
            color: #000000 !important;
            border: 1px solid #CCCCCC !important;
        }
        
        /* Expander - Light Cream background */
        .streamlit-expanderHeader {
            background-color: #FFF8E7 !important;
            color: #000000 !important;
        }
        
        .streamlit-expanderContent {
            background-color: #FFF8E7 !important;
            color: #000000 !important;
        }
        
        /* Code blocks - Light gray background, black text */
        code {
            background-color: #F5F5F5;
            color: #000000;
            padding: 0.2rem 0.4rem;
            border-radius: 4px;
        }
        
        /* Caption text - Black */
        .stCaption {
            color: #000000 !important;
        }
        
        /* All other text elements - Black (but exclude table headers) */
        * {
            color: #000000 !important;
        }
        
        /* Exception for button text when button has white background */
        .stButton > button[kind="primary"] {
            color: #FFFFFF !important;
        }
        
        /* Exception for table headers - Gray/White text */
        .dataframe thead,
        .dataframe thead *,
        .dataframe thead th,
        .dataframe thead td {
            color: #FFFFFF !important;
        }
        
        /* Force table background to be light blue - override any black */
        table.dataframe,
        .dataframe table {
            background-color: #E6F2FF !important;
        }
        
        /* Force table wrapper to be light blue */
        div[data-testid="stDataFrame"] > div,
        div[data-testid="stDataFrame"] > div > div {
            background-color: #E6F2FF !important;
        }
        
        /* Override any Streamlit default table styles */
        .stDataFrame table,
        .stDataFrame .dataframe {
            background-color: #E6F2FF !important;
        }
        
        /* Ensure table cells inherit light blue background */
        .dataframe tbody tr td {
            background-color: inherit !important;
            background: inherit !important;
        }
        
        .dataframe tbody tr:nth-child(even) td {
            background-color: #D1E7FF !important;
            background: #D1E7FF !important;
        }
        
        .dataframe tbody tr:nth-child(odd) td {
            background-color: #E6F2FF !important;
            background: #E6F2FF !important;
        }
        
        /* MAXIMUM SPECIFICITY - Override ALL possible table styles */
        div[data-testid="stDataFrame"] table,
        div[data-testid="stDataFrame"] table.dataframe,
        div[data-testid="stDataFrame"] .dataframe,
        div[data-testid="stDataFrame"] .dataframe table {
            background-color: #E6F2FF !important;
            background: #E6F2FF !important;
        }
        
        div[data-testid="stDataFrame"] table thead,
        div[data-testid="stDataFrame"] table thead tr,
        div[data-testid="stDataFrame"] .dataframe thead,
        div[data-testid="stDataFrame"] .dataframe thead tr {
            background-color: #808080 !important;
            background: #808080 !important;
        }
        
        div[data-testid="stDataFrame"] table thead th,
        div[data-testid="stDataFrame"] .dataframe thead th {
            background-color: #808080 !important;
            background: #808080 !important;
            color: #FFFFFF !important;
        }
        
        div[data-testid="stDataFrame"] table tbody,
        div[data-testid="stDataFrame"] .dataframe tbody {
            background-color: #E6F2FF !important;
            background: #E6F2FF !important;
        }
        
        div[data-testid="stDataFrame"] table tbody tr,
        div[data-testid="stDataFrame"] .dataframe tbody tr {
            background-color: #E6F2FF !important;
            background: #E6F2FF !important;
        }
        
        div[data-testid="stDataFrame"] table tbody tr:nth-child(even),
        div[data-testid="stDataFrame"] .dataframe tbody tr:nth-child(even) {
            background-color: #D1E7FF !important;
            background: #D1E7FF !important;
        }
        
        div[data-testid="stDataFrame"] table tbody tr:nth-child(odd),
        div[data-testid="stDataFrame"] .dataframe tbody tr:nth-child(odd) {
            background-color: #E6F2FF !important;
            background: #E6F2FF !important;
        }
        
        div[data-testid="stDataFrame"] table tbody tr td,
        div[data-testid="stDataFrame"] .dataframe tbody tr td {
            background-color: inherit !important;
            background: inherit !important;
            color: #000000 !important;
        }
        
        div[data-testid="stDataFrame"] table tbody tr:nth-child(even) td,
        div[data-testid="stDataFrame"] .dataframe tbody tr:nth-child(even) td {
            background-color: #D1E7FF !important;
            background: #D1E7FF !important;
        }
        
        div[data-testid="stDataFrame"] table tbody tr:nth-child(odd) td,
        div[data-testid="stDataFrame"] .dataframe tbody tr:nth-child(odd) td {
            background-color: #E6F2FF !important;
            background: #E6F2FF !important;
        }
        
        /* Override any inline styles that might be set by Streamlit */
        div[data-testid="stDataFrame"] *[style*="background"] {
            background-color: #E6F2FF !important;
            background: #E6F2FF !important;
        }
        
        div[data-testid="stDataFrame"] thead *[style*="background"] {
            background-color: #808080 !important;
            background: #808080 !important;
        }
    </style>
    <script>
        // Force table styling after page loads
        function forceTableStyles() {
            const tables = document.querySelectorAll('div[data-testid="stDataFrame"] table, .dataframe');
            tables.forEach(table => {
                table.style.backgroundColor = '#E6F2FF';
                table.style.background = '#E6F2FF';
                
                const thead = table.querySelector('thead');
                if (thead) {
                    thead.style.backgroundColor = '#808080';
                    thead.style.background = '#808080';
                    const ths = thead.querySelectorAll('th');
                    ths.forEach(th => {
                        th.style.backgroundColor = '#808080';
                        th.style.background = '#808080';
                        th.style.color = '#FFFFFF';
                    });
                }
                
                const tbody = table.querySelector('tbody');
                if (tbody) {
                    tbody.style.backgroundColor = '#E6F2FF';
                    tbody.style.background = '#E6F2FF';
                    const rows = tbody.querySelectorAll('tr');
                    rows.forEach((row, index) => {
                        if (index % 2 === 0) {
                            row.style.backgroundColor = '#E6F2FF';
                            row.style.background = '#E6F2FF';
                        } else {
                            row.style.backgroundColor = '#D1E7FF';
                            row.style.background = '#D1E7FF';
                        }
                        const cells = row.querySelectorAll('td');
                        cells.forEach(cell => {
                            cell.style.color = '#000000';
                            if (index % 2 === 0) {
                                cell.style.backgroundColor = '#E6F2FF';
                                cell.style.background = '#E6F2FF';
                            } else {
                                cell.style.backgroundColor = '#D1E7FF';
                                cell.style.background = '#D1E7FF';
                            }
                        });
                    });
                }
            });
        }
        
        // Run immediately and on mutations
        if (document.readyState === 'loading') {
            document.addEventListener('DOMContentLoaded', forceTableStyles);
        } else {
            forceTableStyles();
        }
        
        // Watch for new tables being added
        const observer = new MutationObserver(forceTableStyles);
        observer.observe(document.body, { childList: true, subtree: true });
        
        // Also run periodically to catch any late-loading tables
        setInterval(forceTableStyles, 1000);
        
        // Force date picker calendar styling (white background, black selected date)
        function forceCalendarStyles() {
            const calendars = document.querySelectorAll('[data-baseweb="calendar"]');
            calendars.forEach(calendar => {
                // Calendar background - New Color Scheme (#F7F9FC)
                calendar.style.backgroundColor = '#F7F9FC';
                calendar.style.background = '#F7F9FC';
                
                // Calendar container - New Color Scheme
                const popover = calendar.closest('[data-baseweb="popover"]');
                if (popover) {
                    popover.style.backgroundColor = '#F7F9FC';
                    popover.style.background = '#F7F9FC';
                }
                
                // Day cells - New Color Scheme background
                const dayCells = calendar.querySelectorAll('[role="gridcell"], [role="button"], td');
                dayCells.forEach(cell => {
                    const isSelected = cell.getAttribute('aria-selected') === 'true';
                    const isDisabled = cell.getAttribute('aria-disabled') === 'true';
                    
                    if (isSelected) {
                        // Selected date - New Color Scheme (NO BLACK)
                        cell.style.backgroundColor = '#F7F9FC';
                        cell.style.background = '#F7F9FC';
                        cell.style.color = '#1F2937';
                        cell.style.border = '2px solid #1F2937';
                        cell.style.borderRadius = '50%';
                        cell.style.fontWeight = 'bold';
                    } else if (isDisabled) {
                        // Previous dates - dull/faded
                        cell.style.backgroundColor = '#F7F9FC';
                        cell.style.background = '#F7F9FC';
                        cell.style.color = '#9CA3AF';
                        cell.style.opacity = '0.5';
                    } else {
                        // Current month dates - clear text
                        cell.style.backgroundColor = '#F7F9FC';
                        cell.style.background = '#F7F9FC';
                        cell.style.color = '#1F2937';
                    }
                });
                
                // Header - New Color Scheme background
                const header = calendar.querySelector('header, [role="banner"]');
                if (header) {
                    header.style.backgroundColor = '#F7F9FC';
                    header.style.background = '#F7F9FC';
                }
                
                // Day names (S M T W T F S) - New Color Scheme
                const dayNames = calendar.querySelectorAll('[role="columnheader"], th');
                dayNames.forEach(day => {
                    day.style.backgroundColor = '#E9EEF5';
                    day.style.background = '#E9EEF5';
                    day.style.color = '#1F2937';
                    day.style.fontWeight = 'bold';
                });
            });
        }
        
        // Run calendar styling
        if (document.readyState === 'loading') {
            document.addEventListener('DOMContentLoaded', forceCalendarStyles);
        } else {
            forceCalendarStyles();
        }
        
        // Watch for calendar being added
        const calendarObserver = new MutationObserver(forceCalendarStyles);
        calendarObserver.observe(document.body, { childList: true, subtree: true });
        
        // Run periodically for calendar
        setInterval(forceCalendarStyles, 500);
    </script>
    """, unsafe_allow_html=True)
    
    st.title("🚗 Vehicle Booking ERP System")
    st.markdown("---")
    
    # Initialize Google Sheets
    client = init_google_sheets()
    
    if client is None:
        st.error("❌ Cannot connect to Google Sheets. Please check your credentials.json file.")
        st.stop()
    
    # Create tabs for different views
    tab1, tab2, tab3 = st.tabs(["📅 Calendar View", "📝 Booking Form", "📊 All Bookings"])
    
    with tab1:
        calendar, vehicles, dates = render_calendar_view(client)
    
    with tab2:
        render_booking_form(client)
    
    with tab3:
        st.header("📊 All Bookings")
        
        # Add dummy data button at top
        col_dummy1, col_dummy2 = st.columns([1, 5])
        with col_dummy1:
            if st.button("➕ Add Dummy Data", type="primary", help="Create sample bookings for testing"):
                success, message = create_dummy_data(client)
                if success:
                    st.success(message)
                    st.session_state.refresh_key += 1
                    st.rerun()
                else:
                    st.error(message)
        
        df = get_booking_data(client)
        
        if not df.empty:
            # Display with edit/delete options
            display_df = df.copy()
            
            # Apply pandas Styler with new color scheme
            styled_df = display_df.style.set_properties(
                **{
                    "background-color": "#F7F9FC",
                    "color": "#1F2937",
                    "border-color": "#D1D5DB"
                }
            ).set_table_styles([
                {
                    "selector": "th",
                    "props": [
                        ("background-color", "#E9EEF5"),
                        ("color", "#1F2937"),
                        ("font-weight", "bold")
                    ]
                },
                {
                    "selector": "tbody td",
                    "props": [
                        ("background-color", "#F7F9FC"),
                        ("color", "#1F2937"),
                        ("border-color", "#D1D5DB")
                    ]
                },
                {
                    "selector": "tbody tr:hover",
                    "props": [
                        ("background-color", "#E9EEF5"),
                        ("color", "#1F2937")
                    ]
                }
            ])
            
            st.dataframe(styled_df, use_container_width=True, hide_index=True)
            
            # Edit/Delete section
            st.markdown("---")
            st.subheader("Edit/Delete Booking")
            
            col1, col2 = st.columns(2)
            
            with col1:
                booking_ids = [''] + df['Booking_ID'].dropna().unique().tolist()
                selected_booking = st.selectbox("Select Booking ID to Edit", booking_ids)
                
                if selected_booking and st.button("✏️ Edit Booking"):
                    st.session_state.edit_booking_id = selected_booking
                    st.rerun()
            
            with col2:
                delete_booking_id = st.selectbox("Select Booking ID to Delete", booking_ids, key="delete_select")
                
                if delete_booking_id and st.button("🗑️ Delete Booking", type="secondary"):
                    if delete_booking(client, delete_booking_id):
                        st.success(f"✅ Booking {delete_booking_id} deleted successfully!")
                        st.session_state.refresh_key += 1
                        st.rerun()
                    else:
                        st.error("❌ Error deleting booking")
            
            # Download button
            csv = df.to_csv(index=False)
            st.download_button(
                label="📥 Download Bookings as CSV",
                data=csv,
                file_name=f"bookings_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                mime="text/csv"
            )
        else:
            st.info("📋 No bookings found. Click '➕ Add Dummy Data' button above to create sample bookings, or use the Booking Form tab to create your first booking.")

if __name__ == "__main__":
    main()


