import streamlit as st
import gspread
from google.oauth2.service_account import Credentials
import pandas as pd
from datetime import datetime, timedelta
import re

# Page configuration
st.set_page_config(
    page_title="Vehicle Booking System",
    page_icon="🚗",
    layout="wide"
)

# Google Sheets configuration
SCOPE = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]

SPREADSHEET_ID = "1EscbzBbn9SJ2ydjAIJZGa76sIMBxVxk1aEwkz7uRp3c"
SHEET_NAME = "booking_data"

@st.cache_resource
def init_google_sheets():
    """Initialize Google Sheets connection"""
    try:
        # Try to load credentials from streamlit secrets (if available)
        try:
            if hasattr(st, 'secrets') and 'gcp_service_account' in st.secrets:
                creds_dict = st.secrets['gcp_service_account']
                creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPE)
                client = gspread.authorize(creds)
                return client
        except:
            pass  # Fall through to credentials.json
        
        # Try to load from JSON file
        import os
        creds_path = "credentials.json"
        if not os.path.exists(creds_path):
            raise FileNotFoundError(f"credentials.json not found in {os.getcwd()}")
        
        creds = Credentials.from_service_account_file(creds_path, scopes=SCOPE)
        client = gspread.authorize(creds)
        return client
    except FileNotFoundError as e:
        st.error(f"❌ Credentials file not found: {str(e)}")
        st.info("""
        **Setup Instructions:**
        1. Create a Google Cloud Project and enable Google Sheets API
        2. Create a Service Account and download the JSON key file
        3. Rename it to `credentials.json` and place it in the project root
        4. Share your Google Sheet with the service account email (found in credentials.json as 'client_email')
        """)
        return None
    except Exception as e:
        error_msg = str(e)
        if "invalid_grant" in error_msg.lower() or "access_denied" in error_msg.lower():
            st.error(f"❌ Authentication Error: {error_msg}")
            st.warning("""
            **Possible Issues:**
            1. The service account email might not have access to the Google Sheet
            2. You may have shared the sheet with the wrong email address
            3. Check the 'client_email' field in credentials.json and share the sheet with that email
            """)
        else:
            st.error(f"❌ Error initializing Google Sheets: {error_msg}")
        return None

def ensure_headers(client):
    """Ensure the sheet has proper headers"""
    try:
        spreadsheet = client.open_by_key(SPREADSHEET_ID)
        worksheet = spreadsheet.worksheet(SHEET_NAME)
        
        # Check if sheet is empty or has no headers
        all_values = worksheet.get_all_values()
        expected_headers = [
            'Booking_ID', 'Model', 'Vehicle_ID', 'From_Date', 'To_Date',
            'Next_Free_Date', 'Trip From', 'Trip To', 'Customer', 'Mobile',
            'Status', 'Conflict_Check'
        ]
        
        if not all_values or len(all_values) == 0:
            # Sheet is completely empty, add headers
            worksheet.append_row(expected_headers)
        elif len(all_values) == 1:
            # Only header row exists, check if it matches
            existing_headers = [str(h).strip() for h in all_values[0]]
            expected_headers_str = [str(h).strip() for h in expected_headers]
            
            # Check if headers match (case-insensitive, allowing for extra spaces)
            if existing_headers != expected_headers_str:
                # Headers don't match - update them
                worksheet.clear()
                worksheet.append_row(expected_headers)
        else:
            # Sheet has data, check if first row has correct headers
            existing_headers = [str(h).strip() for h in all_values[0]]
            expected_headers_str = [str(h).strip() for h in expected_headers]
            
            if existing_headers != expected_headers_str:
                # Headers don't match - this is a problem, but we'll try to work with it
                # Don't overwrite data, just log a warning
                pass
    except Exception as e:
        st.warning(f"Could not verify headers: {str(e)}")

def get_sheet_data(client):
    """Get all data from the booking_data sheet"""
    try:
        spreadsheet = client.open_by_key(SPREADSHEET_ID)
        worksheet = spreadsheet.worksheet(SHEET_NAME)
        
        # Ensure headers exist
        ensure_headers(client)
        
        # Get all records
        data = worksheet.get_all_records()
        df = pd.DataFrame(data)
        
        # If DataFrame is empty or missing columns, return empty DataFrame with proper structure
        if df.empty or 'Vehicle_ID' not in df.columns:
            # Return empty DataFrame with expected columns
            expected_columns = [
                'Booking_ID', 'Model', 'Vehicle_ID', 'From_Date', 'To_Date',
                'Next_Free_Date', 'Trip From', 'Trip To', 'Customer', 'Mobile',
                'Status', 'Conflict_Check'
            ]
            df = pd.DataFrame(columns=expected_columns)
        
        return df, worksheet
    except Exception as e:
        st.error(f"Error reading sheet: {str(e)}")
        # Return empty DataFrame with expected structure
        expected_columns = [
            'Booking_ID', 'Model', 'Vehicle_ID', 'From_Date', 'To_Date',
            'Next_Free_Date', 'Trip From', 'Trip To', 'Customer', 'Mobile',
            'Status', 'Conflict_Check'
        ]
        return pd.DataFrame(columns=expected_columns), None

def append_booking(client, booking_data):
    """Append a new booking to the sheet"""
    try:
        spreadsheet = client.open_by_key(SPREADSHEET_ID)
        worksheet = spreadsheet.worksheet(SHEET_NAME)
        
        # Get current data to find next booking ID
        all_data = worksheet.get_all_values()
        
        # Generate next booking ID
        if len(all_data) <= 1:  # Only header row
            next_id = "BK_ID1"
        else:
            # Find the highest booking ID
            existing_ids = [row[0] for row in all_data[1:] if row[0] and row[0].startswith("BK_")]
            if existing_ids:
                # Extract numbers from IDs
                numbers = []
                for bid in existing_ids:
                    match = re.search(r'(\d+)$', bid)
                    if match:
                        numbers.append(int(match.group(1)))
                if numbers:
                    next_num = max(numbers) + 1
                    next_id = f"BK_ID{next_num}"
                else:
                    next_id = "BK_ID1"
            else:
                next_id = "BK_ID1"
        
        # Prepare row data
        row = [
            next_id,
            booking_data['Model'],
            booking_data['Vehicle_ID'],
            booking_data['From_Date'],
            booking_data['To_Date'],
            booking_data['Next_Free_Date'],
            booking_data['Trip From'],
            booking_data['Trip To'],
            booking_data['Customer'],
            booking_data['Mobile'],
            booking_data['Status'],
            booking_data['Conflict_Check']
        ]
        
        worksheet.append_row(row)
        return next_id
    except Exception as e:
        st.error(f"Error writing to sheet: {str(e)}")
        return None

def check_vehicle_availability(df, vehicle_id, from_date, to_date):
    """Check if vehicle is available for the given date range"""
    if df.empty:
        return True, "OK", None
    
    # Check if required columns exist
    if 'Vehicle_ID' not in df.columns:
        return True, "OK", None  # No bookings yet, vehicle is available
    
    # Convert dates to datetime
    try:
        from_dt = pd.to_datetime(from_date, format='%d-%b-%y')
        to_dt = pd.to_datetime(to_date, format='%d-%b-%y')
    except:
        try:
            from_dt = pd.to_datetime(from_date)
            to_dt = pd.to_datetime(to_date)
        except:
            return False, "Invalid date format", None
    
    if from_dt > to_dt:
        return False, "From date must be before To date", None
    
    # Filter bookings for this vehicle
    vehicle_bookings = df[df['Vehicle_ID'] == vehicle_id].copy()
    
    if vehicle_bookings.empty:
        return True, "OK", None
    
    # Check for conflicts
    for _, booking in vehicle_bookings.iterrows():
        try:
            booking_from = pd.to_datetime(booking['From_Date'], format='%d-%b-%y', errors='coerce')
            booking_to = pd.to_datetime(booking['To_Date'], format='%d-%b-%y', errors='coerce')
            
            if pd.isna(booking_from) or pd.isna(booking_to):
                continue
            
            # Check for date overlap
            if not (to_dt < booking_from or from_dt > booking_to):
                return False, f"CONFLICT: Vehicle booked from {booking['From_Date']} to {booking['To_Date']}", booking.get('Booking_ID', 'N/A')
        except:
            continue
    
    return True, "OK", None

def get_vehicle_status(df, vehicle_id):
    """Get current status of a vehicle"""
    if df.empty:
        return "Available", None, None
    
    # Check if required columns exist
    if 'Vehicle_ID' not in df.columns:
        return "Available", None, None
    
    vehicle_bookings = df[df['Vehicle_ID'] == vehicle_id].copy()
    
    if vehicle_bookings.empty:
        return "Available", None, None
    
    # Get the most recent booking
    try:
        vehicle_bookings['From_Date_DT'] = pd.to_datetime(
            vehicle_bookings['From_Date'], 
            format='%d-%b-%y', 
            errors='coerce'
        )
        vehicle_bookings = vehicle_bookings.sort_values('From_Date_DT', ascending=False)
        
        latest_booking = vehicle_bookings.iloc[0]
        today = pd.Timestamp.now().normalize()
        
        booking_from = pd.to_datetime(latest_booking['From_Date'], format='%d-%b-%y', errors='coerce')
        booking_to = pd.to_datetime(latest_booking['To_Date'], format='%d-%b-%y', errors='coerce')
        
        if pd.isna(booking_from) or pd.isna(booking_to):
            return "Available", None, None
        
        if today >= booking_from and today <= booking_to:
            return "Booked", latest_booking['From_Date'], latest_booking['To_Date']
        elif today < booking_from:
            return "Reserved", latest_booking['From_Date'], latest_booking['To_Date']
        else:
            # Check Next_Free_Date
            next_free = latest_booking.get('Next_Free_Date', '')
            if next_free:
                try:
                    next_free_dt = pd.to_datetime(next_free, format='%d-%b-%y', errors='coerce')
                    if not pd.isna(next_free_dt) and today >= next_free_dt:
                        return "Available", None, None
                except:
                    pass
            return "Available", None, None
    except Exception as e:
        return "Available", None, None

def calculate_next_free_date(to_date):
    """Calculate the next free date (day after to_date)"""
    try:
        to_dt = pd.to_datetime(to_date, format='%d-%b-%y')
        next_free = to_dt + timedelta(days=1)
        return next_free.strftime('%d-%b-%y')
    except:
        try:
            to_dt = pd.to_datetime(to_date)
            next_free = to_dt + timedelta(days=1)
            return next_free.strftime('%d-%b-%y')
        except:
            return ""

def format_date_for_sheet(date_obj):
    """Format date object to DD-MMM-YY format"""
    try:
        if isinstance(date_obj, str):
            date_obj = pd.to_datetime(date_obj)
        return date_obj.strftime('%d-%b-%y')
    except:
        return date_obj

def main():
    st.title("🚗 Vehicle Booking System")
    st.markdown("---")
    
    # Initialize Google Sheets
    client = init_google_sheets()
    
    if client is None:
        # Show helpful information and restart option
        st.markdown("---")
        st.subheader("🔧 Troubleshooting")
        
        col1, col2 = st.columns(2)
        with col1:
            st.markdown("""
            **To fix the credentials issue:**
            
            1. Open your `credentials.json` file
            2. Find the `"client_email"` field
            3. Copy that email address
            4. Open your Google Sheet
            5. Click "Share" button
            6. Add the service account email
            7. Give it "Editor" permissions
            8. Click "Send"
            """)
        
        with col2:
            st.markdown("""
            **Example credentials.json structure:**
            ```json
            {
              "client_email": "your-service@project.iam.gserviceaccount.com",
              ...
            }
            ```
            """)
        
        if st.button("🔄 Restart App After Fixing Credentials", type="primary"):
            init_google_sheets.clear()
            st.rerun()
        
        st.stop()
    
    # Sidebar for viewing bookings
    with st.sidebar:
        st.header("📋 View Bookings")
        
        # Restart/Reload button
        col_btn1, col_btn2 = st.columns(2)
        with col_btn1:
            if st.button("🔄 Refresh", use_container_width=True):
                st.rerun()
        with col_btn2:
            if st.button("🔄 Restart", use_container_width=True):
                # Clear cache and restart
                init_google_sheets.clear()
                st.rerun()
        
        df, worksheet = get_sheet_data(client)
        
        if not df.empty:
            st.subheader(f"Total Bookings: {len(df)}")
            
            # Vehicle status checker
            st.markdown("### 🔍 Check Vehicle Status")
            vehicle_ids = [''] + sorted(df['Vehicle_ID'].dropna().unique().tolist()) if 'Vehicle_ID' in df.columns else ['']
            selected_vehicle = st.selectbox("Select Vehicle ID", vehicle_ids)
            
            if selected_vehicle:
                status, from_date, to_date = get_vehicle_status(df, selected_vehicle)
                st.info(f"**Status:** {status}")
                if from_date and to_date:
                    st.write(f"**From:** {from_date}")
                    st.write(f"**To:** {to_date}")
    
    # Main form
    st.header("📝 Add / Edit Booking")
    
    with st.form("booking_form", clear_on_submit=True):
        col1, col2 = st.columns(2)
        
        with col1:
            vehicle_model = st.text_input("Vehicle Model:", placeholder="e.g., Maruti Swift")
            from_date = st.date_input("From Date:", value=datetime.now().date())
            to_date = st.date_input("To Date:", value=datetime.now().date())
            trip_from = st.text_input("Trip From:", placeholder="e.g., Solapur")
        
        with col2:
            vehicle_id = st.text_input("Vehicle ID:", placeholder="e.g., V01", key="vehicle_id_input")
            trip_to = st.text_input("Trip To:", placeholder="e.g., Pune")
            customer_name = st.text_input("Customer Name:", placeholder="e.g., ABC")
            mobile = st.text_input("Mobile:", placeholder="e.g., 720893789")
        
        col3, col4 = st.columns(2)
        with col3:
            save_booking = st.checkbox("Save Booking")
        with col4:
            cancel_booking = st.checkbox("Cancel")
        
        submitted = st.form_submit_button("Submit Booking", type="primary")
        
        if submitted and not cancel_booking:
            # Validation
            if not all([vehicle_model, vehicle_id, trip_from, trip_to, customer_name, mobile]):
                st.error("Please fill in all required fields!")
            elif from_date > to_date:
                st.error("From Date must be before or equal to To Date!")
            else:
                # Format dates
                from_date_str = format_date_for_sheet(from_date)
                to_date_str = format_date_for_sheet(to_date)
                next_free_date = calculate_next_free_date(to_date_str)
                
                # Check availability
                is_available, conflict_msg, conflict_booking = check_vehicle_availability(
                    df, vehicle_id, from_date_str, to_date_str
                )
                
                if is_available and save_booking:
                    # Prepare booking data
                    booking_data = {
                        'Model': vehicle_model,
                        'Vehicle_ID': vehicle_id,
                        'From_Date': from_date_str,
                        'To_Date': to_date_str,
                        'Next_Free_Date': next_free_date,
                        'Trip From': trip_from,
                        'Trip To': trip_to,
                        'Customer': customer_name,
                        'Mobile': mobile,
                        'Status': 'Booked',
                        'Conflict_Check': conflict_msg
                    }
                    
                    # Save to Google Sheets
                    booking_id = append_booking(client, booking_data)
                    
                    if booking_id:
                        st.success(f"✅ Booking saved successfully! Booking ID: {booking_id}")
                        st.balloons()
                        
                        # Display booking summary
                        st.subheader("📋 Booking Summary")
                        summary_col1, summary_col2 = st.columns(2)
                        with summary_col1:
                            st.write(f"**Booking ID:** {booking_id}")
                            st.write(f"**Vehicle Model:** {vehicle_model}")
                            st.write(f"**Vehicle ID:** {vehicle_id}")
                            st.write(f"**From Date:** {from_date_str}")
                            st.write(f"**To Date:** {to_date_str}")
                        with summary_col2:
                            st.write(f"**Next Free Date:** {next_free_date}")
                            st.write(f"**Trip From:** {trip_from}")
                            st.write(f"**Trip To:** {trip_to}")
                            st.write(f"**Customer:** {customer_name}")
                            st.write(f"**Mobile:** {mobile}")
                elif not is_available:
                    st.error(f"❌ Vehicle not available! {conflict_msg}")
                    if conflict_booking:
                        st.warning(f"Conflicting Booking ID: {conflict_booking}")
                else:
                    st.info("Please check 'Save Booking' to confirm the booking.")
        
        elif submitted and cancel_booking:
            st.info("Booking cancelled.")
    
    # Display all bookings in a table
    st.markdown("---")
    st.header("📊 All Bookings")
    
    if not df.empty:
        # Format the dataframe for display
        display_df = df.copy()
        st.dataframe(display_df, use_container_width=True, hide_index=True)
        
        # Download button
        csv = df.to_csv(index=False)
        st.download_button(
            label="📥 Download Bookings as CSV",
            data=csv,
            file_name=f"bookings_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
            mime="text/csv"
        )
    else:
        st.info("No bookings found. Create your first booking above!")

if __name__ == "__main__":
    main()

