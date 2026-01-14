"""
Fleet Vehicle Booking System - Backend Module
Manages bookings, conflicts, and calendar views using Pandas
"""

import pandas as pd
from datetime import datetime, timedelta
import json
from typing import Dict, List, Optional, Tuple
import os


class BookingBackend:
    """Backend class for fleet booking management"""
    
    def __init__(self, data_file: str = "Booking_Data.xlsx"):
        """
        Initialize the booking backend
        
        Args:
            data_file: Path to Excel file storing booking data
        """
        self.data_file = data_file
        self.df = None
        self.expected_columns = [
            'booking_id', 'vehicle_id', 'model', 'from_date', 'to_date',
            'next_free_date', 'trip_from', 'trip_to', 'customer', 'mobile', 'status'
        ]
        self.load_bookings()
    
    def load_bookings(self) -> pd.DataFrame:
        """
        Load bookings from Excel file
        
        Returns:
            DataFrame with booking data
        """
        try:
            if os.path.exists(self.data_file):
                self.df = pd.read_excel(self.data_file)
                # Ensure all expected columns exist
                for col in self.expected_columns:
                    if col not in self.df.columns:
                        self.df[col] = ''
                # Convert date columns to datetime
                date_columns = ['from_date', 'to_date', 'next_free_date']
                for col in date_columns:
                    if col in self.df.columns:
                        self.df[col] = pd.to_datetime(self.df[col], errors='coerce')
            else:
                # Create empty DataFrame with expected columns
                self.df = pd.DataFrame(columns=self.expected_columns)
                self.save_bookings()
        except Exception as e:
            print(f"Error loading bookings: {e}")
            self.df = pd.DataFrame(columns=self.expected_columns)
        
        return self.df
    
    def save_bookings(self, df: Optional[pd.DataFrame] = None) -> bool:
        """
        Save bookings to Excel file
        
        Args:
            df: DataFrame to save (uses self.df if None)
            
        Returns:
            True if successful, False otherwise
        """
        try:
            data_to_save = df if df is not None else self.df
            
            # Ensure all columns exist
            for col in self.expected_columns:
                if col not in data_to_save.columns:
                    data_to_save[col] = ''
            
            # Select only expected columns in order
            data_to_save = data_to_save[self.expected_columns]
            
            # Save to Excel
            data_to_save.to_excel(self.data_file, index=False)
            self.df = data_to_save
            return True
        except Exception as e:
            print(f"Error saving bookings: {e}")
            return False
    
    def validate_booking(self, booking: Dict) -> Tuple[bool, str]:
        """
        Validate booking data
        
        Args:
            booking: Dictionary with booking data
            
        Returns:
            (is_valid, error_message)
        """
        # Check mandatory fields
        if not booking.get('customer') or not str(booking.get('customer')).strip():
            return False, "Customer name is required"
        
        if not booking.get('mobile') or not str(booking.get('mobile')).strip():
            return False, "Mobile number is required"
        
        # Check date fields
        try:
            from_date = pd.to_datetime(booking.get('from_date'))
            to_date = pd.to_datetime(booking.get('to_date'))
        except:
            return False, "Invalid date format"
        
        # Check to_date >= from_date
        if to_date < from_date:
            return False, "to_date must be greater than or equal to from_date"
        
        # Check vehicle_id
        if not booking.get('vehicle_id') or not str(booking.get('vehicle_id')).strip():
            return False, "Vehicle ID is required"
        
        return True, ""
    
    def conflict_check(self, booking: Dict, exclude_booking_id: Optional[str] = None) -> Tuple[bool, Optional[str]]:
        """
        Check for booking conflicts
        
        Conflict rule:
        same vehicle_id AND
        existing.from_date <= new.to_date AND
        existing.to_date >= new.from_date
        
        Args:
            booking: Dictionary with new booking data
            exclude_booking_id: Booking ID to exclude from conflict check (for edits)
            
        Returns:
            (has_conflict, conflicting_booking_id)
        """
        if self.df.empty:
            return False, None
        
        try:
            new_vehicle_id = str(booking.get('vehicle_id', '')).strip()
            new_from_date = pd.to_datetime(booking.get('from_date'))
            new_to_date = pd.to_datetime(booking.get('to_date'))
        except:
            return False, None
        
        # Filter bookings for same vehicle
        vehicle_bookings = self.df[self.df['vehicle_id'].astype(str).str.strip() == new_vehicle_id].copy()
        
        # Exclude current booking if editing
        if exclude_booking_id:
            vehicle_bookings = vehicle_bookings[
                vehicle_bookings['booking_id'].astype(str).str.strip() != str(exclude_booking_id).strip()
            ]
        
        # Check for conflicts
        for _, existing_booking in vehicle_bookings.iterrows():
            try:
                existing_from = pd.to_datetime(existing_booking['from_date'])
                existing_to = pd.to_datetime(existing_booking['to_date'])
                
                # Conflict rule: existing.from <= new.to AND existing.to >= new.from
                if existing_from <= new_to_date and existing_to >= new_from_date:
                    return True, str(existing_booking.get('booking_id', ''))
            except:
                continue
        
        return False, None
    
    def add_booking(self, booking: Dict) -> Tuple[bool, str, Optional[str]]:
        """
        Add a new booking
        
        Args:
            booking: Dictionary with booking data
            
        Returns:
            (success, message, booking_id)
        """
        # Validate
        is_valid, error_msg = self.validate_booking(booking)
        if not is_valid:
            return False, error_msg, None
        
        # Check for conflicts
        has_conflict, conflict_id = self.conflict_check(booking)
        if has_conflict:
            return False, f"Conflict with booking ID: {conflict_id}", None
        
        # Generate booking ID
        if not booking.get('booking_id'):
            existing_ids = self.df['booking_id'].dropna().tolist() if not self.df.empty else []
            numbers = []
            for bid in existing_ids:
                try:
                    num = int(str(bid).replace('BK_ID', '').replace('BK_', ''))
                    numbers.append(num)
                except:
                    pass
            next_num = max(numbers) + 1 if numbers else 1
            booking_id = f"BK_ID{next_num}"
        else:
            booking_id = str(booking.get('booking_id')).strip()
        
        # Calculate next_free_date
        to_date = pd.to_datetime(booking.get('to_date'))
        next_free_date = to_date + timedelta(days=1)
        
        # Create booking record
        new_booking = {
            'booking_id': booking_id,
            'vehicle_id': str(booking.get('vehicle_id', '')).strip(),
            'model': str(booking.get('model', '')).strip(),
            'from_date': pd.to_datetime(booking.get('from_date')),
            'to_date': pd.to_datetime(booking.get('to_date')),
            'next_free_date': next_free_date,
            'trip_from': str(booking.get('trip_from', '')).strip(),
            'trip_to': str(booking.get('trip_to', '')).strip(),
            'customer': str(booking.get('customer', '')).strip(),
            'mobile': str(booking.get('mobile', '')).strip(),
            'status': str(booking.get('status', 'BOOKED')).strip().upper()
        }
        
        # Add to DataFrame
        new_row = pd.DataFrame([new_booking])
        self.df = pd.concat([self.df, new_row], ignore_index=True)
        
        # Save
        if self.save_bookings():
            return True, f"Booking {booking_id} added successfully", booking_id
        else:
            return False, "Error saving booking", None
    
    def edit_booking(self, booking_id: str, updates: Dict) -> Tuple[bool, str]:
        """
        Edit an existing booking
        
        Args:
            booking_id: ID of booking to edit
            updates: Dictionary with fields to update
            
        Returns:
            (success, message)
        """
        if self.df.empty:
            return False, "No bookings found"
        
        # Find booking
        booking_mask = self.df['booking_id'].astype(str).str.strip() == str(booking_id).strip()
        if not booking_mask.any():
            return False, f"Booking {booking_id} not found"
        
        # Get existing booking
        existing_booking = self.df[booking_mask].iloc[0].to_dict()
        
        # Merge updates
        updated_booking = existing_booking.copy()
        updated_booking.update(updates)
        
        # Validate
        is_valid, error_msg = self.validate_booking(updated_booking)
        if not is_valid:
            return False, error_msg
        
        # Check for conflicts (exclude current booking)
        has_conflict, conflict_id = self.conflict_check(updated_booking, exclude_booking_id=booking_id)
        if has_conflict:
            return False, f"Conflict with booking ID: {conflict_id}"
        
        # Calculate next_free_date if to_date changed
        if 'to_date' in updates:
            to_date = pd.to_datetime(updates['to_date'])
            updated_booking['next_free_date'] = to_date + timedelta(days=1)
        elif 'next_free_date' not in updated_booking:
            to_date = pd.to_datetime(updated_booking['to_date'])
            updated_booking['next_free_date'] = to_date + timedelta(days=1)
        
        # Update DataFrame
        for key, value in updated_booking.items():
            if key in self.df.columns:
                if 'date' in key:
                    self.df.loc[booking_mask, key] = pd.to_datetime(value)
                else:
                    self.df.loc[booking_mask, key] = str(value).strip()
        
        # Save
        if self.save_bookings():
            return True, f"Booking {booking_id} updated successfully"
        else:
            return False, "Error saving booking"
    
    def delete_booking(self, booking_id: str) -> Tuple[bool, str]:
        """
        Delete a booking
        
        Args:
            booking_id: ID of booking to delete
            
        Returns:
            (success, message)
        """
        if self.df.empty:
            return False, "No bookings found"
        
        # Find and remove booking
        booking_mask = self.df['booking_id'].astype(str).str.strip() == str(booking_id).strip()
        if not booking_mask.any():
            return False, f"Booking {booking_id} not found"
        
        self.df = self.df[~booking_mask].reset_index(drop=True)
        
        # Save
        if self.save_bookings():
            return True, f"Booking {booking_id} deleted successfully"
        else:
            return False, "Error saving after deletion"
    
    def calendar_view(self, month: Optional[int] = None, year: Optional[int] = None) -> Dict:
        """
        Generate calendar view for specified month/year
        
        Args:
            month: Month number (1-12), None for current month
            year: Year number, None for current year
            
        Returns:
            Dictionary: calendar[vehicle_id][date] = {state, hover_payload}
        """
        # Set date range
        if month is None or year is None:
            today = datetime.now()
            month = month or today.month
            year = year or today.year
        
        # Get first and last day of month
        start_date = datetime(year, month, 1)
        if month == 12:
            end_date = datetime(year + 1, 1, 1) - timedelta(days=1)
        else:
            end_date = datetime(year, month + 1, 1) - timedelta(days=1)
        
        # Generate all dates in month
        date_range = pd.date_range(start=start_date, end=end_date, freq='D')
        date_strings = [d.strftime('%Y-%m-%d') for d in date_range]
        
        # Initialize calendar structure
        calendar = {}
        
        if self.df.empty:
            return calendar
        
        # Get all unique vehicles
        vehicles = self.df['vehicle_id'].dropna().unique().tolist()
        
        # Initialize calendar for all vehicles and dates
        for vehicle_id in vehicles:
            vehicle_id_str = str(vehicle_id).strip()
            calendar[vehicle_id_str] = {}
            for date_str in date_strings:
                calendar[vehicle_id_str][date_str] = {
                    'state': 'Avail',
                    'hover_payload': None
                }
        
        # Fill in booked dates
        for _, booking in self.df.iterrows():
            try:
                vehicle_id = str(booking['vehicle_id']).strip()
                from_date = pd.to_datetime(booking['from_date'])
                to_date = pd.to_datetime(booking['to_date'])
                
                # Skip if vehicle not in calendar
                if vehicle_id not in calendar:
                    continue
                
                # Mark all dates in booking range
                current_date = from_date
                while current_date <= to_date:
                    date_str = current_date.strftime('%Y-%m-%d')
                    
                    if date_str in calendar[vehicle_id]:
                        # Create hover payload
                        hover_payload = {
                            "customer": str(booking.get('customer', '')),
                            "mobile": str(booking.get('mobile', '')),
                            "from": from_date.strftime('%Y-%m-%d'),
                            "to": to_date.strftime('%Y-%m-%d'),
                            "trip": f"{booking.get('trip_from', '')} → {booking.get('trip_to', '')}",
                            "booking_id": str(booking.get('booking_id', '')),
                            "vehicle_id": vehicle_id,
                            "model": str(booking.get('model', ''))
                        }
                        
                        calendar[vehicle_id][date_str] = {
                            'state': 'Booked',
                            'hover_payload': hover_payload
                        }
                    
                    current_date += timedelta(days=1)
            except Exception as e:
                continue
        
        return calendar
    
    def get_booking_by_id(self, booking_id: str) -> Optional[Dict]:
        """
        Get booking by ID
        
        Args:
            booking_id: Booking ID to retrieve
            
        Returns:
            Dictionary with booking data or None
        """
        if self.df.empty:
            return None
        
        booking_mask = self.df['booking_id'].astype(str).str.strip() == str(booking_id).strip()
        if not booking_mask.any():
            return None
        
        booking = self.df[booking_mask].iloc[0].to_dict()
        
        # Convert dates to strings
        for key in ['from_date', 'to_date', 'next_free_date']:
            if key in booking and pd.notna(booking[key]):
                booking[key] = pd.to_datetime(booking[key]).strftime('%Y-%m-%d')
        
        return booking
    
    def get_all_bookings(self) -> pd.DataFrame:
        """
        Get all bookings
        
        Returns:
            DataFrame with all bookings
        """
        return self.df.copy() if self.df is not None else pd.DataFrame()


# Example usage and testing
if __name__ == "__main__":
    # Initialize backend
    backend = BookingBackend("Booking_Data.xlsx")
    
    # Example: Add a booking
    new_booking = {
        'vehicle_id': 'V01',
        'model': 'Maruti Swift',
        'from_date': '2026-01-04',
        'to_date': '2026-01-06',
        'trip_from': 'Solapur',
        'trip_to': 'Pune',
        'customer': 'ABC',
        'mobile': '720893789',
        'status': 'BOOKED'
    }
    
    success, message, booking_id = backend.add_booking(new_booking)
    print(f"Add booking: {success}, {message}, ID: {booking_id}")
    
    # Example: Get calendar view
    calendar = backend.calendar_view(month=1, year=2026)
    print(f"\nCalendar view for Jan 2026:")
    print(json.dumps(calendar, indent=2, default=str))
    
    # Example: Check conflicts
    test_booking = {
        'vehicle_id': 'V01',
        'from_date': '2026-01-05',
        'to_date': '2026-01-07'
    }
    has_conflict, conflict_id = backend.conflict_check(test_booking)
    print(f"\nConflict check: {has_conflict}, Conflict ID: {conflict_id}")

