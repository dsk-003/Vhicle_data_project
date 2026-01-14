"""
Example usage of the Booking Backend
Demonstrates all operations
"""

from booking_backend import BookingBackend
from datetime import datetime
import json


def main():
    # Initialize backend
    backend = BookingBackend("Booking_Data.xlsx")
    
    print("=" * 60)
    print("Fleet Booking System - Backend Usage Examples")
    print("=" * 60)
    
    # 1. Add Booking
    print("\n1. ADD BOOKING")
    print("-" * 60)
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
    print(f"Result: {success}")
    print(f"Message: {message}")
    print(f"Booking ID: {booking_id}")
    
    # 2. Add Another Booking (Different Vehicle)
    print("\n2. ADD ANOTHER BOOKING (Different Vehicle)")
    print("-" * 60)
    new_booking2 = {
        'vehicle_id': 'V05',
        'model': 'Honda City',
        'from_date': '2026-01-05',
        'to_date': '2026-01-07',
        'trip_from': 'Solapur',
        'trip_to': 'Pune',
        'customer': 'DEF',
        'mobile': '720893767',
        'status': 'BOOKED'
    }
    success, message, booking_id2 = backend.add_booking(new_booking2)
    print(f"Result: {success}")
    print(f"Message: {message}")
    print(f"Booking ID: {booking_id2}")
    
    # 3. Try to Add Conflicting Booking
    print("\n3. TRY TO ADD CONFLICTING BOOKING")
    print("-" * 60)
    conflicting_booking = {
        'vehicle_id': 'V01',  # Same vehicle
        'model': 'Maruti Swift',
        'from_date': '2026-01-05',  # Overlaps with first booking
        'to_date': '2026-01-07',
        'trip_from': 'Mumbai',
        'trip_to': 'Delhi',
        'customer': 'XYZ',
        'mobile': '9876543210',
        'status': 'BOOKED'
    }
    success, message, booking_id3 = backend.add_booking(conflicting_booking)
    print(f"Result: {success}")
    print(f"Message: {message}")
    print("(Should fail due to conflict)")
    
    # 4. Edit Booking
    print("\n4. EDIT BOOKING")
    print("-" * 60)
    if booking_id:
        updates = {
            'customer': 'ABC Updated',
            'mobile': '9999999999',
            'to_date': '2026-01-08'  # Extend booking
        }
        success, message = backend.edit_booking(booking_id, updates)
        print(f"Result: {success}")
        print(f"Message: {message}")
    
    # 5. Get Calendar View
    print("\n5. CALENDAR VIEW (January 2026)")
    print("-" * 60)
    calendar = backend.calendar_view(month=1, year=2026)
    
    # Print calendar in readable format
    for vehicle_id, dates in calendar.items():
        print(f"\nVehicle: {vehicle_id}")
        booked_dates = [date for date, info in dates.items() if info['state'] == 'Booked']
        if booked_dates:
            print(f"  Booked dates: {', '.join(booked_dates[:5])}...")  # Show first 5
            # Show hover payload for first booked date
            first_booked = booked_dates[0]
            hover = dates[first_booked]['hover_payload']
            if hover:
                print(f"  Sample hover payload:")
                print(f"    Customer: {hover['customer']}")
                print(f"    Mobile: {hover['mobile']}")
                print(f"    Trip: {hover['trip']}")
    
    # 6. Get Booking by ID
    print("\n6. GET BOOKING BY ID")
    print("-" * 60)
    if booking_id:
        booking = backend.get_booking_by_id(booking_id)
        if booking:
            print(f"Booking ID: {booking['booking_id']}")
            print(f"Vehicle: {booking['vehicle_id']}")
            print(f"Customer: {booking['customer']}")
            print(f"From: {booking['from_date']} To: {booking['to_date']}")
            print(f"Next Free: {booking['next_free_date']}")
    
    # 7. Conflict Check
    print("\n7. CONFLICT CHECK")
    print("-" * 60)
    test_booking = {
        'vehicle_id': 'V01',
        'from_date': '2026-01-10',
        'to_date': '2026-01-12'
    }
    has_conflict, conflict_id = backend.conflict_check(test_booking)
    print(f"Test booking: V01 from 2026-01-10 to 2026-01-12")
    print(f"Has conflict: {has_conflict}")
    if has_conflict:
        print(f"Conflicts with: {conflict_id}")
    else:
        print("No conflicts - booking is available")
    
    # 8. Get All Bookings
    print("\n8. GET ALL BOOKINGS")
    print("-" * 60)
    all_bookings = backend.get_all_bookings()
    print(f"Total bookings: {len(all_bookings)}")
    if not all_bookings.empty:
        print("\nBookings summary:")
        for _, booking in all_bookings.iterrows():
            print(f"  {booking['booking_id']}: {booking['vehicle_id']} "
                  f"({booking['from_date'].strftime('%Y-%m-%d')} to "
                  f"{booking['to_date'].strftime('%Y-%m-%d')}) - {booking['customer']}")
    
    # 9. Delete Booking
    print("\n9. DELETE BOOKING")
    print("-" * 60)
    if booking_id2:
        success, message = backend.delete_booking(booking_id2)
        print(f"Result: {success}")
        print(f"Message: {message}")
    
    print("\n" + "=" * 60)
    print("Examples completed!")
    print("=" * 60)


if __name__ == "__main__":
    main()

