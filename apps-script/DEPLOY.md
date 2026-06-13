# Manny's Valet Dropoff — Apps Script Deployment Guide

## Sheet
URL: https://docs.google.com/spreadsheets/d/1XQex6T3HN2Fr78Sgg7H1BM_-aT-mHkEyRsvTi4MNUaY/edit
Account: info@thebfsai.com

## Deploy Steps (one-time)

1. Open the sheet above
2. Click Extensions → Apps Script
3. Delete any existing code in Code.gs
4. Paste the full contents of Code.gs (in this folder)
5. Click Save (floppy disk icon)
6. Run setupSheets() once:
   - Click the function dropdown (top bar), select "setupSheets"
   - Click Run → Authorize when prompted
7. Deploy as Web App:
   - Click Deploy → New deployment
   - Type: Web App
   - Execute as: Me (info@thebfsai.com)
   - Who has access: Anyone
   - Click Deploy
   - Copy the Web App URL — this is the API endpoint for n8n

## API Endpoints

Base URL: [your-web-app-url]

### Create Booking (POST)
Body: { "action": "createBooking", "customer_name": "...", "customer_email": "...", "customer_phone": "...", "dropoff_date": "2026-06-16", "dropoff_time": "08:00 AM", "cal_event_id": "...", "source": "Landing Page" }

### Get All Bookings (GET)
?action=getBookings
?action=getBookings&status=Booked

### Get Single Booking (GET)
?action=getBooking&booking_id=MVD-0001

### Update Status (POST) — used by Kanban
Body: { "action": "updateStatus", "booking_id": "MVD-0001", "status": "Arrived" }
Valid statuses: Booked, En Route, Arrived, Processing, Completed, Cancelled

### Update Booking Fields (POST)
Body: { "action": "updateBooking", "booking_id": "MVD-0001", "refund_amount": "12.50", "staff_notes": "3 bags cans" }

## n8n Workflow (next step)
Once Web App URL is obtained, plug into:
- Booking webhook → createBooking → send confirmation email
- Status change webhook → updateStatus → send customer notification
