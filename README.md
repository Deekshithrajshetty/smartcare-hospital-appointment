# SmartCare - Hospital Appointment Booking System

A web-based hospital appointment booking system built with Python (Flask) and SQLite.
Patients can book appointments, pay a small booking fee, and download prescriptions.
Admins can manage appointments, doctors' leave dates, queues, and export data.

## Features
- Patient registration and login, with OTP-based password reset
- Browse doctors by specialization, with ratings
- Appointment booking with slot checks and doctor leave dates
- Online payment (Razorpay test mode) or cash at counter
- Email notifications (optional)
- PDF prescriptions and a live queue tracker
- Admin dashboard with CSV and Excel export

## Screenshots
Add your pictures to a `screenshots` folder and show them like this:
### 🏥 Home Page
![Home Page](screenshots/home.png)

### 📅 Appointment Booking Page
![Booking Page](screenshots/booking.png)

### 📅 Appointment Booking - Second View
![Booking Page 2](screenshots/booking2.png)

### 🔐 Admin Dashboard
![Admin Dashboard](screenshots/admin.png)


## How to run on your computer
1. Install Python 3.9 or newer
2. Download this project and open a terminal in its folder
3. Install the requirements: `pip install -r requirements.txt`
4. Copy `.env.example` to a new file named `.env` and fill in your own values
5. Start the app: `python app.py`
6. Open http://localhost:5000 in your browser

The database file (`hospital.db`) is created automatically on first run, with sample doctors.

## Admin login
Open `/admin/login`. The username is `admin`. The password is whatever you set as `ADMIN_PASSWORD` in `.env` (the default for local testing is `admin123`).

## Notes
- Real keys and passwords live only in your local `.env` file, which is not uploaded to GitHub.
- Payments use Razorpay test mode. Get free test keys from the Razorpay dashboard.

## Author
Deekshith Raj - BCA, Mangalore University
