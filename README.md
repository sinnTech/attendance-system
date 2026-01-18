Attendance Tracker System


A Python-based attendance management system that tracks student attendance across multiple subjects, stores data in Excel, and sends email alerts for low attendance.

✨ Features
📝 Mark Attendance: Record attendance for different subjects

👥 Student Management: Add new students to the system

📊 View Records: Display attendance statistics and percentages

📧 Email Alerts: Send notifications to students with low attendance

📁 Excel Integration: All data stored in Excel format for easy access

📋 Prerequisites
Python Version
Python 3.6 or higher

Required Python Packages
Install the required packages using pip:

bash
pip install openpyxl

 Installation
Clone or download the project files

bash
git clone <repository-url>
cd attendance-tracker
Install dependencies

bash
pip install openpyxl
Run the application

bash
python attendance_system.py


📁 Project Structure
text
attendance-tracker/
│
├── attendance_system.py    # Main Python script
├── attendance.xlsx         # Excel database (auto-created)
├── README.md              # This file
🔧 Configuration
Excel File Setup
The system automatically creates attendance.xlsx with the following structure:

Roll Number	Student Email	CI	Python	DM	Total Classes	Attendance %
101	student1@example.com	0	0	0	0	0
Subject Codes
1: Computer Intelligence (CI)

2: Python Programming

3: Data Mining (DM)

📖 Usage Guide
Starting the System
bash
python attendance_system.py
Main Menu Options
1. Mark Attendance
Select subject code (1, 2, or 3)

Enter roll numbers of present students (comma-separated)

System updates attendance counts and calculates percentages

2. View Attendance Records
Displays all student records in tabular format

Shows attendance counts for each subject

Displays total classes and attendance percentage

3. Send Email Alerts
Sends email notifications to students with attendance below 75%

Requires Gmail credentials (use App Password for security)

Customizable threshold percentage

4. Add New Student
Add new students to the attendance sheet

Requires roll number and email address

Automatically initializes attendance records

5. Check File Status
Verifies Excel file accessibility

Checks read/write permissions

Useful for troubleshooting

6. Exit
Safely exit the application

📧 Email Configuration
For Gmail Users
Enable 2-Step Verification in your Google Account

Generate App Password:

Go to Google Account → Security → 2-Step Verification → App passwords

Generate password for "Mail"

Use the 16-character password in the application

Using the Email Feature
When prompted:

Email address: Your Gmail address

Password: Use the App Password (not your regular password)

🛠️ Troubleshooting
Common Issues
1. "Permission denied: 'attendance.xlsx'"
Solution: Close Microsoft Excel if it's open

Command: Run taskkill /f /im excel.exe in Command Prompt

Alternative: Run the script as Administrator

2. "Excel file not updating"
Ensure Excel is completely closed

Check file permissions

Verify the script has write access to the directory

3. "Email sending failed"
Verify App Password is correct

Check internet connection

Ensure 2-Step Verification is enabled

Check firewall settings

4. "Module not found" errors
Reinstall dependencies: pip install openpyxl

Check Python installation: python --version

Debug Mode
The system includes debug messages that show:

File paths being used

Roll number comparisons

Save operation status

Data verification

📊 Data Management
Backup Your Data
Regularly backup your attendance.xlsx file:

Copy the file to another location

Use version control

Create manual backups before major updates

Data Recovery
If the Excel file gets corrupted:

Delete the corrupted file

Run the application - it will create a new template

Manually re-enter student data

🔒 Security Notes
Email passwords: Never hardcode credentials in the script

Student data: Store sensitive information securely

Backups: Maintain regular backups of attendance data

File permissions: Restrict access to the attendance file

📈 Future Enhancements
Potential features to add:

Password protection

Data import/export (CSV, JSON)

Graphical reports and charts

Web interface

Multi-user support

Automated backup system

Attendance trend analysis

🤝 Contributing
Fork the repository

Create a feature branch

Commit your changes

Push to the branch

Create a Pull Request

📄 License
This project is open-source and available for educational and personal use.

❓ Getting Help
If you encounter issues:

Check the Troubleshooting section

Verify all prerequisites are installed

Ensure Excel is not running

Check file permissions

Contact support with error details

📞 Support
For questions or support:

Create an issue in the repository

Provide detailed error messages

Include steps to reproduce the issue
