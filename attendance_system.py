import openpyxl
from openpyxl import Workbook
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import datetime
import os

class AttendanceTracker:
    def __init__(self, filename="attendance.xlsx"):
        # Get absolute path
        self.filename = os.path.abspath(filename)
        print(f"📁 Using file: {self.filename}")
        
        self.subject_codes = {
            1: "Computer Intelligence (CI)",
            2: "Python",
            3: "Data Mining (DM)"
        }
        
        # Check if file exists, if not create it
        if not os.path.exists(self.filename):
            print("📝 Creating new attendance file...")
            self.create_template()
        else:
            print(f"✅ Found existing file: {self.filename}")
            print(f"   File size: {os.path.getsize(self.filename)} bytes")
    
    def create_template(self):
        """Create a new Excel file with template structure"""
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Attendance"
            
            # Write headers
            headers = ["Roll Number", "Student Email", "CI", "Python", "DM", "Total Classes", "Attendance %"]
            ws.append(headers)
            
            # Sample data
            sample_data = [
                [101, "student1@example.com", 0, 0, 0, 0, 0],
                [102, "student2@example.com", 0, 0, 0, 0, 0],
                [103, "student3@example.com", 0, 0, 0, 0, 0],
            ]
            
            for data in sample_data:
                ws.append(data)
            
            wb.save(self.filename)
            print(f"✅ Created template file: {self.filename}")
            
        except Exception as e:
            print(f"❌ Error creating template: {e}")
    
    def mark_attendance(self):
        """Mark attendance for a class"""
        print("\n" + "="*50)
        print("MARK ATTENDANCE")
        print("="*50)
        
        # Display subject options
        print("\nAvailable Subjects:")
        for code, subject in self.subject_codes.items():
            print(f"{code}: {subject}")
        
        # Get subject code
        while True:
            try:
                subject_code = int(input("\nEnter subject code (1/2/3): "))
                if subject_code in self.subject_codes:
                    break
                else:
                    print("Invalid code. Please enter 1, 2, or 3.")
            except ValueError:
                print("Please enter a valid number.")
        
        # Get roll numbers present
        print(f"\nMarking attendance for: {self.subject_codes[subject_code]}")
        print("Enter roll numbers present (comma separated, e.g., 101,102,103)")
        present_rolls = input("Roll numbers: ").strip()
        
        if present_rolls:
            present_list = [int(roll.strip()) for roll in present_rolls.split(",")]
        else:
            present_list = []
        
        print(f"\nDEBUG: Roll numbers entered: {present_list}")
        
        try:
            # Update attendance in Excel
            print(f"DEBUG: Loading workbook from {self.filename}")
            wb = openpyxl.load_workbook(self.filename)
            ws = wb.active
            
            print(f"DEBUG: Total rows in sheet: {ws.max_row}")
            
            # Get column index for subject (CI=column 3, Python=4, DM=5)
            subject_col = subject_code + 2
            print(f"DEBUG: Subject column: {subject_col}")
            
            updated_count = 0
            
            for row in range(2, ws.max_row + 1):
                roll_number = ws.cell(row=row, column=1).value
                roll_display = f"Row {row}, Roll: {roll_number}, Type: {type(roll_number)}"
                
                # Check if roll_number is in present_list
                if roll_number in present_list:
                    print(f"DEBUG: ✓ {roll_display} - PRESENT")
                    
                    # Get current attendance value
                    current = ws.cell(row=row, column=subject_col).value
                    if current is None:
                        current = 0
                    print(f"DEBUG:   Current attendance: {current}")
                    
                    # Increment attendance count
                    new_value = current + 1
                    ws.cell(row=row, column=subject_col, value=new_value)
                    print(f"DEBUG:   New attendance: {new_value}")
                    
                    # Update total classes
                    total = ws.cell(row=row, column=6).value
                    if total is None:
                        total = 0
                    new_total = total + 1
                    ws.cell(row=row, column=6, value=new_total)
                    print(f"DEBUG:   Total classes: {new_total}")
                    
                    updated_count += 1
                else:
                    print(f"DEBUG: ✗ {roll_display} - ABSENT")
            
            print(f"\nDEBUG: Updated {updated_count} students")
            
            # Calculate percentages
            print(f"\nDEBUG: Calculating percentages...")
            for row in range(2, ws.max_row + 1):
                total_present = 0
                for col in range(3, 6):  # Columns for subjects (CI, Python, DM)
                    val = ws.cell(row=row, column=col).value
                    if val is None:
                        val = 0
                    total_present += val
                
                total_classes = ws.cell(row=row, column=6).value
                if total_classes is None or total_classes == 0:
                    percentage = 0
                else:
                    percentage = (total_present / total_classes) * 100
                
                ws.cell(row=row, column=7, value=round(percentage, 2))
                print(f"DEBUG: Row {row}: {total_present}/{total_classes} = {percentage:.1f}%")
            
            # Save the workbook
            print(f"\nDEBUG: Attempting to save to {self.filename}")
            try:
                wb.save(self.filename)
                print("✅ DEBUG: Save successful!")
                
                # Verify the save worked
                print("\nDEBUG: Verifying save...")
                if os.path.exists(self.filename):
                    file_size = os.path.getsize(self.filename)
                    modified_time = datetime.datetime.fromtimestamp(os.path.getmtime(self.filename))
                    print(f"✅ File exists. Size: {file_size} bytes")
                    print(f"✅ Last modified: {modified_time}")
                    
                    # Show preview of updated data
                    print("\nUPDATED ATTENDANCE PREVIEW:")
                    print(f"{'Roll':<10} {'CI':<5} {'Python':<7} {'DM':<5} {'Total':<6} {'%':<6}")
                    print("-" * 50)
                    
                    for row in range(2, min(ws.max_row + 1, 6)):  # Show first few rows
                        roll = ws.cell(row=row, column=1).value
                        ci = ws.cell(row=row, column=3).value or 0
                        py = ws.cell(row=row, column=4).value or 0
                        dm = ws.cell(row=row, column=5).value or 0
                        total = ws.cell(row=row, column=6).value or 0
                        perc = ws.cell(row=row, column=7).value or 0
                        print(f"{roll:<10} {ci:<5} {py:<7} {dm:<5} {total:<6} {perc:<6.1f}")
                    
                else:
                    print("❌ ERROR: File doesn't exist after save!")
                
                print(f"\n✅ Attendance marked successfully for {len(present_list)} students!")
                
            except PermissionError:
                print("\n❌ PERMISSION ERROR: Cannot save file!")
                print("   Please make sure:")
                print("   1. Excel is completely closed")
                print("   2. File is not open in another program")
                print("   3. You have write permissions")
                
                # Try to save with a different name
                backup_name = f"attendance_backup_{datetime.datetime.now().strftime('%H%M%S')}.xlsx"
                try:
                    wb.save(backup_name)
                    print(f"   ✅ Saved backup as: {backup_name}")
                except:
                    print("   ❌ Could not save backup either.")
                    
            except Exception as save_error:
                print(f"\n❌ SAVE ERROR: {save_error}")
            
            finally:
                wb.close()
                
        except Exception as e:
            print(f"\n❌ ERROR loading workbook: {e}")
            print("   Please check if the file exists and is accessible.")
    
    def view_attendance(self):
        """View attendance records"""
        try:
            print(f"\nLoading attendance from: {self.filename}")
            wb = openpyxl.load_workbook(self.filename)
            ws = wb.active
            
            print("\n" + "="*60)
            print("ATTENDANCE RECORDS")
            print("="*60)
            print(f"{'Roll No':<10} {'Email':<25} {'CI':<5} {'Python':<7} {'DM':<5} {'Total':<6} {'%':<6}")
            print("-"*60)
            
            total_rows = 0
            for row in range(2, ws.max_row + 1):
                roll = ws.cell(row=row, column=1).value
                if roll is None:  # Skip empty rows
                    continue
                    
                email = ws.cell(row=row, column=2).value or ""
                ci = ws.cell(row=row, column=3).value or 0
                python = ws.cell(row=row, column=4).value or 0
                dm = ws.cell(row=row, column=5).value or 0
                total = ws.cell(row=row, column=6).value or 0
                percentage = ws.cell(row=row, column=7).value or 0
                
                # Shorten email for display
                display_email = email
                if len(email) > 20:
                    display_email = email[:17] + "..."
                
                print(f"{roll:<10} {display_email:<25} {ci:<5} {python:<7} {dm:<5} {total:<6} {percentage:<6.1f}")
                total_rows += 1
            
            print(f"\nTotal students: {total_rows}")
            wb.close()
            
        except Exception as e:
            print(f"Error viewing attendance: {e}")
    
    def send_email_alerts(self, threshold=75):
        """Send email alerts to students with low attendance"""
        print("\n" + "="*50)
        print("SEND EMAIL ALERTS")
        print("="*50)
        
        # Email configuration (Update these with your credentials)
        sender_email = input("Enter your email address: ")
        sender_password = input("Enter your email password (or app password): ")
        
        wb = openpyxl.load_workbook(self.filename)
        ws = wb.active
        
        low_attendance_students = []
        
        # Find students with low attendance
        for row in range(2, ws.max_row + 1):
            email = ws.cell(row=row, column=2).value
            percentage = ws.cell(row=row, column=7).value or 0
            
            if email and percentage < threshold:
                roll = ws.cell(row=row, column=1).value
                low_attendance_students.append({
                    'roll': roll,
                    'email': email,
                    'percentage': percentage
                })
        
        if not low_attendance_students:
            print("\nNo students with low attendance!")
            return
        
        print(f"\nFound {len(low_attendance_students)} students with attendance below {threshold}%")
        
        try:
            # Setup SMTP server (for Gmail)
            server = smtplib.SMTP('smtp.gmail.com', 587)
            server.starttls()
            server.login(sender_email, sender_password)
            
            sent_count = 0
            for student in low_attendance_students:
                # Create email
                msg = MIMEMultipart()
                msg['From'] = sender_email
                msg['To'] = student['email']
                msg['Subject'] = f"Attendance Alert - Roll No: {student['roll']}"
                
                body = f"""
Dear Student,

This is to inform you that your current attendance percentage is {student['percentage']:.1f}%, 
which is below the required minimum of {threshold}%.

Please ensure you attend classes regularly to maintain the required attendance percentage.

Best regards,
Attendance System
"""
                msg.attach(MIMEText(body, 'plain'))
                
                # Send email
                server.send_message(msg)
                print(f"Sent alert to Roll No {student['roll']} ({student['email']})")
                sent_count += 1
            
            server.quit()
            print(f"\nSuccessfully sent {sent_count} email alerts!")
            
        except Exception as e:
            print(f"Error sending emails: {str(e)}")
    
    def add_student(self):
        """Add a new student to the attendance sheet"""
        print("\n" + "="*50)
        print("ADD NEW STUDENT")
        print("="*50)
        
        roll = input("Enter roll number: ")
        email = input("Enter student email: ")
        
        wb = openpyxl.load_workbook(self.filename)
        ws = wb.active
        
        # Check if roll number already exists
        for row in range(2, ws.max_row + 1):
            existing_roll = ws.cell(row=row, column=1).value
            if existing_roll is not None and str(existing_roll) == str(roll):
                print(f"Roll number {roll} already exists!")
                wb.close()
                return
        
        # Add new student
        new_row = [
            int(roll),
            email,
            0,  # CI
            0,  # Python
            0,  # DM
            0,  # Total Classes
            0   # Percentage
        ]
        ws.append(new_row)
        
        wb.save(self.filename)
        wb.close()
        print(f"Student {roll} added successfully!")
    
    def check_file_status(self):
        """Check file status and permissions"""
        print("\n" + "="*50)
        print("FILE STATUS CHECK")
        print("="*50)
        
        print(f"File path: {self.filename}")
        print(f"File exists: {os.path.exists(self.filename)}")
        
        if os.path.exists(self.filename):
            print(f"File size: {os.path.getsize(self.filename)} bytes")
            print(f"Readable: {os.access(self.filename, os.R_OK)}")
            print(f"Writable: {os.access(self.filename, os.W_OK)}")
            
            # Check if file is open by another process
            try:
                with open(self.filename, 'a') as f:
                    print("File is not locked by another process")
            except PermissionError:
                print("❌ File is locked/locked by another process!")
            except Exception as e:
                print(f"File check error: {e}")
    
    def main_menu(self):
        """Display main menu"""
        while True:
            print("\n" + "="*50)
            print("ATTENDANCE TRACKER SYSTEM")
            print("="*50)
            print("1. Mark Attendance")
            print("2. View Attendance Records")
            print("3. Send Email Alerts (Low Attendance)")
            print("4. Add New Student")
            print("5. Check File Status")
            print("6. Exit")
            print("="*50)
            
            choice = input("Enter your choice (1-6): ")
            
            if choice == '1':
                self.mark_attendance()
            elif choice == '2':
                self.view_attendance()
            elif choice == '3':
                self.send_email_alerts()
            elif choice == '4':
                self.add_student()
            elif choice == '5':
                self.check_file_status()
            elif choice == '6':
                print("Goodbye!")
                break
            else:
                print("Invalid choice! Please enter 1-6.")


if __name__ == "__main__":
    print("🚀 Starting Attendance Tracker System...")
    print("🔍 Initializing...")
    
    # Kill Excel processes to prevent lock
    try:
        os.system("taskkill /f /im excel.exe 2>nul")
        print("✓ Closed any running Excel instances")
    except:
        pass
    
    tracker = AttendanceTracker()
    tracker.main_menu()