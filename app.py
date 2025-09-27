from email.mime.text import MIMEText
import smtplib
from flask import Flask, render_template, request, redirect, session, url_for, flash
import os
import pandas as pd
import datetime
import sys
import logging
import matplotlib.pyplot as plt
from flask_mail import Mail, Message

# # Set up logging
# logging.basicConfig(level=logging.ERROR)  # Change to ERROR to reduce output

# # Suppress Werkzeug's INFO logs
# logging.getLogger('werkzeug').setLevel(logging.ERROR)

# Simple error logging
def log_error(error_message):
    """
    Log errors to a file and print to console
    """
    timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    error_log_entry = f"{timestamp} - ERROR: {error_message}"
    
    # Write to log file
    try:
        with open('flask_app_errors.log', 'a') as log_file:
            log_file.write(error_log_entry + "\n")
    except Exception as log_error:
        print(f"Could not write to log file: {log_error}")
    
    # Print to console
    print(error_log_entry, file=sys.stderr)

# Optional: Global exception handler
def global_exception_handler(exctype, value, traceback):
    """
    Global exception handler to log unhandled exceptions
    """
    error_message = f"{exctype.__name__}: {value}"
    log_error(error_message)
    
    # Call the default exception handler
    sys.__excepthook__(exctype, value, traceback)

# Set the global exception handler
sys.excepthook = global_exception_handler

app = Flask(__name__, template_folder='templates')
app.secret_key = 'your_secret_key_here'  # Add a secure secret key

# Brevo Email Configuration
class EmailConfig:
    """
    Secure email configuration management with advanced debugging
    """
    BREVO_USERNAME = "8537e3002@smtp-brevo.com"
    BREVO_PASSWORD = "1DdxNIaR3nOhQKJ4"
    BREVO_SENDER = 'sem2.university2555@gmail.com'

    @classmethod
    def test_smtp_connection(cls):
        """
        Manually test SMTP connection with detailed logging
        """
        try:
            logging.basicConfig(level=logging.DEBUG)
            logger = logging.getLogger('SMTP_Debug')

            logger.info("🔍 Initiating SMTP Connection Test")
            logger.info(f"SMTP Server: smtp-relay.brevo.com")
            logger.info(f"SMTP Port: 587")
            logger.info(f"Username: {cls.BREVO_USERNAME}")
            
            masked_password = '*' * (len(cls.BREVO_PASSWORD) // 2) + cls.BREVO_PASSWORD[len(cls.BREVO_PASSWORD)//2:]
            logger.info(f"Password: {masked_password}")

            with smtplib.SMTP('smtp-relay.brevo.com', 587) as server:
                server.starttls()  # Start TLS encryption
                
                try:
                    server.login(cls.BREVO_USERNAME, cls.BREVO_PASSWORD)
                    logger.info("✅ SMTP Authentication Successful")
                    return True, "SMTP Authentication Successful"
                
                except smtplib.SMTPAuthenticationError as auth_error:
                    logger.error(f"❌ SMTP Authentication Failed: {auth_error}")
                    return False, f"Authentication Error: {auth_error}"
                
                except Exception as login_error:
                    logger.error(f"❌ Unexpected Login Error: {login_error}")
                    return False, f"Unexpected Login Error: {login_error}"

        except Exception as connection_error:
            logger.error(f"🚨 SMTP Connection Error: {connection_error}")
            return False, f"Connection Error: {connection_error}"

    @classmethod
    def configure_email(cls, app):
        """
        Configure email settings with comprehensive error handling
        """
        try:
            connection_status, message = cls.test_smtp_connection()
            
            if not connection_status:
                print(f"⚠️ SMTP Connection Test Failed: {message}")
                return None

            app.config['MAIL_SERVER'] = 'smtp-relay.brevo.com'
            app.config['MAIL_PORT'] = 587
            app.config['MAIL_USE_TLS'] = True
            app.config['MAIL_USE_SSL'] = False
            
            app.config['MAIL_USERNAME'] = cls.BREVO_USERNAME
            app.config['MAIL_PASSWORD'] = cls.BREVO_PASSWORD
            app.config['MAIL_DEFAULT_SENDER'] = cls.BREVO_SENDER
            
            mail = Mail(app)
            mail.debug = 2  # Enable detailed SMTP debugging
            
            return mail
        
        except Exception as config_error:
            print("🚨 SMTP Configuration Error:")
            print(f"Error Details: {str(config_error)}")
            import traceback
            traceback.print_exc()
            
            return None

    @classmethod
    def validate_credentials(cls):
        """
        Validate SMTP credentials before configuration
        """
        if not cls.BREVO_USERNAME:
            raise ValueError("SMTP Username cannot be empty")
        if not cls.BREVO_PASSWORD:
            raise ValueError("SMTP Password/Key cannot be empty")
        if '@' not in cls.BREVO_USERNAME:
            raise ValueError("Invalid SMTP Username format")

# Configure email with comprehensive error handling
try:
    mail = EmailConfig.configure_email(app)
    if mail is None:
        print("⚠️ Email configuration failed. Notifications will be disabled.")
except Exception as e:
    print(f"Fatal error in email configuration: {e}")
    mail = None

# Department-specific fees dictionary
DEPARTMENT_FEES = {
    'Computer Engineering': 100000,
    'Mechanical Engineering': 75000,
    'Electronics Engineering': 80000,
    'Civil Engineering': 85000
}

class STUDENT:
    def __init__(self, department, student_file='students.xlsx'):
        self.department = department
        self.student_file = student_file
        self.student_data = None  # Store logged-in student details
        self.attendance_file = 'attendance_records.txt'  # File to store attendance
        self.grades_file = f"{self.department}_grades.txt"  # File to store grades specific to department

    def login(self, student_id, password=''):
        """Log in using student ID and optional password."""
        try:
            if not student_id:
                print("Invalid input: Student ID is empty")
                return False

            if not os.path.exists(self.student_file):
                print(f"Student file not found: {self.student_file}")
                return False

            df = pd.read_excel(self.student_file)
            
            if not password:
                student = df[df["Mail ID"] == student_id]
            else:
                student = df[
                    (df["Mail ID"] == student_id) & 
                    (df["Password"] == password)
                ]
            
            if not student.empty:
                self.student_data = student.iloc[0].to_dict()
                
                if password:
                    self.mark_attendance()
                
                return True
            
            print("Student not found")
            return False
        except Exception as e:
            print(f"Error during student login: {e}")
            return False

    def mark_attendance(self):
        """Mark attendance for the logged-in student."""
        try:
            if not self.student_data:
                print("No student logged in")
                return False

            current_time = datetime.datetime.now()
            
            attendance_entry = (
                f"Email: {self.student_data['Mail ID']}, "
                f"Name: {self.student_data['Name']}, "
                f"Department: {self.department}, "
                f"Date: {current_time.strftime('%Y-%m-%d')}, "
                f"Time: {current_time.strftime('%H:%M:%S')}\n"
            )
            
            with open(self.attendance_file, 'a') as f:
                f.write(attendance_entry)
            
            print("Attendance marked successfully")
            return True
        except Exception as e:
            print(f"Error marking attendance: {e}")
            return False

    def view_attendance(self):
        """View attendance records for the logged-in student."""
        try:
            if not self.student_data:
                print("No student logged in")
                return []

            student_email = self.student_data['Mail ID']
            print(f"Searching attendance for email: {student_email}")
            
            attendance_records = []
            if os.path.exists(self.attendance_file):
                with open(self.attendance_file, 'r') as f:
                    lines = f.readlines()
                    filtered_records = [
                        line.strip() for line in lines 
                        if student_email.lower() in line.lower()
                    ]
                    
                    if filtered_records:
                        try:
                            filtered_records.sort(
                                key=lambda x: datetime.datetime.strptime(
                                    x.split('Date: ')[1].split(', Time:')[0], 
                                    '%Y-%m-%d'
                                ), 
                                reverse=True
                            )
                        except Exception as sort_error:
                            print(f"Error sorting records: {sort_error}")
                    
                    attendance_records = filtered_records
            
            print(f"Final attendance records: {attendance_records}")
            return attendance_records
        except Exception as e:
            print(f"Error viewing attendance: {e}")
            return []

    def take_exam(self, subject, questions):
        """Allow the student to take an exam and calculate grades."""
        if not self.student_data:
            return "You must be logged in to take an exam."

        correct_answers = 0
        for question, correct_answer in questions.items():
            print(f"Question: {question}")
            answer = input("Your answer: ").strip()
            if answer.lower() == correct_answer.lower():
                correct_answers += 1

        total_questions = len(questions)
        grade = (correct_answers / total_questions) * 100

        with open(self.grades_file, 'a') as file:
            file.write(f"{self.student_data['Mail ID']}, {grade:.2f}\n")

        return grade

    def add_student(self, student_data):
        """Add a new student record."""
        try:
            if os.path.exists(self.student_file):
                df = pd.read_excel(self.student_file)
            else:
                df = pd.DataFrame(columns=['Mail ID', 'Name', 'Password', 'Department', 'Parent Email', 'Fees'])
            
            if student_data['Mail ID'] in df['Mail ID'].values:
                return False
            
            student_data['Fees'] = DEPARTMENT_FEES.get(student_data['Department'], 0)
            
            new_row = pd.DataFrame([student_data])
            updated_df = pd.concat([df, new_row], ignore_index=True)
            updated_df.to_excel(self.student_file, index=False)
            return True
        except Exception as e:
            print(f"Error adding student: {e}")
            return False

class FACULTY:
    def __init__(self, department, faculty_file=None):
        self.department = department
        self.faculty_file = f'{department.lower()}_faculty.xlsx' if faculty_file is None else faculty_file
        self.faculty_data = None
        self.results_file = f"{self.department}_grades.txt"  # Results stored in text format

    def login(self, faculty_id, password):
        """Log in using faculty ID and password from department-specific file."""
        try:
            if not os.path.exists(self.faculty_file):
                print(f"Faculty file not found: {self.faculty_file}")
                return False

            df = pd.read_excel(self.faculty_file)
            
            faculty = df[
                (df["Email"] == faculty_id) & 
                (df["Password"] == password)
            ]
            
            if not faculty.empty:
                self.faculty_data = faculty.iloc[0].to_dict()
                return True
            
            return False
        except Exception as e:
            print(f"Error during faculty login: {e}")
            return False

    def view_results(self):
        """View results of all students in the department."""
        if not os.path.exists(self.results_file):
            return "No results found for the department."

        results = []
        with open(self.results_file, 'r') as file:
            for line in file.readlines():
                student_id, grade = line.strip().split(', ')
                results.append({"student_id": student_id, "grade": grade})

        return results

    def send_email(self, to_email, subject, body):
        """Send an email notification."""
        try:
            print("\n--- Email Sending Diagnostic ---")
            print(f"Sending email to: {to_email}")
            msg = Message(subject, recipients=[to_email], body=body)
            mail.send(msg)
            print(f"✅ Email sent successfully to {to_email}")
            return True  # Indicate success
        except Exception as e:
            print(f"Failed to send email: {e}")
            return False  # Indicate failure

    def notify_parents(self):
        """
        Identify students with low academic performance and send notifications.
        
        Returns:
            Rendered template with notification results
        """
        try:
            students_df = pd.read_excel('students.xlsx')
            department = self.department
            results_file = f"{department}_results.txt"
            
            low_performers = []
            notifications_sent = []
            notifications_failed = []
            
            with open(results_file, 'r') as f:
                results = f.readlines()
            
            for result in results:
                try:
                    student_email, score, percentage_str = result.strip().split(', ')
                    percentage = float(percentage_str.rstrip('%'))
                    
                    if percentage < 35:
                        student_row = students_df[students_df['Mail ID'] == student_email]
                        
                        if not student_row.empty:
                            student_name = student_row['Name'].values[0] if 'Name' in student_row.columns else 'Student'
                            parent_email = student_row['Parent Email'].values[0] if 'Parent Email' in student_row.columns else student_email
                            
                            notification_result = send_parent_notification(
                                parent_email, 
                                student_email, 
                                student_name, 
                                department, 
                                score, 
                                percentage
                            )
                            
                            if notification_result['status']:
                                notifications_sent.append(notification_result)
                            else:
                                notifications_failed.append(notification_result)
                            
                            low_performers.append({
                                'student_email': student_email,
                                'student_name': student_name,
                                'score': score,
                                'percentage': percentage
                            })
                
                except Exception as student_error:
                    print(f"Error processing student result: {result.strip()}")
                    print(f"Error details: {str(student_error)}")
            
            return render_template('low_performers.html', 
                                   low_performers=low_performers,
                                   notifications_sent=notifications_sent, 
                                   notifications_failed=notifications_failed)
        
        except Exception as e:
            print(f"Unexpected error in notify_parents: {str(e)}")
            import traceback
            traceback.print_exc()
            
            return render_template('low_performers.html', 
                                   low_performers=[],
                                   notifications_sent=0, 
                                   notifications_failed=1,
                                   failed_notifications=[{'reason': str(e)}])

class HOD:
    def __init__(self, department=None):
        self.department = department
        self.faculty_file = f"{department}_faculty.xlsx" if department else None
        self.hod_data = None
        
    def login(self, email, password):
        """Log in using HOD email and password."""
        if not email.endswith("@university.com"):
            return False
            
        email_prefix = email.split("@")[0]
        if not email_prefix.endswith("_hod"):
            return False
            
        department = email_prefix.replace("_hod", "")
        if not department:
            return False
            
        expected_password = f"hod_{department}_123"
        if password != expected_password:
            return False
            
        self.department = department
        self.faculty_file = f"{department}_faculty.xlsx"
        
        if not os.path.exists(self.faculty_file):
            df = pd.DataFrame({
                'First Name': [],
                'Last Name': [],
                'Email': [],
                'Password': [],
                'Birth Date': [],
                'Department': []
            })
            df.to_excel(self.faculty_file, index=False)
            
        return True
        
    def view_faculty(self):
        """View all faculty members in the department."""
        if not self.department or not os.path.exists(self.faculty_file):
            return []
        try:
            df = pd.read_excel(self.faculty_file)
            return df.to_dict(orient='records')
        except Exception as e:
            print(f"Error reading faculty data: {e}")
            return []
            
    def add_faculty(self, first_name, last_name, birth_date):
        """Add a new faculty member with auto-generated email and password."""
        if not self.department:
            return False, "Department not set"
            
        try:
            email = f"{first_name.lower()}.{last_name.lower()}@university.com"
            birth_day = birth_date.split('-')[2]  # Get day from YYYY-MM-DD
            password = f"{first_name[0].lower()}{last_name[0].lower()}{birth_day}"
            
            if os.path.exists(self.faculty_file):
                df = pd.read_excel(self.faculty_file)
            else:
                df = pd.DataFrame(columns=['First Name', 'Last Name', 'Email', 'Password', 'Birth Date', 'Department'])
                
            if not df.empty and email in df['Email'].values:
                return False, "Faculty with this email already exists"
                
            new_faculty = {
                'First Name': first_name,
                'Last Name': last_name,
                'Email': email,
                'Password': password,
                'Birth Date': birth_date,
                'Department': self.department
            }
            
            df = pd.concat([df, pd.DataFrame([new_faculty])], ignore_index=True)
            df.to_excel(self.faculty_file, index=False)
            return True, new_faculty
        except Exception as e:
            print(f"Error adding faculty: {e}")
            return False, str(e)
            
    def update_faculty(self, email, first_name, last_name, birth_date):
        """Update faculty details."""
        if not self.department:
            return False, "Department not set"
            
        try:
            df = pd.read_excel(self.faculty_file)
            if email not in df['Email'].values:
                return False, "Faculty not found"
                
            birth_day = birth_date.split('-')[2]  # Get day from YYYY-MM-DD
            password = f"{first_name[0].lower()}{last_name[0].lower()}{birth_day}"
            
            idx = df.index[df['Email'] == email].item()
            df.loc[idx, 'First Name'] = first_name
            df.loc[idx, 'Last Name'] = last_name
            df.loc[idx, 'Birth Date'] = birth_date
            df.loc[idx, 'Password'] = password
            
            df.to_excel(self.faculty_file, index=False)
            return True, "Faculty updated successfully"
        except Exception as e:
            print(f"Error updating faculty: {e}")
            return False, str(e)
            
    def delete_faculty(self, email):
        """Delete a faculty member."""
        if not self.department:
            return False, "Department not set"
            
        try:
            df = pd.read_excel(self.faculty_file)
            if email not in df['Email'].values:
                return False, "Faculty not found"
                
            df = df[df['Email'] != email]
            df.to_excel(self.faculty_file, index=False)
            return True, "Faculty deleted successfully"
        except Exception as e:
            print(f"Error deleting faculty: {e}")
            return False, str(e)

    def view_results_graph(self):
        """Generate a graph of all students' results in the department."""
        try:
            results_file = f"{self.department}_results.txt"
            if not os.path.exists(results_file):
                return None
            
            scores = []
            with open(results_file, 'r') as file:
                for line in file.readlines():
                    student_id, score, percentage = line.strip().split(', ')
                    scores.append(float(percentage.rstrip('%')))
            
            plt.figure(figsize=(10, 6))
            plt.hist(scores, bins=10, color='blue', alpha=0.7)
            plt.title(f'Student Results Distribution for {self.department}')
            plt.xlabel('Percentage')
            plt.ylabel('Number of Students')
            plt.grid(axis='y', alpha=0.75)
            plt.axvline(x=35, color='red', linestyle='dashed', linewidth=1, label='Passing Threshold (35%)')
            plt.legend()
            
            graph_file = f"static/{self.department.upper()}_results_graph.png"
            plt.savefig(graph_file)
            plt.close()
            return graph_file
        
        except Exception as e:
            print(f"Error generating results graph: {e}")
            return None

    def filter_students_by_department(self):
        """Filter students by department."""
        try:
            if not self.department:
                return []

            df = pd.read_excel('students.xlsx')
            filtered_students = df[df['Department'] == self.department]
            return filtered_students.to_dict(orient='records')
        
        except Exception as e:
            print(f"Error filtering students by department: {e}")
            return []

class HeadOfAdmission:
    def __init__(self, student_file='students.xlsx'):
        self.student_file = student_file

    def login(self, username, password):
        """Log in using the fixed admin credentials."""
        return username == "admin" and password == "nks@071205"

    def view_students(self):
        """View all student records."""
        try:
            if os.path.exists(self.student_file):
                df = pd.read_excel(self.student_file)
                return df.to_dict(orient='records')
            return []
        except Exception as e:
            print(f"Error reading student data: {e}")
            return []

    def add_student(self, student_data):
        """Add a new student record and send email notification."""
        try:
            print(".......1")
            if os.path.exists(self.student_file):
                df = pd.read_excel(self.student_file)
            else:
                df = pd.DataFrame(columns=['Mail ID', 'Name', 'Password', 'Department', 'Parent Email', 'Fees'])
            
            if student_data['Mail ID'] in df['Mail ID'].values:
                flash("Student already exists.", "error")
                return False
            
            student_data['Fees'] = DEPARTMENT_FEES.get(student_data['Department'], 0)
            
            new_row = pd.DataFrame([student_data])
            updated_df = pd.concat([df, new_row], ignore_index=True)
            updated_df.to_excel(self.student_file, index=False)

            # Prepare email notification
            subject = "Welcome to the University"
            body = f"""
Dear {student_data['Name']},

Welcome to the University!

Your account has been created successfully. Here are your login details:

Email: {student_data['Mail ID']}
Password: {student_data['Password']}

Please keep this information safe and do not share it with anyone.

Best regards,
University Administration
"""
            # Use the send_email method from the FACULTY class
            faculty = FACULTY(student_data['Department'])
            email_sent = faculty.send_email(student_data['Mail ID'], subject, body)
            print("email sent", email_sent)
            if email_sent:
                print("Student added successfully and email sent!", "success")
            else:
                print("Student added successfully, but failed to send email.", "warning")
            
            return True
        except Exception as e:
            print(f"Error adding student: {e}")
            print("Failed to add student or send email.", "error")
            return False

    def update_student(self, email, updated_data):
        """Update student details by email."""
        try:
            if not os.path.exists(self.student_file):
                return False

            df = pd.read_excel(self.student_file)
            if email not in df['Mail ID'].values:
                return False

            for field, value in updated_data.items():
                if value:
                    df.loc[df['Mail ID'] == email, field] = value

            df.to_excel(self.student_file, index=False)
            return True
        except Exception as e:
            print(f"Error updating student: {e}")
            return False

    def delete_student(self, email):
        """Delete a student record by email."""
        try:
            if not os.path.exists(self.student_file):
                return False

            df = pd.read_excel(self.student_file)
            if email not in df['Mail ID'].values:
                return False

            df = df[df['Mail ID'] != email]
            df.to_excel(self.student_file, index=False)
            return True
        except Exception as e:
            print(f"Error deleting student: {e}")
            return False

    def get_student(self, email):
        """Get student details by email."""
        try:
            if not os.path.exists(self.student_file):
                return None

            df = pd.read_excel(self.student_file)
            student = df[df['Mail ID'] == email]
            if student.empty:
                return None
            return student.iloc[0].to_dict()
        except Exception as e:
            print(f"Error getting student details: {e}")
            return None

class University:
    def __init__(self):
        pass
        
    def get_user_choice(self):
        return request.form.get('choice')
        
    def handle_user_choice(self, choice):
        if choice == 'student':
            return redirect(url_for('student_login_page'))
        elif choice == 'faculty':
            return redirect(url_for('faculty_login_page'))
        elif choice == 'hod':
            return redirect(url_for('hod_login_page'))
        elif choice == 'admission':
            return redirect(url_for('admission_login_page'))
        return redirect(url_for('index'))

def send_parent_notification(parent_email, student_email, student_name, department, score, percentage):
    """
    Send email notification to parent about student's low academic performance
    """
    try:
        if not parent_email or '@' not in parent_email:
            print(f"Invalid parent email: {parent_email}")
            return {
                'status': False,
                'student_email': student_email,
                'parent_email': parent_email,
                'reason': 'Invalid parent email address'
            }
        
        print("\n--- Email Sending Diagnostic ---")
        print(f"Attempting to send email to: {parent_email}")
        print(f"About student: {student_name} ({student_email})")
        print(f"SMTP Server: {app.config.get('MAIL_SERVER')}")
        print(f"SMTP Port: {app.config.get('MAIL_PORT')}")
        print(f"Sender: {app.config.get('MAIL_DEFAULT_SENDER')}")
        
        masked_password = '*' * len(app.config.get('MAIL_PASSWORD', ''))
        print(f"SMTP Username: {app.config.get('MAIL_USERNAME')}")
        print(f"Password: {masked_password}")
        
        subject = f"Academic Performance Alert for {student_name}"
        body = f"""
Dear Parent,

This is to inform you about your child's recent academic performance.

Student Details:
- Name: {student_name}
- Email: {student_email}
- Department: {department}

Exam Performance:
- Score: {score}
- Percentage: {percentage:.2f}%

Your child's performance is below the acceptable threshold of 35%. 
We recommend a detailed review and discussion to improve academic performance.

Please contact the department for further guidance.

Best regards,
College Administration
"""
        
        msg = Message(
            subject, 
            sender=app.config['MAIL_DEFAULT_SENDER'], 
            recipients=[parent_email],
            body=body
        )
        
        try:
            mail.send(msg)
            print(f"✅ Email sent successfully to {parent_email}")
            return {
                'status': True,
                'student_email': student_email,
                'parent_email': parent_email,
                'reason': 'Email sent successfully'
            }
        
        except Exception as send_error:
            error_message = str(send_error)
            print(f"❌ Email Sending Failed to {parent_email}")
            print(f"Error Type: {type(send_error).__name__}")
            print(f"Error Details: {error_message}")
            
            if 'authentication' in error_message.lower():
                reason = 'SMTP Authentication Failed'
            elif 'connection' in error_message.lower():
                reason = 'SMTP Connection Error'
            elif 'recipient' in error_message.lower():
                reason = 'Invalid Recipient Email'
            else:
                reason = 'Unknown SMTP Error'
            
            return {
                'status': False,
                'student_email': student_email,
                'parent_email': parent_email,
                'reason': reason
            }
    
    except Exception as unexpected_error:
        print("🚨 Unexpected error in email notification process")
        print(f"Error Type: {type(unexpected_error).__name__}")
        print(f"Error Details: {str(unexpected_error)}")
        
        return {
            'status': False,
            'student_email': student_email,
            'parent_email': parent_email,
            'reason': 'Unexpected error during email preparation'
        }

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/handle_choice', methods=['POST'])
def handle_choice():
    choice = request.form.get('choice')
    if choice == 'student':
        return redirect(url_for('student_login_page'))
    elif choice == 'faculty':
        return redirect(url_for('faculty_login_page'))
    elif choice == 'hod':
        return redirect(url_for('hod_login_page'))
    elif choice == 'admission':
        return redirect(url_for('admission_login_page'))
    return redirect(url_for('index'))

@app.route('/student_login', methods=['GET', 'POST'])
def student_login():
    try:
        if request.method == 'POST':
            print(f"Received form data: {dict(request.form)}")
            
            required_fields = ['student_id', 'password', 'department']
            for field in required_fields:
                if field not in request.form or not request.form[field].strip():
                    print(f"Missing or empty field: {field}")
                    return render_template('student_login.html', message=f"Please provide {field}")
            
            student_id = request.form['student_id']
            password = request.form['password']
            department = request.form['department']
            
            student = STUDENT(department)
            
            if student.login(student_id, password):
                session['student_id'] = student_id
                session['department'] = department
                
                if student.student_data:
                    session['student_name'] = student.student_data.get('Name', 'Student')
                
                print(f"Successful login for student ID: {student_id}")
                return redirect(url_for('student_dashboard'))
            else:
                print(f"Login failed for student ID: {student_id}")
                return render_template('student_login.html', message="Invalid credentials")
        
        return render_template('student_login.html')
    
    except Exception as e:
        print(f"Unexpected error in student_login: {str(e)}")
        return render_template('student_login.html', message="An unexpected error occurred")

@app.route('/student_dashboard')
def student_dashboard():
    if 'student_id' not in session:
        return redirect(url_for('student_login'))
    
    student_id = session.get('student_id')
    department = session.get('department')
    student_name = session.get('student_name', 'Student')
    
    try:
        student_file = 'students.xlsx'
        df = pd.read_excel(student_file)
        
        student_details = df[df['Mail ID'] == student_id]
        
        if not student_details.empty:
            student_data = student_details.iloc[0].to_dict()
        else:
            student_data = {
                'Mail ID': student_id,
                'Name': student_name,
                'Department': department
            }
    except Exception as e:
        student_data = {
            'Mail ID': student_id,
            'Name': student_name,
            'Department': department
        }
    
    return render_template('student_dashboard.html', 
                           student_data=student_data)

@app.route('/view_attendance', methods=['GET'])
def view_attendance():
    if 'student_id' not in session:
        return redirect(url_for('student_login'))
    
    student_id = session.get('student_id')
    department = session.get('department')
    
    print(f"Session student_id: {student_id}")
    print(f"Session department: {department}")
    
    student = STUDENT(department)
    
    login_result = student.login(student_id, '')  
    print(f"Login result: {login_result}")
    
    if student.student_data:
        print(f"Logged in student data: {student.student_data}")
    else:
        print("No student data found after login")
    
    attendance_records = student.view_attendance()
    
    print(f"Route attendance records: {attendance_records}")
    
    return render_template('view_attendence.html', attendance_records=attendance_records)

@app.route('/take_exam', methods=['GET', 'POST'])
def take_exam():
    if 'student_id' not in session:
        return redirect(url_for('student_login'))
    
    student_id = session.get('student_id')
    department = session.get('department')
    
    student = STUDENT(department)
    
    if not student.login(student_id, ''):
        return redirect(url_for('student_login'))
    
    if request.method == 'POST':
        return submit_exam()
    
    exam_questions = [
        {
            'id': 1,
            'text': 'What is the capital of France?',
            'options': ['London', 'Paris', 'Berlin', 'Madrid']
        },
        {
            'id': 2,
            'text': 'Which planet is known as the Red Planet?',
            'options': ['Venus', 'Mars', 'Jupiter', 'Saturn']
        },
        {
            'id': 3,
            'text': 'What is 2 + 2?',
            'options': ['3', '4', '5', '6']
        }
    ]
    
    return render_template(
        'take_exam.html', 
        department=department,
        total_questions=len(exam_questions),
        questions=exam_questions
    )

@app.route('/submit_exam', methods=['POST'])
def submit_exam():
    print("Request Method:", request.method)
    print("Request Form Data:", request.form)
    
    if 'student_id' not in session:
        print("No student ID in session")
        return redirect(url_for('student_login'))
    
    student_id = session.get('student_id')
    department = session.get('department')
    
    print(f"Session student_id: {student_id}")
    print(f"Session department: {department}")
    
    student = STUDENT(department)
    
    if not student.login(student_id, ''):
        print("Student login failed")
        return redirect(url_for('student_login'))
    
    try:
        submitted_answers = {}
        for key, value in request.form.items():
            print(f"Processing form key: {key}, value: {value}")
            if key.startswith('question_'):
                question_id = key.split('_')[1]
                submitted_answers[question_id] = value
        
        print("Submitted Answers:", submitted_answers)
        
        if not submitted_answers:
            print("No answers submitted")
            return "No answers were submitted", 400
        
        correct_answers = {
            '1': 'Paris',
            '2': 'Mars',
            '3': '4'
        }
        
        print("Correct Answers:", correct_answers)
        
        score_details = []
        score = sum(1 for q_id, submitted_answer in submitted_answers.items() 
                    if submitted_answer == correct_answers.get(q_id, ''))
        total_questions = len(correct_answers)
        
        print(f"Final Score: {score}/{total_questions}")
        
        results_file = f"{department}_results.txt"
        
        result_entry = (
            f"{student.student_data['Mail ID']}, "
            f"{score}/{total_questions}, "
            f"{(score/total_questions)*100:.2f}%\n"
        )
        
        with open(results_file, 'a') as f:
            f.write(result_entry)
        
        return render_template(
            'exam_result.html', 
            score=score, 
            total_questions=total_questions,
            grade=(score/total_questions)*100
        )
    
    except Exception as e:
        print(f"Detailed Error in submit_exam:")
        import traceback
        traceback.print_exc()
        
        return f"An error occurred while submitting the exam: {str(e)}", 500

@app.route('/student_login_page', methods=['GET'])
def student_login_page():
    return render_template('student_login.html')

@app.route('/faculty_login_page', methods=['GET'])
def faculty_login_page():
    return render_template('faculty_login.html')

@app.route('/hod_login_page', methods=['GET'])
def hod_login_page():
    return render_template('hod_login.html')

@app.route('/admission_login_page', methods=['GET'])
def admission_login_page():
    return render_template('head_of_admission_login.html')

@app.route('/faculty_login', methods=['GET', 'POST'])
def faculty_login():
    try:
        if request.method == 'POST':
            print(f"Received form data: {dict(request.form)}")
            
            required_fields = ['faculty_id', 'password', 'department']
            for field in required_fields:
                if field not in request.form or not request.form[field].strip():
                    print(f"Missing or empty field: {field}")
                    return render_template('faculty_login.html', message=f"Please provide {field}")
            
            faculty_id = request.form['faculty_id']
            password = request.form['password']
            department = request.form['department']
            
            try:
                faculty = FACULTY(department)
                
                if faculty.login(faculty_id, password):
                    session['faculty_id'] = faculty_id
                    session['department'] = department
                    
                    if faculty.faculty_data:
                        session['faculty_name'] = faculty.faculty_data.get('Name', 'Faculty Member')
                    
                    print(f"Successful login for faculty ID: {faculty_id}")
                    return redirect(url_for('faculty_dashboard'))
                else:
                    print(f"Login failed for faculty ID: {faculty_id}")
                    return render_template('faculty_login.html', message="Invalid credentials")
            
            except Exception as read_error:
                print(f"Error during faculty login: {str(read_error)}")
                return render_template('faculty_login.html', message="An unexpected error occurred")
        
        return render_template('faculty_login.html')
    
    except Exception as e:
        print(f"Unexpected error in faculty_login: {str(e)}")
        return render_template('faculty_login.html', message="An unexpected error occurred")

@app.route('/faculty_dashboard', methods=['GET'])
def faculty_dashboard():
    if 'faculty_id' not in session:
        return redirect(url_for('faculty_login'))
    
    faculty_id = session.get('faculty_id')
    department = session.get('department')
    faculty_name = session.get('faculty_name', 'Faculty Member')
    
    try:
        faculty_file = f'{department.lower()}_faculty.xlsx'
        df = pd.read_excel(faculty_file)
        
        faculty_details = df[df['Email'] == faculty_id]
        
        if not faculty_details.empty:
            faculty = faculty_details.iloc[0].to_dict()
        else:
            faculty = {
                'Email': faculty_id,
                'Name': faculty_name,
                'Department': department
            }
    except Exception as e:
        faculty = {
            'Email': faculty_id,
            'Name': faculty_name,
            'Department': department
        }
    
    return render_template('faculty_dashboard.html', 
                           faculty=faculty, 
                           faculty_id=faculty_id, 
                           department=department, 
                           faculty_name=faculty_name)

@app.route('/hod_login', methods=['GET', 'POST'])
def hod_login():
    if request.method == 'POST':
        email = request.form.get('email')
        password = request.form.get('password')
        
        hod = HOD()
        if hod.login(email, password):
            session['hod_id'] = email
            session['department'] = hod.department
            return redirect(url_for('hod_dashboard'))
        return render_template('login_error.html', retry_url=url_for('hod_login'), message='Invalid HOD credentials. Please try again.')
    return render_template('hod_login.html')

@app.route('/hod_dashboard', methods=['GET'])
def hod_dashboard():
    if 'hod_id' not in session:
        return redirect(url_for('hod_login'))
    department = session.get('department')
    hod = HOD(department)
    faculty_list = hod.view_faculty()
    return render_template('hod_dashboard.html', department=department, faculty_list=faculty_list)

@app.route('/view_faculty', methods=['GET'])
def view_faculty():
    if 'hod_id' not in session:
        return redirect(url_for('hod_login'))
    department = session.get('department')
    hod = HOD(department)
    faculty_list = hod.view_faculty()
    return render_template('view_faculty.html', faculty=faculty_list, department=department)

@app.route('/add_faculty', methods=['GET', 'POST'])
def add_faculty():
    if 'hod_id' not in session:
        return redirect(url_for('hod_login'))
    
    if request.method == 'POST':
        first_name = request.form['first_name']
        last_name = request.form['last_name']
        birth_date = request.form['birth_date']
        
        department = session.get('department')
        hod = HOD(department)
        success, message = hod.add_faculty(first_name, last_name, birth_date)
        if success:
            return redirect(url_for('view_faculty'))
        return message
        
    return render_template('add_faculty.html', department=session.get('department'))

@app.route('/update_faculty/<email>', methods=['GET', 'POST'])
def update_faculty(email):
    if 'hod_id' not in session:
        return redirect(url_for('hod_login'))
        
    department = session.get('department')
    hod = HOD(department)
    
    if request.method == 'POST':
        first_name = request.form['first_name']
        last_name = request.form['last_name']
        birth_date = request.form['birth_date']
        
        success, message = hod.update_faculty(email, first_name, last_name, birth_date)
        if success:
            return redirect(url_for('view_faculty'))
        return message
        
    faculty_list = hod.view_faculty()
    faculty_data = next((f for f in faculty_list if f['Email'] == email), None)
    if faculty_data:
        return render_template('update_faculty.html', faculty=faculty_data, department=department)
    return "Faculty not found"

@app.route('/remove_faculty/<department>/<email>', methods=['GET', 'POST'])
def remove_faculty(department, email):
    if 'hod_id' not in session:
        return redirect(url_for('hod_login'))
    
    hod = HOD(department)
    faculty_list = hod.view_faculty()
    faculty = next((f for f in faculty_list if f['Email'] == email), None)
    
    if not faculty:
        return "Faculty not found"
    
    if request.method == 'POST':
        success, message = hod.delete_faculty(faculty['Email'])
        if success:
            return redirect(url_for('hod_dashboard'))
        return render_template('error.html', message=message, retry_url=url_for('hod_dashboard'))
    
    return render_template('confirm_delete_faculty.html', faculty=faculty, department=department)

@app.route('/head_of_admission_login', methods=['GET', 'POST'])
def head_of_admission_login():
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')
        
        head = HeadOfAdmission()
        if head.login(username, password):
            session['admin'] = True
            return redirect(url_for('head_of_admission_dashboard'))
        return render_template('login_error.html')
    return render_template('head_of_admission_login.html')

@app.route('/head_of_admission_dashboard', methods=['GET'])
def head_of_admission_dashboard():
    if 'admin' not in session:
        return redirect(url_for('head_of_admission_login'))
    
    try:
        head = HeadOfAdmission()
        students = head.view_students()
        if isinstance(students, str):
            students = []
    except Exception as e:
        print(f"Error fetching student data: {e}")
        students = []
    
    return render_template('head_of_admission_dashboard.html', students=students)

@app.route('/view_admissions', methods=['GET'])
def view_admissions():
    if 'admin' not in session:
        return redirect(url_for('head_of_admission_login'))
    
    try:
        df = pd.read_excel('students.xlsx')
        df = df[df['Department'] != 'Admin']
        students = df.to_dict('records')
        students.sort(key=lambda x: x['Department'])
        
        return render_template(
            'view_admissions.html', 
            students=students
        )
    
    except Exception as e:
        print(f"Error in view_admissions: {e}")
        return "An error occurred while fetching student data", 500

@app.route('/add_admission', methods=['GET', 'POST'])
def add_admission():
    if 'admin' not in session:
        return redirect(url_for('head_of_admission_login'))
    
    if request.method == 'POST':
        try:
            student_data = {
                'Mail ID': request.form['email'],
                'Name': request.form['name'],
                'Password': request.form['password'],
                'Department': request.form['department'],
                'Parent Email': request.form.get('parent_email', '')
            }
            
            student = STUDENT(student_data['Department'])
            result = student.add_student(student_data)
            
            if result:
                fees = DEPARTMENT_FEES.get(student_data['Department'], 0)
                success_message = (
                    f"Student {student_data['Name']} added successfully!\n"
                    f"Department: {student_data['Department']}\n"
                    f"Fees: ₹{fees:,}"
                )
                return render_template('add_admission.html', 
                                       success_message=success_message, 
                                       departments=list(DEPARTMENT_FEES.keys()))
            else:
                error_message = "Student already exists or could not be added."
                return render_template('add_admission.html', 
                                       error_message=error_message, 
                                       departments=list(DEPARTMENT_FEES.keys()))
        
        except Exception as e:
            error_message = f"An error occurred: {str(e)}"
            return render_template('add_admission.html', 
                                   error_message=error_message, 
                                   departments=list(DEPARTMENT_FEES.keys()))
    
    return render_template('add_admission.html', 
                           departments=list(DEPARTMENT_FEES.keys()))

@app.route('/update_admission', methods=['GET', 'POST'])
def update_admission():
    if 'admin' not in session:
        return redirect(url_for('head_of_admission_login'))
    
    head = HeadOfAdmission()
    
    if request.method == 'POST':
        email = request.form.get('email')
        
        updated_data = {
            'Name': request.form.get('name'),
            'Department': request.form.get('department'),
            'Parent Email': request.form.get('parent_email'),
            'Password': request.form.get('password')
        }
        
        updated_data = {k: v for k, v in updated_data.items() if v}
        
        if head.update_student(email, updated_data):
            return redirect(url_for('view_admissions'))
        return "Failed to update student", 400
    
    email = request.args.get('email')
    student = head.get_student(email) if email else None
    
    return render_template('update_admission.html', student=student)

@app.route('/delete_admission', methods=['GET', 'POST'])
def delete_admission():
    if 'admin' not in session:
        return redirect(url_for('head_of_admission_login'))
    
    if request.method == 'POST':
        student_id = request.form['student_id']
        
        head = HeadOfAdmission()
        if head.delete_student(student_id):
            return redirect(url_for('view_admissions'))
        return "Failed to delete student", 400
    
    return render_template('delete_admission.html')

@app.route('/logout', methods=['GET'])
def logout():
    session.clear()
    return redirect(url_for('index'))

@app.route('/view_department_results', methods=['GET'])
def view_department_results():
    if 'faculty_id' not in session:
        return redirect(url_for('faculty_login'))
    
    faculty_id = session.get('faculty_id')
    department = session.get('department')
    
    print(f"Faculty ID: {faculty_id}")
    print(f"Department: {department}")
    
    results_file = f"{department}_results.txt"
    
    department_results = []
    try:
        if os.path.exists(results_file):
            with open(results_file, 'r') as f:
                for line in f:
                    department_results.append(line.strip())
        
        print(f"Number of results found: {len(department_results)}")
    except Exception as e:
        print(f"Error reading results: {e}")
        department_results = []
    
    return render_template(
        'department_results.html', 
        department=department, 
        results=department_results
    )

@app.route('/notify_low_performers')
def notify_low_performers():
    """
    Route to notify parents of low-performing students
    """
    try:
        department = session.get('department', 'CSE').upper()
        faculty = FACULTY(department)
        
        return faculty.notify_parents()
    except Exception as e:
        print(f"Unexpected error in notify_low_performers: {str(e)}")
        import traceback
        traceback.print_exc()
        
        return render_template('low_performers.html', 
                               low_performers=[],
                               notifications_sent=0, 
                               notifications_failed=1,
                               failed_notifications=[{'reason': str(e)}])

@app.route('/view_results_graph', methods=['GET'])
def view_results_graph():
    """Route to view the results graph for the department."""
    if 'hod_id' not in session:
        return redirect(url_for('hod_login'))
    
    department = session.get('department')
    hod = HOD(department)
    graph_file = hod.view_results_graph()
    
    if graph_file:
        return render_template('view_results_graph.html', department=department)
    return "No results found for the department.", 404

@app.route('/filter_students', methods=['GET'])
def filter_students():
    if 'admin' not in session:
        return redirect(url_for('head_of_admission_login'))
    
    department = request.args.get('department')  # Get the selected department from the form
    head = HeadOfAdmission()  # Create an instance of HeadOfAdmission
    filtered_students = head.view_students()  # Get all students first

    # Filter students by department
    if department:
        filtered_students = [student for student in filtered_students if student['Department'] == department]
    
    return render_template('head_of_admission_dashboard.html', students=filtered_students)

if __name__ == '__main__':
    if not os.path.exists('students.xlsx'):
        df = pd.DataFrame({
            "Mail ID": ["admin@example.com"],
            "Name": ["Admin User"],
            "Password": ["admin123"],
            "Department": ["Admin"],
            "Parent Email": ["parent@example.com"],
            "Fees": [0]
        })
        df.to_excel('students.xlsx', index=False)
    
    print("Server is running. Open this link in your web browser:")
    print("http://127.0.0.1:5000")
    
    app.run()
    print("Application started successfully")
