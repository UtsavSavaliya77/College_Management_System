# College Management System

A comprehensive web-based college management system built with Flask that provides role-based access for students, faculty, HODs, and admission staff.

## 🎯 Features

### Student Portal
- **Student Login & Dashboard**: Secure authentication with department-specific access
- **Attendance Management**: View attendance records with timestamps
- **Online Examination**: Take exams with multiple-choice questions
- **Results Viewing**: Check exam scores and performance

### Faculty Portal
- **Faculty Dashboard**: Department-specific faculty interface
- **Student Results Management**: View and analyze student performance
- **Parent Notifications**: Automated email alerts for low-performing students
- **Department Analytics**: Generate performance reports and graphs

### HOD (Head of Department) Portal
- **Faculty Management**: Add, update, and remove faculty members
- **Department Overview**: View all faculty in the department
- **Performance Analytics**: Generate visual graphs of student results
- **Student Filtering**: Filter students by department

### Admission Portal
- **Student Registration**: Add new students with automatic email notifications
- **Student Management**: Update and delete student records
- **Department-wise Organization**: Manage students across different departments
- **Fee Management**: Automatic fee calculation based on department

## 🛠️ Technology Stack

- **Backend**: Python Flask
- **Frontend**: HTML, CSS, JavaScript
- **Data Storage**: Excel files (XLSX format)
- **Email Service**: Brevo SMTP integration
- **Data Visualization**: Matplotlib for graphs
- **Data Processing**: Pandas for Excel operations

## 📋 Prerequisites

- Python 3.7+
- pip (Python package installer)

## 🚀 Installation & Setup

1. **Clone the repository**
   ```bash
   git clone <repository-url>
   cd D2_5
   ```

2. **Install dependencies**
   ```bash
   pip install -r requirements.txt
   ```

3. **Configure Email Settings** (Optional)
   - Update email credentials in `app.py` (lines 58-60)
   - Configure Brevo SMTP settings for email notifications

4. **Run the application**
   ```bash
   python app.py
   ```

5. **Access the application**
   - Open your browser and navigate to `http://127.0.0.1:5000`

## 📁 Project Structure

```
D2_5/
├── app.py                          # Main Flask application
├── requirements.txt                # Python dependencies
├── students.xlsx                   # Student database
├── cse_faculty.xlsx               # CSE faculty database
├── ece_faculty.xlsx               # ECE faculty database
├── hods.xlsx                      # HOD database
├── attendance_records.txt         # Attendance logs
├── CSE_results.txt               # CSE exam results
├── ECE_results.txt               # ECE exam results
├── static/                        # Static files
│   └── CSE_results_graph.png      # Generated graphs
├── templates/                      # HTML templates
│   ├── index.html                 # Main login page
│   ├── student_*.html             # Student portal templates
│   ├── faculty_*.html             # Faculty portal templates
│   ├── hod_*.html                 # HOD portal templates
│   └── head_of_admission_*.html   # Admission portal templates
└── README.md                      # This file
```

## 👥 User Roles & Access

### 1. Students
- **Login**: Use email ID and password
- **Features**: View attendance, take exams, check results
- **Departments**: CSE, ECE, Mechanical, Civil

### 2. Faculty
- **Login**: Department-specific email and password
- **Features**: View student results, send parent notifications
- **Access**: Department-specific data only

### 3. HOD (Head of Department)
- **Login**: Email format: `{department}_hod@university.com`
- **Password**: `hod_{department}_123`
- **Features**: Manage faculty, view analytics, generate reports

### 4. Head of Admission
- **Login**: Username: `admin`, Password: `nks@071205`
- **Features**: Manage all students, admissions, department filtering

## 🔧 Configuration

### Department Fees
```python
DEPARTMENT_FEES = {
    'Computer Engineering': 100000,
    'Mechanical Engineering': 75000,
    'Electronics Engineering': 80000,
    'Civil Engineering': 85000
}
```

### Email Configuration
The system uses Brevo SMTP for email notifications:
- Welcome emails for new students
- Parent notifications for low performance
- System alerts and confirmations

## 📊 Key Features

### Automated Email Notifications
- **Student Registration**: Welcome emails with login credentials
- **Parent Alerts**: Notifications for students scoring below 35%
- **SMTP Integration**: Robust email delivery with error handling

### Data Management
- **Excel Integration**: All data stored in XLSX format
- **Department Separation**: Isolated data for each department
- **Backup & Recovery**: Simple file-based data storage

### Analytics & Reporting
- **Performance Graphs**: Visual representation of student results
- **Department-wise Analysis**: Separate analytics for each department
- **Low Performer Identification**: Automated detection of struggling students

## 🔒 Security Features

- **Session Management**: Secure user sessions
- **Role-based Access**: Different permissions for different user types
- **Input Validation**: Form data validation and sanitization
- **Error Handling**: Comprehensive error logging and user feedback

## 🐛 Troubleshooting

### Common Issues

1. **Email Not Sending**
   - Check SMTP credentials in `app.py`
   - Verify Brevo account settings
   - Check internet connection

2. **Excel File Errors**
   - Ensure all required Excel files exist
   - Check file permissions
   - Verify pandas and openpyxl installation

3. **Session Issues**
   - Clear browser cache and cookies
   - Restart the Flask application
   - Check secret key configuration

## 📝 Logging

The application includes comprehensive logging:
- **Error Logs**: `flask_app_errors.log`
- **Application Logs**: `flask_app.log`
- **Console Output**: Real-time debugging information

## 🤝 Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Test thoroughly
5. Submit a pull request

## 📄 License

This project is developed for educational purposes. Please ensure proper licensing for production use.

## 📞 Support

For technical support or questions:
- Check the troubleshooting section
- Review the error logs
- Ensure all dependencies are properly installed

## 🔄 Future Enhancements

- Database integration (PostgreSQL/MySQL)
- Advanced analytics dashboard
- Mobile-responsive design
- API development
- Real-time notifications
- Advanced security features

---

**Note**: This is a comprehensive college management system designed for educational institutions. Ensure proper security measures and data backup before deploying in a production environment.
