═══════════════════════════════════════════════════════════════════════
           JNV REPORT CARD GENERATOR v1.5
           CBSE Report Card Automation System
           For JNV Schools & Educational Institutions
═══════════════════════════════════════════════════════════════════════

📋 TABLE OF CONTENTS
═══════════════════
1. System Requirements
2. Installation Guide
3. Quick Start Tutorial
4. Detailed Usage Instructions
5. Excel Template Guide
6. Photo Requirements
7. Troubleshooting
8. Support & Contact

═══════════════════════════════════════════════════════════════════════
1. SYSTEM REQUIREMENTS
═══════════════════════════════════════════════════════════════════════

✅ SUPPORTED OPERATING SYSTEMS:
   • Windows 10 (64-bit)
   • Windows 11 (64-bit)
   • Windows 7 SP1 (with limitations)

✅ MINIMUM REQUIREMENTS:
   • 2 GB RAM
   • 200 MB free disk space
   • 1366×768 screen resolution
   • No internet connection required
   • No Python installation required
   • No Microsoft Excel required (but recommended for viewing data)

⚠️ NOTE: This software is designed for Windows PCs only.
   Mac/Linux users need to use Windows Emulator or Virtual Machine.

═══════════════════════════════════════════════════════════════════════
2. INSTALLATION GUIDE
═══════════════════════════════════════════════════════════════════════

📦 METHOD A: Using Installer (Recommended)
───────────────────────────────────────────
1. Double-click "JNV_Report_Card_Generator_Setup_v1.5.exe"
2. Click "Yes" if Windows asks for permission (User Account Control)
3. Click "Next" on Welcome Screen
4. Choose installation folder (default: Documents\JNV Report Card Generator)
5. Check "Create Desktop Shortcut" (optional but recommended)
6. Click "Install"
7. Click "Finish" (check "Launch application" to start immediately)

📁 METHOD B: Using ZIP File (Portable)
───────────────────────────────────────────
1. Right-click "JNV_Report_Card_Generator_v1.5.zip"
2. Select "Extract All..." or use WinRAR/7-Zip
3. Choose destination (Desktop or Documents recommended)
4. Open extracted folder
5. Double-click "JNV_Report_Card_Generator.exe" to run

═══════════════════════════════════════════════════════════════════════
3. QUICK START TUTORIAL (5 Minutes)
═══════════════════════════════════════════════════════════════════════

STEP 1: CREATE TEMPLATE
   • Open software
   • Click "⬇️ Download Template" button
   • Wait for "Template created successfully!" message
   • Click "📄 Open Template" to open Excel file

STEP 2: FILL STUDENT DATA
   • In Excel, go to "STUDENT INFO" sheet
   • Enter Roll No, Name, Father Name, Mother Name, DOB, Apar ID
   • Go to "SCHOOL INFO" sheet - update school name, address, session
   
STEP 3: ENTER MARKS
   • Fill marks in respective sheets:
     - PWT-1, PWT-2 (Periodic Test)
     - T1 Multiple Assessment, Portfolio, Sub Enrichment
     - Half Yearly Exam
     - PWT-3, PWT-4
     - T2 Multiple Assessment, Portfolio, Sub Enrichment  
     - Annual Exam
   • Fill Co-Scholastic grades (A, B, C)
   • Fill Attendance data

STEP 4: ADD PHOTOS (Optional)
   • Copy student photos to "photos" folder
   • Rename as: 1.jpg, 2.jpg, 3.jpg (matching Roll Numbers)
   • Supported formats: JPG, JPEG, PNG

STEP 5: GENERATE REPORTS
   • Return to software
   • Verify Excel file path is correct
   • Verify Photos folder path is correct
   • Click "🚀 GENERATE REPORT CARDS"
   • Wait for "Generation Complete" message

STEP 6: VIEW REPORTS
   • Click "📂 Open Output Folder"
   • Open "index.html" to see dashboard
   • Open individual HTML files to see specific student cards
   • Print using Browser (Ctrl+P) → Save as PDF

═══════════════════════════════════════════════════════════════════════
4. DETAILED USAGE INSTRUCTIONS
═══════════════════════════════════════════════════════════════════════

🎓 MAIN INTERFACE COMPONENTS:
─────────────────────────────────
• Download Template: Creates blank Excel file for data entry
• Open Template: Opens Excel file for editing
• Browse (Excel): Select your data file if not using default
• Browse (Photos): Select photos folder if not using default
• Generate Report Cards: Starts the generation process
• Open Output Folder: Opens folder containing generated reports

📊 EXCEL FILE STRUCTURE:
─────────────────────────────────
The template contains multiple sheets:

1. SCHOOL INFO
   • School Name, Address, Affiliation
   • Contact, Session (e.g., 2025-26)
   • Class, Section, Report Date
   • Edit this first before entering student data!

2. STUDENT INFO
   • Roll: Unique roll number (1, 2, 3...)
   • Name: Student full name
   • FatherName: Father's name
   • MotherName: Mother's name  
   • DOB: Date of Birth (format: DD.MM.YYYY)
   • AparId: Academic Performance ID

3. MARKS SHEETS (Term 1)
   • Marks in PWT-1: Max 40 marks per subject
   • Marks in PWT-2: Max 40 marks per subject
   • T1 Multiple Assessment: Max 10 marks
   • T1 Portfolio Weightage: Max 10 marks
   • T1 Sub Enrichment: Max 10 marks
   • Half Yearly Exam: Max 80 marks

4. MARKS SHEETS (Term 2)
   • Similar structure as Term 1
   • PWT-3, PWT-4
   • T2 Multiple Assessment, Portfolio, Sub Enrichment
   • Annual Exam: Max 80 marks

5. CO-SCHOLASTIC
   • SEWA T1, SEWA T2
   • Phy Ed T1, Phy Ed T2 (Physical Education)
   • Art Ed T1, Art Ed T2 (Art Education)
   • Music T1, Music T2
   • Comp T1, Comp T2 (Computer)
   • Valid entries: A, B, C only

6. DISCIPLINE
   • Discipline T1, Discipline T2
   • Valid entries: A, B, C only

7. SKILL SUBJECT
   • Skill Subject Name: e.g., IT, AI, Data Science
   • Status: Qualified / Not Qualified

8. BAGLESS DAYS
   • During Vacation: YES / NO
   • During School: YES / NO

9. ATTENDANCE
   • Term 1 Present: Days attended
   • Term 1 Total: Total working days
   • Term 2 Present: Days attended
   • Term 2 Total: Total working days

10. ACHIEVEMENTS
    • Achievement: Text description (max 100 characters)

⚠️ IMPORTANT NOTES:
─────────────────────────────────
• DO NOT modify Roll and Name columns in marks sheets
• These are linked to STUDENT INFO sheet automatically
• Use TAB key to move between cells
• Press Enter to confirm entry
• Excel file is password protected (Password: 1234) to prevent 
  accidental changes to formulas

═══════════════════════════════════════════════════════════════════════
5. EXCEL TEMPLATE GUIDE
═══════════════════════════════════════════════════════════════════════

📝 DATA ENTRY RULES:
─────────────────────────────────
• Roll Numbers: Must be unique, sequential (1, 2, 3...)
• Names: Will be automatically converted to Proper Case
• Marks: Enter numbers only (0-40, 0-80 as per sheet)
• Grades: Select from dropdown (A, B, C)
• Dates: Use format DD.MM.YYYY (e.g., 15.03.2013)
• Empty Rows: Leave empty rows blank after your last student

🔒 PROTECTION FEATURES:
─────────────────────────────────
• Roll and Name columns are locked (auto-filled from STUDENT INFO)
• Sheet structure is protected to prevent accidental deletion
• Password: 1234 (if you need to unprotect for advanced editing)

✅ VALIDATION:
─────────────────────────────────
• Software validates marks range (e.g., 0-40 for PWT)
• Shows error if invalid data entered
• Highlights missing mandatory fields

═══════════════════════════════════════════════════════════════════════
6. PHOTO REQUIREMENTS
═══════════════════════════════════════════════════════════════════════

📷 SPECIFICATIONS:
─────────────────────────────────
• Format: JPG, JPEG, or PNG
• Resolution: 150×200 pixels (recommended)
• Aspect Ratio: Passport size (3:4)
• File Size: Under 500 KB per photo
• Background: White or light color preferred

📝 NAMING CONVENTION (CRITICAL):
─────────────────────────────────
Photos must be named exactly matching the Roll Number:

   Roll 1  →  1.jpg  or  1.png
   Roll 2  →  2.jpg  or  2.png
   Roll 15 →  15.jpg or  15.png

⚠️ CASE SENSITIVE: Use numbers only, no letters
✅ CORRECT: 1.jpg, 25.png
❌ WRONG: roll1.jpg, photo_1.png, 001.jpg

📁 LOCATION:
─────────────────────────────────
Place all photos in the "photos" folder inside your installation 
directory. The software automatically picks them up during generation.

═══════════════════════════════════════════════════════════════════════
7. TROUBLESHOOTING
═══════════════════════════════════════════════════════════════════════

❌ ERROR: "Permission Denied" or "Access Denied"
✅ SOLUTION:
   • Run software as Administrator (Right-click → Run as Administrator)
   • OR install in Documents folder instead of Program Files
   • Ensure you have write permissions to the installation folder

❌ ERROR: "Template not found" 
✅ SOLUTION:
   • Click "Download Template" button first
   • Check if antivirus deleted the file (add to exclusions)
   • Ensure you have write permission in the folder

❌ ERROR: "Could not find file photos\"
✅ SOLUTION:
   • Create a folder named "photos" in the same directory as the .exe
   • Or click "Browse..." and select your photos folder location

❌ ERROR: "Module not found" or "Import Error"
✅ SOLUTION:
   • Your antivirus may have deleted Python files
   • Add "_internal" folder to antivirus exclusions
   • Reinstall the software

❌ ERROR: "Excel file is locked"
✅ SOLUTION:
   • Close Microsoft Excel completely
   • Check Task Manager (Ctrl+Shift+Esc) for EXCEL.EXE processes
   • End all Excel processes and try again

❌ ISSUE: Photos not showing in report cards
✅ SOLUTION:
   • Check photo filename matches Roll Number exactly (1.jpg, not 01.jpg)
   • Ensure photos are in JPG or PNG format
   • Check photos are in the correct "photos" folder
   • Verify photo file is not corrupted

❌ ISSUE: Marks not calculating correctly
✅ SOLUTION:
   • Don't modify formula cells (marked with color)
   • Ensure you're entering numbers, not text
   • Check if Excel is showing the cell value, not the formula

❌ ISSUE: "Windows protected your PC" (SmartScreen)
✅ SOLUTION:
   • Click "More info" 
   • Click "Run anyway"
   • This is normal for new software (not digitally signed)

❌ ISSUE: Reports generated but CSS/formatting missing
✅ SOLUTION:
   • Open HTML files in Chrome/Edge/Firefox (not Internet Explorer)
   • Don't move HTML files outside the output_reports folder
   • Keep all files together for proper styling

❌ ISSUE: Antivirus deleting the software
✅ SOLUTION:
   • Add the installation folder to antivirus exclusions
   • False positive is common for Python-compiled executables
   • Contact your IT admin to whitelist the software

═══════════════════════════════════════════════════════════════════════
8. FILE LOCATIONS REFERENCE
═══════════════════════════════════════════════════════════════════════

After installation, your folder structure will be:

📁 JNV Report Card Generator\
├── 🚀 JNV_Report_Card_Generator.exe    (Main Application)
├── 📘 README.txt                       (This file)
├── 📁 _internal\                       (System files - DO NOT DELETE)
├── 📁 templates\                       (HTML Templates - DO NOT MODIFY)
├── 📁 photos\                          (Put student photos here)
├── 📄 primary_data_input.xlsx          (Your data entry file - AUTO CREATED)
└── 📁 output_reports\                  (Generated reports - AUTO CREATED)
    ├── 📄 index.html                   (Dashboard/Overview)
    ├── 📄 all_students_report.html     (Combined report)
    └── 📄 Report_1_StudentName.html    (Individual reports)

═══════════════════════════════════════════════════════════════════════
9. SUPPORT & CONTACT
═══════════════════════════════════════════════════════════════════════

For technical support, feature requests, or bug reports:

📧 Email: [your-email@school.edu]
📱 Phone: [Your Contact Number]
🏫 Institution: PM Shri Jawahar Navodaya Vidyalaya

🌐 Online Resources:
   • User Manual: [Link to detailed PDF if available]
   • Video Tutorial: [YouTube link if available]
   • FAQ: [School website link]

═══════════════════════════════════════════════════════════════════════
10. VERSION HISTORY
═══════════════════════════════════════════════════════════════════════

v1.5 (Current)
   • Added auto-copy feature for external files
   • Fixed permission issues for non-admin users
   • Improved error handling and logging
   • Added Proper Case conversion for names
   • Enhanced GUI with progress indicators

v1.0
   • Initial release
   • Basic report generation functionality

═══════════════════════════════════════════════════════════════════════
💡 PRO TIPS
═══════════════════════════════════════════════════════════════════════

1. BACKUP: Always keep backup of your primary_data_input.xlsx file
   before major changes!

2. BATCH PROCESSING: You can process multiple classes by creating 
   separate folders for each class (Class-6A, Class-6B, etc.)

3. PRINTING: For best results:
   • Open HTML in Chrome browser
   • Press Ctrl+P (Print)
   • Select "Save as PDF" 
   • Choose A4 Landscape
   • Enable "Background graphics" in print settings

4. DATA VALIDATION: The Excel template has built-in validation.
   If you see a dropdown arrow, use it! Don't type manually.

5. PHOTOS QUALITY: Use consistent lighting and background for all 
   student photos for professional-looking report cards.

═══════════════════════════════════════════════════════════════════════

Thank you for using JNV Report Card Generator!
Designed for teachers, by teachers. 🎓

═══════════════════════════════════════════════════════════════════════