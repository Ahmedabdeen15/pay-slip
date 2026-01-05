# Payslip Generator

A desktop application to generate PDF payslips from Excel files with Arabic text support.

## Features

- Simple graphical user interface
- Excel file input support
- Generate Excel template
- Create professional PDF payslips
- Arabic text rendering with Amiri font
- Horizontal layout to save paper (9 employees per page)

## Requirements

All required packages are listed in `requirements.txt`:
- pandas
- reportlab
- arabic-reshaper
- python-bidi
- openpyxl

## Installation

1. Install required packages:
```bash
pip install -r requirements.txt
```

2. Ensure `Amiri-Regular.ttf` font file is in the same directory

## Usage

### Running the GUI Application

```bash
python payslip_app.py
```

This will open a window where you can:
1. Browse and select your Excel file
2. Generate an Excel template if needed
3. Click "generate pdf" to create the payslip PDF

### Running the Command Line Version

```bash
python pay-slip.py
```

This will generate a PDF from the `12-2025.xlsx` file in the same directory.

## Excel File Format

Your Excel file should have these columns:
- كود الموظف (Employee Code)
- اسم الموظف (Employee Name)
- الوظيفه (Job Title)
- اساسى المرتب (Base Salary)
- الانتظام (Attendance)
- المكافة (Bonus)
- قيمة الخصم (Deduction)
- سلف (Advance)
- قيمة الإضافي (Overtime)
- الراتب المستحق (Total Salary)

Use the "get excel template" button in the app to download a sample template.

## Output

The PDF will be saved in the same directory as your input Excel file with the name:
`pay-slips-{filename}.pdf`

The PDF features:
- Landscape orientation
- 9 employees per page
- Horizontal layout with all fields as columns
- Bold Arabic text with Amiri font
- Reversed column order (RTL - Right to Left)
- Rounded numeric values

## Font

The application uses the Amiri font for Arabic text. Make sure `Amiri-Regular.ttf` is in the same directory as the script.

Download Amiri font from: https://fonts.google.com/specimen/Amiri

