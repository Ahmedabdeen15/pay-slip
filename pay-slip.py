try:
    import pandas as pd
except ImportError:
    print("Error: pandas is not installed. Install it with: pip install pandas")
    exit(1)

try:
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Spacer, Paragraph, PageBreak
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
except ImportError:
    print("Error: reportlab is not installed. Install it with: pip install reportlab")
    exit(1)

try:
    import arabic_reshaper
    from bidi.algorithm import get_display
except ImportError:
    print("Error: arabic_reshaper or python-bidi is not installed. Install with: pip install arabic-reshaper python-bidi")
    exit(1)

try:
    import openpyxl
except ImportError:
    print("Error: openpyxl is not installed. Install it with: pip install openpyxl")
    exit(1)

# ---------- Configure Arabic Reshaper ----------
# Configure to minimize spacing issues
try:
    arabic_reshaper.config_for_arabic_reshaper.create_configuration(
        delete_harakat=False,
        delete_tatweel=False,
        support_ligatures=True,
        RTL=True,
    )
except:
    pass  # Use default configuration if this fails

# ---------- Register Arabic Font ----------
try:
    pdfmetrics.registerFont(TTFont('Amiri', 'Amiri-Regular.ttf'))
    # Try to register bold version if available
    try:
        pdfmetrics.registerFont(TTFont('Amiri-Bold', 'Amiri-Bold.ttf'))
        amiri_bold_available = True
    except:
        amiri_bold_available = False
        print("Note: Amiri-Bold.ttf not found, using regular font with bold styling")
except FileNotFoundError:
    print("Error: Amiri-Regular.ttf not found. Please ensure the font file is in the same directory.")
    print("You can download Amiri font from: https://fonts.google.com/specimen/Amiri")
    exit(1)
except Exception as e:
    print(f"Error registering Amiri font: {e}")
    exit(1)

# ---------- Create Arabic Paragraph Styles ----------
styles = getSampleStyleSheet()

# Regular Arabic style
arabic_style = ParagraphStyle(
    'ArabicStyle',
    parent=styles['Normal'],
    fontName='Amiri',
    fontSize=11,
    textColor=colors.black,
    alignment=1,  # Center alignment
    leading=14,
    spaceAfter=0,
    spaceBefore=0,
)

# Bold Arabic style
if amiri_bold_available:
    arabic_bold_style = ParagraphStyle(
        'ArabicBoldStyle',
        parent=arabic_style,
        fontName='Amiri-Bold',
        fontSize=11,
        leading=14,
    )
else:
    # Fallback: use regular font with larger size for bold effect
    arabic_bold_style = ParagraphStyle(
        'ArabicBoldStyle',
        parent=arabic_style,
        fontSize=12,  # Slightly larger for bold effect
        leading=15,
    )

# ---------- Format Numeric Values ----------
def format_number(value):
    """Format numeric values - round to whole numbers"""
    if pd.isna(value) or value == '' or value is None:
        return ''
    
    # Try to convert to float and round
    try:
        num = float(value)
        # Round to nearest integer
        return str(int(round(num)))
    except (ValueError, TypeError):
        # Not a number, return as is
        return str(value)

# ---------- Arabic Text Helper ----------
def ar(text, bold=False):
    # Format numeric values first
    formatted_text = format_number(text)
    
    text_str = str(formatted_text) if formatted_text != '' else ""
    # Remove any extra spaces and reshape Arabic text
    text_str = str(text_str).strip()
    # Handle empty strings
    if text_str == '' or text_str.lower() == 'none':
        return Paragraph('', arabic_style)
    
    # Clean up the text - remove extra spaces between characters
    text_str = ' '.join(text_str.split())  # Normalize whitespace
    
    # Reshape Arabic text properly (only if contains Arabic characters)
    try:
        reshaped = arabic_reshaper.reshape(text_str)
        bidi_text = get_display(reshaped)
    except:
        # Fallback if reshaping fails
        bidi_text = text_str
    
    # Escape HTML special characters
    bidi_text = bidi_text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
    
    # Create Paragraph with appropriate style
    style = arabic_bold_style if bold else arabic_style
    # Use bold tag if bold font is available, otherwise rely on font weight
    if bold and amiri_bold_available:
        return Paragraph(bidi_text, style)  # Font itself is bold, no need for <b> tag
    elif bold:
        return Paragraph(f'<b>{bidi_text}</b>', style)  # Use HTML bold tag as fallback
    else:
        return Paragraph(bidi_text, style)

# ---------- Load Excel ----------
excel_file = "12-2025.xlsx"   # your Excel file
df = pd.read_excel(excel_file)

FIELDS = [
    ("كود الموظف", "كود الموظف"),
    ("اسم الموظف", "اسم الموظف"),
    ("الوظيفه", "الوظيفة"),
    ("اساسى المرتب", "أساسي المرتب"),
    ("الانتظام", "الانتظام"),
    ("المكافة", "المكافأة"),
    ("قيمة الخصم", "قيمة الخصم"),
    ("سلف", "سلف"),
    ("قيمة الإضافي", "قيمة الإضافي"),
    ("الراتب المستحق", "الراتب المستحق"),
]
# ---------- Prepare Table Data ----------
# Use actual column names from CSV
doc = SimpleDocTemplate(
    "pay-slips.pdf",
    pagesize=landscape(A4),
    rightMargin=36,
    leftMargin=36,
    topMargin=36,
    bottomMargin=36
)

elements = []

# Function to create a horizontal pay slip table for one employee
def create_horizontal_payslip(row):
    # Create header row with field labels (reversed for RTL)
    header_row = [ar(label, bold=True) for _, label in reversed(FIELDS)]
    
    # Create data row with employee values (reversed for RTL)
    data_row = []
    for csv_col, _ in reversed(FIELDS):
        value = row.get(csv_col, "")
        data_row.append(ar(value, bold=True))
    
    # Create table with 2 rows: header and data
    table_data = [header_row, data_row]
    
    # Calculate column widths - A4 landscape is about 770 points usable width
    num_cols = len(FIELDS)
    col_width = 75  # 75 * 10 columns = 750 points
    
    table = Table(table_data, colWidths=[col_width] * num_cols)
    table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.lightblue),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('LEFTPADDING', (0, 0), (-1, -1), 2),
        ('RIGHTPADDING', (0, 0), (-1, -1), 2),
        ('FONTSIZE', (0, 0), (-1, -1), 8),
    ]))
    
    return table

# Process employees - fit 8 per page to save paper
employees_per_page = 9
rows_list = list(df.iterrows())
for i, (_, row) in enumerate(rows_list):
    # Create horizontal table for this employee
    table = create_horizontal_payslip(row)
    elements.append(table)
    
    # Add minimal spacing between tables
    elements.append(Spacer(1, 8))
    
    # Add page break after every N employees (or at the end)
    if (i + 1) % employees_per_page == 0 and (i + 1) < len(rows_list):
        elements.append(PageBreak())

doc.build(elements)

print("PDF created: pay-slips.pdf")

