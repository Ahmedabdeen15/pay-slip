import tkinter as tk
from tkinter import filedialog, messagebox
import os
import sys
import pandas as pd
from datetime import datetime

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


class PayslipGeneratorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Payslip Generator")
        self.root.geometry("600x250")
        # self.root.resizable(False, False)
        
        # Variables
        self.file_path = tk.StringVar()
        self.error_message = tk.StringVar()
        self.error_message.set("")
        
        # Configure styles
        self.root.configure(bg='white')
        
        # Create UI
        self.create_widgets()
        
        # Initialize font
        self.setup_fonts()
    
    def resource_path(self, relative_path):
        """Get absolute path to resource, works for dev and for PyInstaller"""
        try:
            # PyInstaller creates a temp folder and stores path in _MEIPASS
            base_path = sys._MEIPASS
        except Exception:
            base_path = os.path.abspath(".")
        
        return os.path.join(base_path, relative_path)
    
    def setup_fonts(self):
        """Setup Arabic fonts"""
        try:
            # Get path to font file (works for both dev and executable)
            font_path = self.resource_path('Amiri-Regular.ttf')
            
            if os.path.exists(font_path):
                pdfmetrics.registerFont(TTFont('Amiri', font_path))
                try:
                    bold_font_path = self.resource_path('Amiri-Bold.ttf')
                    pdfmetrics.registerFont(TTFont('Amiri-Bold', bold_font_path))
                    self.amiri_bold_available = True
                except:
                    self.amiri_bold_available = False
            else:
                raise FileNotFoundError(f"Amiri-Regular.ttf not found at {font_path}")
        except Exception as e:
            self.error_message.set(f"Font error: {e}")
    
    def create_rounded_button(self, parent, text, command, bg_color, hover_color, **kwargs):
        """Create a button with rounded corners effect"""
        # Container frame for rounded effect
        btn_frame = tk.Frame(parent, bg=parent['bg'], highlightthickness=0)
        
        # Button with padding for rounded appearance
        button = tk.Button(
            btn_frame,
            text=text,
            command=command,
            bg=bg_color,
            fg='white',
            relief=tk.FLAT,
            bd=0,
            cursor='hand2',
            activebackground=hover_color,
            activeforeground='white',
            **kwargs
        )
        button.pack(padx=2, pady=2)
        
        # Hover effects
        button.bind('<Enter>', lambda e: button.config(bg=hover_color))
        button.bind('<Leave>', lambda e: button.config(bg=bg_color))
        
        return btn_frame
    
    def create_widgets(self):
        # Main frame with padding
        main_frame = tk.Frame(self.root, bg='white', padx=30, pady=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # File selection frame
        file_frame = tk.Frame(main_frame, bg='white')
        file_frame.pack(fill=tk.X, pady=(0, 10))
        
        # Create rounded entry container
        entry_container = tk.Frame(
            file_frame,
            bg='#d0d0d0',  # Border color
            highlightthickness=0
        )
        entry_container.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        
        # Inner frame for padding (creates rounded effect)
        inner_frame = tk.Frame(entry_container, bg='white', highlightthickness=0)
        inner_frame.pack(fill=tk.BOTH, expand=True, padx=1, pady=1)
        
        # File entry with no border (border comes from container)
        file_entry = tk.Entry(
            inner_frame,
            textvariable=self.file_path,
            font=('Arial', 11),
            relief=tk.FLAT,
            bd=0,
            highlightthickness=0,
            bg='white'
        )
        file_entry.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)
        file_entry.insert(0, "your file url")
        file_entry.config(fg='gray')
        
        # Bind focus events for placeholder
        file_entry.bind('<FocusIn>', self.on_entry_focus_in)
        file_entry.bind('<FocusOut>', self.on_entry_focus_out)
        
        # Browse button with rounded appearance
        browse_btn = tk.Button(
            file_frame,
            text="Browse",
            command=self.browse_file,
            font=('Arial', 10),
            bg='#f0f0f0',
            relief=tk.FLAT,
            bd=0,
            padx=20,
            pady=10,
            cursor='hand2'
        )
        browse_btn.pack(side=tk.LEFT)
        
        # Get template button frame
        template_frame = tk.Frame(main_frame, bg='white')
        template_frame.pack(fill=tk.X, pady=(0, 10))
        
        # Create rounded template button
        template_btn_container = self.create_rounded_button(
            template_frame,
            text="get excel template",
            command=self.get_template,
            bg_color='#467fd0',
            hover_color='#3a6bc0',
            font=('Arial', 10, 'bold'),
            padx=25,
            pady=10
        )
        template_btn_container.pack(side=tk.LEFT)
        
        # Error message label
        error_label = tk.Label(
            main_frame,
            textvariable=self.error_message,
            font=('Arial', 9),
            fg='red',
            bg='white',
            anchor='w'
        )
        error_label.pack(fill=tk.X, pady=(5, 10))
        
        # Generate PDF button
        generate_btn_container = self.create_rounded_button(
            main_frame,
            text="generate pdf",
            command=self.generate_pdf,
            bg_color='#42ba96',
            hover_color='#38a580',
            font=('Arial', 12, 'bold'),
            padx=35,
            pady=12
        )
        generate_btn_container.pack(pady=(10, 0))
    
    def on_entry_focus_in(self, event):
        if event.widget.get() == "your file url":
            event.widget.delete(0, tk.END)
            event.widget.config(fg='black')
    
    def on_entry_focus_out(self, event):
        if event.widget.get() == "":
            event.widget.insert(0, "your file url")
            event.widget.config(fg='gray')
    
    def browse_file(self):
        filename = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.file_path.set(filename)
            self.error_message.set("")
    
    def get_template(self):
        """Create and save an Excel template"""
        try:
            # Create template DataFrame
            template_data = {
                'كود الموظف': ['148', '151'],
                'اسم الموظف': ['ابراهيم سعيد', 'محمد علي'],
                'الوظيفه': ['مشرف', 'سائق'],
                'اساسى المرتب': [13000, 7500],
                'الانتظام': [0, 500],
                'المكافة': [0, 0],
                'قيمة الخصم': [0, 0],
                'سلف': [0, 0],
                'قيمة الإضافي': [0, 169],
                'الراتب المستحق': [12140, 3420]
            }
            
            df_template = pd.DataFrame(template_data)
            
            # Save template
            save_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel files", "*.xlsx")],
                initialfile="template.xlsx"
            )
            
            if save_path:
                df_template.to_excel(save_path, index=False, engine='openpyxl')
                messagebox.showinfo("Success", f"Template saved to:\n{save_path}")
                self.error_message.set("")
        except Exception as e:
            self.error_message.set(f"Error creating template: {str(e)}")
    
    def generate_pdf(self):
        """Generate PDF from Excel file"""
        file_path = self.file_path.get()
        
        # Validate file path
        if not file_path or file_path == "your file url":
            self.error_message.set("Please select an Excel file first")
            return
        
        if not os.path.exists(file_path):
            self.error_message.set("File not found")
            return
        
        if not file_path.lower().endswith(('.xlsx', '.xls')):
            self.error_message.set("Please select a valid Excel file (.xlsx or .xls)")
            return
        
        try:
            # Clear error
            self.error_message.set("Generating PDF...")
            self.root.update()
            
            # Read Excel file
            df = pd.read_excel(file_path)
            
            # Generate PDF
            output_name = os.path.splitext(os.path.basename(file_path))[0]
            output_path = os.path.join(os.path.dirname(file_path), f"pay-slips-{output_name}.pdf")
            
            self.create_pdf(df, output_path)
            
            # Success message
            self.error_message.set("")
            messagebox.showinfo("Success", f"PDF generated successfully!\n\nSaved to:\n{output_path}")
            
        except Exception as e:
            self.error_message.set(f"Error: {str(e)}")
    
    def format_number(self, value):
        """Format numeric values - round to whole numbers"""
        if pd.isna(value) or value == '' or value is None:
            return ''
        
        try:
            num = float(value)
            return str(int(round(num)))
        except (ValueError, TypeError):
            return str(value)
    
    def ar(self, text, bold=False):
        """Arabic text helper"""
        formatted_text = self.format_number(text)
        
        text_str = str(formatted_text) if formatted_text != '' else ""
        text_str = str(text_str).strip()
        
        if text_str == '' or text_str.lower() == 'none':
            styles = getSampleStyleSheet()
            style = ParagraphStyle('ArabicStyle', parent=styles['Normal'], fontName='Amiri', fontSize=8)
            return Paragraph('', style)
        
        text_str = ' '.join(text_str.split())
        
        try:
            reshaped = arabic_reshaper.reshape(text_str)
            bidi_text = get_display(reshaped)
        except:
            bidi_text = text_str
        
        bidi_text = bidi_text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
        
        styles = getSampleStyleSheet()
        if bold and self.amiri_bold_available:
            style = ParagraphStyle('ArabicBoldStyle', parent=styles['Normal'], fontName='Amiri-Bold', fontSize=8)
            return Paragraph(bidi_text, style)
        else:
            style = ParagraphStyle('ArabicStyle', parent=styles['Normal'], fontName='Amiri', fontSize=8)
            return Paragraph(f'<b>{bidi_text}</b>', style)
    
    def create_pdf(self, df, output_path):
        """Create PDF from DataFrame"""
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
        
        doc = SimpleDocTemplate(
            output_path,
            pagesize=landscape(A4),
            rightMargin=36,
            leftMargin=36,
            topMargin=36,
            bottomMargin=36
        )
        
        elements = []
        
        def create_horizontal_payslip(row):
            header_row = [self.ar(label, bold=True) for _, label in reversed(FIELDS)]
            data_row = []
            for csv_col, _ in reversed(FIELDS):
                value = row.get(csv_col, "")
                data_row.append(self.ar(value, bold=True))
            
            table_data = [header_row, data_row]
            num_cols = len(FIELDS)
            col_width = 75
            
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
        
        employees_per_page = 9
        rows_list = list(df.iterrows())
        for i, (_, row) in enumerate(rows_list):
            table = create_horizontal_payslip(row)
            elements.append(table)
            elements.append(Spacer(1, 8))
            
            if (i + 1) % employees_per_page == 0 and (i + 1) < len(rows_list):
                elements.append(PageBreak())
        
        doc.build(elements)


def main():
    root = tk.Tk()
    app = PayslipGeneratorApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()

