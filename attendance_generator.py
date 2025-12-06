import pandas as pd
import os
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image, PageBreak
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import inch

class AttendanceSheetGenerator:
    def __init__(self, seating_file, names_file, photos_dir):
        self.seating_file = seating_file
        self.names_file = names_file
        self.photos_dir = photos_dir
        self.output_dir = "Attendance_Sheets"
        self.student_map = {}
        
        if not os.path.exists(self.output_dir):
            os.makedirs(self.output_dir)

    def load_data(self):
        print("Loading data for PDF generation...")
        try:
            # Load Seating Plan (Output from Phase 1)
            self.df_seating = pd.read_excel(self.seating_file)
            
            # Load Names Mapping (Input file) - Explicitly using your sheet name
            df_names = pd.read_excel(self.names_file, sheet_name='in_roll_name_mapping')
            
            # Clean headers to ensure we find 'Roll' and 'Name'
            df_names.columns = df_names.columns.str.strip()
            
            # Identify columns based on your file (Roll, Name)
            # We look for columns containing 'Roll' and 'Name' (case insensitive)
            roll_col = next((c for c in df_names.columns if 'roll' in c.lower()), df_names.columns[0])
            name_col = next((c for c in df_names.columns if 'name' in c.lower()), df_names.columns[1])
            
            print(f"Using columns: '{roll_col}' for Roll and '{name_col}' for Name")

            # Create dictionary for lookup
            self.student_map = dict(zip(
                df_names[roll_col].astype(str).str.strip(), 
                df_names[name_col].astype(str).str.strip()
            ))
            print("Data loaded.")
            return True
        except Exception as e:
            print(f"Error loading files: {e}")
            return False

    def get_photo_path(self, roll_no):
        """Returns path to student photo or nopic.jpg."""
        # Check specific extensions
        for ext in ['.jpg', '.jpeg', '.png', '.JPG']:
            path = os.path.join(self.photos_dir, f"{roll_no}{ext}")
            if os.path.exists(path): return path
            # Check lowercase roll
            path = os.path.join(self.photos_dir, f"{roll_no.lower()}{ext}")
            if os.path.exists(path): return path
            
        return os.path.join(self.photos_dir, "nopic.jpg")

    def generate_pdfs(self):
        print("Starting PDF Generation...")
        
        # Group data by Exam Session 
        groups = self.df_seating.groupby(['Date', 'Session', 'Room_No', 'Course_Code'])
        total_files = 0
        
        for (date, session, room, course), group_data in groups:
            # Format filename safely
            safe_date = str(date).split(' ')[0].replace('-', '_')
            filename = f"{safe_date}_{session}_{room}_{course}.pdf".replace('/', '_')
            filepath = os.path.join(self.output_dir, filename)
            
            # Get list of rolls
            raw_rolls = group_data.iloc[0]['Roll_List']
            roll_list = [r.strip() for r in str(raw_rolls).split(';') if r.strip()]
            
            self.create_pdf(filepath, date, session, room, course, roll_list)
            total_files += 1
            if total_files % 10 == 0: print(f"Generated {total_files} files...")
            
        print(f"\nSuccess! {total_files} PDF files created in '{self.output_dir}'.")

    def create_pdf(self, filepath, date, session, room, course, roll_list):
        doc = SimpleDocTemplate(filepath, pagesize=A4, 
                                rightMargin=30, leftMargin=30, 
                                topMargin=30, bottomMargin=30)
        elements = []
        styles = getSampleStyleSheet()
        
        # 1. Header
        header_text = f"""
        <font size=14><b>IIT PATNA ATTENDANCE SHEET</b></font><br/><br/>
        <b>Date:</b> {str(date).split(' ')[0]} | <b>Session:</b> {session}<br/>
        <b>Room:</b> {room} | <b>Course:</b> {course} | <b>Count:</b> {len(roll_list)}
        """
        elements.append(Paragraph(header_text, styles['Normal']))
        elements.append(Spacer(1, 20))
        
        # 2. Student Grid (3 columns)
        student_rows = []
        current_row = []
        
        for roll in roll_list:
            name = self.student_map.get(roll, "Unknown Name")
            photo_path = self.get_photo_path(roll)
            
            # Photo
            try:
                img = Image(photo_path, width=0.8*inch, height=0.8*inch)
            except:
                img = Paragraph("NO IMG", styles['Normal'])

            # Info Text
            info_text = f"<b>{name}</b><br/>{roll}"
            info = Paragraph(info_text, styles['Normal'])
            
            # Cell content: [Image] [Info] [Sign line]
            # using a mini table for alignment inside the cell
            cell_data = [[img], [info], ["__________________\n(Sign)"]]
            cell_table = Table(cell_data, colWidths=[1.8*inch])
            cell_table.setStyle(TableStyle([
                ('ALIGN', (0,0), (-1,-1), 'CENTER'),
                ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
                ('BOX', (0,0), (-1,-1), 0.5, colors.black),
                ('BOTTOMPADDING', (0,0), (-1,-1), 5),
            ]))
            
            current_row.append(cell_table)
            
            if len(current_row) == 3:
                student_rows.append(current_row)
                current_row = []
        
        # Fill remaining cells
        if current_row:
            while len(current_row) < 3:
                current_row.append('')
            student_rows.append(current_row)

        # Main Table
        t = Table(student_rows, colWidths=[2.3*inch, 2.3*inch, 2.3*inch])
        t.setStyle(TableStyle([
            ('VALIGN', (0,0), (-1,-1), 'TOP'),
            ('LEFTPADDING', (0,0), (-1,-1), 2),
            ('RIGHTPADDING', (0,0), (-1,-1), 2),
            ('BOTTOMPADDING', (0,0), (-1,-1), 10),
        ]))
        elements.append(t)
        elements.append(Spacer(1, 30))
        
        # 3. Footer (Invigilator)
        footer_data = [["Invigilator Name:", "_______________________"],
                       ["Signature:", "_______________________"]]
        footer = Table(footer_data, colWidths=[1.5*inch, 3*inch])
        footer.setStyle(TableStyle([
            ('ALIGN', (0,0), (-1,-1), 'LEFT'),
            ('FONTNAME', (0,0), (-1,-1), 'Helvetica-Bold'),
            ('TOPPADDING', (0,0), (-1,-1), 15),
        ]))
        elements.append(footer)
        
        try:
            doc.build(elements)
        except Exception as e:
            pass # Skip file errors to continue processing

if __name__ == "__main__":
    generator = AttendanceSheetGenerator(
        seating_file="op_overall_seating_arrangement.xlsx", 
        names_file="input_data_tt.xlsx", 
        photos_dir="photos"
    )
    if generator.load_data():
        generator.generate_pdfs()