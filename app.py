from flask import Flask, request, render_template, send_file, redirect, url_for, flash
import pandas as pd
import re
import os
import time
from werkzeug.utils import secure_filename
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
import io

app = Flask(__name__)
app.secret_key = 'your-secret-key-here'

# Configuration
UPLOAD_FOLDER = 'data/uploads'
OUTPUT_FOLDER = 'data/outputs'
ALLOWED_EXTENSIONS = {'csv', 'xlsx', 'xls'}

# Create folders
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['OUTPUT_FOLDER'] = OUTPUT_FOLDER

# Complete Program mapping based on ID prefix
PROGRAM_MAPPING = {
    'CCM': {
        'program': 'Certificate in Clinical Medicine',
        'faculty': 'Malamulo College of Health Sciences',
        'department': 'Clinical Medicine',
        'abbreviation': 'CCM'
    },
    'BMS': {
        'program': 'Diploma in Biomedical Science',
        'faculty': 'Malamulo College of Health Sciences',
        'department': 'Biomedical Science',
        'abbreviation': 'BMS'
    },
    'DCM': {
        'program': 'Diploma in Clinical Medicine',
        'faculty': 'Malamulo College of Health Sciences',
        'department': 'Clinical Medicine',
        'abbreviation': 'DCM'
    },
    'NMT': {
        'program': 'Diploma in Nursing and Midwifery Technician',
        'faculty': 'Malamulo College of Health Sciences',
        'department': 'Nursing',
        'abbreviation': 'NMT'
    },
    'BPH': {
        'program': 'Bachelor of Science in Public Health',
        'faculty': 'Malamulo College of Health Sciences',
        'department': 'Public Health',
        'abbreviation': 'BPH'
    },
    'BMLS': {
        'program': 'Bachelor of Science in Medical Laboratory Sciences',
        'faculty': 'Malamulo College of Health Sciences',
        'department': 'Biomedical Science',
        'abbreviation': 'BMLS'
    },
    'CCH': {
        'program': 'Certificate in Health Surveillance',
        'faculty': 'Malamulo College of Health Sciences',
        'department': 'Public Health',
        'abbreviation': 'CCH'
    },
    'BNS': {
        'program': 'Bachelor of Science in Nursing and Midwifery',
        'faculty': 'Malamulo College of Health Sciences',
        'department': 'Nursing',
        'abbreviation': 'BNS'
    }
}


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def clean_id_number(id_number):
    """Clean ID numbers by removing special characters"""
    if pd.isna(id_number):
        return None
    
    try:
        if isinstance(id_number, float):
            if id_number.is_integer():
                id_number = int(id_number)
        
        cleaned = str(id_number).upper().strip()
        cleaned = re.sub(r'[^A-Z0-9]', '', cleaned)
        return cleaned if cleaned else None
    except Exception as e:
        print(f"Error cleaning ID: {id_number} - {e}")
        return None


def extract_program_from_id(cleaned_id):
    """Extract program prefix from cleaned ID"""
    if not cleaned_id:
        return None
    
    cleaned_id = str(cleaned_id)
    prefixes = sorted(PROGRAM_MAPPING.keys(), key=len, reverse=True)
    
    for prefix in prefixes:
        if cleaned_id.startswith(prefix):
            return prefix
    return None


def extract_year_from_id(cleaned_id):
    """
    Extract year from ID (e.g., DCM22675 -> 2022, bmls17204 -> 2017)
    The year is the first 2 digits after the program prefix
    """
    if not cleaned_id:
        return None
    
    cleaned_id = str(cleaned_id)
    
    # First, try to find the program prefix
    prefixes = sorted(PROGRAM_MAPPING.keys(), key=len, reverse=True)
    program_prefix = None
    
    for prefix in prefixes:
        if cleaned_id.upper().startswith(prefix):
            program_prefix = prefix
            break
    
    if program_prefix:
        # Get the part after the prefix
        remaining = cleaned_id[len(program_prefix):]
        
        # Look for 2 digits at the start of the remaining string
        match = re.search(r'^(\d{2})', remaining)
        if match:
            year = match.group(1)
            try:
                year_int = int(year)
                # Handle years 2000-2030
                if 0 <= year_int <= 30:
                    if year_int < 10:
                        return f"200{year_int}"
                    else:
                        return f"20{year_int}"
                # Handle older years (e.g., 17 = 2017, 18 = 2018)
                elif 10 <= year_int <= 99:
                    # If it's 17-30, it's 2017-2030
                    if 17 <= year_int <= 30:
                        return f"20{year_int}"
                    # If it's 00-16, it's 2000-2016
                    elif 0 <= year_int <= 16:
                        if year_int < 10:
                            return f"200{year_int}"
                        else:
                            return f"20{year_int}"
            except:
                pass
    
    # Fallback: try to find any 2-digit year pattern
    match = re.search(r'(20|21|22|23|24|25|26|27|28|29|19|18|17)(\d{2})', cleaned_id)
    if match:
        year = match.group(1)
        try:
            year_int = int(year)
            if 17 <= year_int <= 30:
                return f"20{year_int}"
        except:
            pass
    
    # Try to find any 2 digits that could be a year
    match = re.search(r'(\d{2})', cleaned_id)
    if match:
        year = match.group(1)
        try:
            year_int = int(year)
            if 17 <= year_int <= 30:
                return f"20{year_int}"
            elif 0 <= year_int <= 16:
                if year_int < 10:
                    return f"200{year_int}"
                else:
                    return f"20{year_int}"
        except:
            pass
    
    return 'Unknown'


def safe_read_excel(file_path):
    """Safely read Excel file"""
    try:
        excel_file = pd.ExcelFile(file_path)
        sheet_names = excel_file.sheet_names
        excel_file.close()
        
        result = {}
        for sheet in sheet_names:
            df = pd.read_excel(file_path, sheet_name=sheet)
            result[sheet] = df
        return result
    except Exception as e:
        raise Exception(f"Error reading Excel file: {str(e)}")


def process_registered_excel(file_path):
    """Process Excel file with multiple sheets"""
    all_registered = []
    
    try:
        sheets_data = safe_read_excel(file_path)
        sheet_names = list(sheets_data.keys())
        
        print(f"Found sheets: {sheet_names}")
        
        for sheet_name in sheet_names:
            df = sheets_data[sheet_name]
            cols = df.columns.tolist()
            
            print(f"\nSheet: '{sheet_name}'")
            print(f"Columns: {cols}")
            
            if len(cols) >= 3:
                id_col = cols[2]
            else:
                print(f"Sheet '{sheet_name}' has only {len(cols)} columns, skipping...")
                continue
            
            name_col = cols[1] if len(cols) >= 2 else None
            
            if id_col is None or name_col is None:
                print(f"Could not find ID or Name column in sheet '{sheet_name}', skipping...")
                continue
            
            print(f"Using ID column: '{id_col}', Name column: '{name_col}'")
            
            registered_df = pd.DataFrame()
            registered_df['original_id'] = df[id_col].astype(str)
            registered_df['name'] = df[name_col].astype(str)
            
            gender_col = cols[3] if len(cols) > 3 else None
            credit_col = cols[4] if len(cols) > 4 else None
            res_col = cols[5] if len(cols) > 5 else None
            religion_col = cols[6] if len(cols) > 6 else None
            status_col = cols[7] if len(cols) > 7 else None
            
            registered_df['gender'] = df[gender_col].astype(str) if gender_col else 'N/A'
            registered_df['credit_hours'] = df[credit_col] if credit_col else 0
            registered_df['res_status'] = df[res_col].astype(str) if res_col else 'N/A'
            registered_df['religion'] = df[religion_col].astype(str) if religion_col else 'N/A'
            registered_df['student_status'] = df[status_col].astype(str) if status_col else 'Normal'
            
            registered_df['cleaned_id'] = registered_df['original_id'].apply(clean_id_number)
            
            registered_df = registered_df[registered_df['cleaned_id'].notna()]
            registered_df = registered_df[registered_df['cleaned_id'] != '']
            registered_df = registered_df[registered_df['cleaned_id'] != 'NAN']
            registered_df = registered_df[registered_df['cleaned_id'] != 'NONE']
            
            if len(registered_df) == 0:
                print(f"No valid student data in sheet '{sheet_name}'")
                continue
            
            # Extract program and year
            registered_df['program_prefix'] = registered_df['cleaned_id'].apply(extract_program_from_id)
            registered_df['year'] = registered_df['cleaned_id'].apply(extract_year_from_id)
            
            # Add program details
            registered_df['program_name'] = registered_df['program_prefix'].map(
                lambda x: PROGRAM_MAPPING.get(x, {}).get('program', 'Unknown') if x else 'Unknown'
            )
            registered_df['faculty'] = registered_df['program_prefix'].map(
                lambda x: PROGRAM_MAPPING.get(x, {}).get('faculty', 'Unknown') if x else 'Unknown'
            )
            registered_df['department'] = registered_df['program_prefix'].map(
                lambda x: PROGRAM_MAPPING.get(x, {}).get('department', 'Unknown') if x else 'Unknown'
            )
            
            registered_df['class'] = sheet_name
            
            all_registered.append(registered_df)
            print(f"Processed {len(registered_df)} students from sheet '{sheet_name}'")
        
        if all_registered:
            combined_df = pd.concat(all_registered, ignore_index=True)
            print(f"\nTotal registered students processed: {len(combined_df)}")
            return combined_df
        else:
            raise Exception("No valid data found in any sheet")
    
    except Exception as e:
        raise Exception(f"Error processing Excel file: {str(e)}")


def process_all_students_csv(file_path):
    """Process CSV file containing all students"""
    try:
        df = pd.read_csv(file_path)
        
        print(f"\nCSV Columns: {df.columns.tolist()}")
        print(f"Total rows: {len(df)}")
        
        id_col = 'ID Number'
        name_col = 'fullname'
        
        if id_col not in df.columns:
            for col in df.columns:
                if 'ID' in col or 'id' in col:
                    id_col = col
                    break
        
        if name_col not in df.columns:
            for col in df.columns:
                if 'name' in col.lower() or 'full' in col.lower():
                    name_col = col
                    break
        
        print(f"Using ID column: '{id_col}', Name column: '{name_col}'")
        
        all_students_df = pd.DataFrame()
        all_students_df['original_id'] = df[id_col].astype(str)
        all_students_df['fullname'] = df[name_col].astype(str)
        all_students_df['dob'] = df['dob'].astype(str) if 'dob' in df.columns else 'N/A'
        all_students_df['sex'] = df['sex'].astype(str) if 'sex' in df.columns else 'N/A'
        
        if 'email' in df.columns:
            all_students_df['email'] = df['email'].astype(str)
        if 'cell' in df.columns:
            all_students_df['cell'] = df['cell'].astype(str)
        
        all_students_df['cleaned_id'] = all_students_df['original_id'].apply(clean_id_number)
        
        all_students_df = all_students_df[all_students_df['cleaned_id'].notna()]
        all_students_df = all_students_df[all_students_df['cleaned_id'] != '']
        all_students_df = all_students_df[all_students_df['cleaned_id'] != 'NAN']
        all_students_df = all_students_df[all_students_df['cleaned_id'] != 'NONE']
        
        # Extract program and year
        all_students_df['program_prefix'] = all_students_df['cleaned_id'].apply(extract_program_from_id)
        all_students_df['year'] = all_students_df['cleaned_id'].apply(extract_year_from_id)
        
        all_students_df['program_name'] = all_students_df['program_prefix'].map(
            lambda x: PROGRAM_MAPPING.get(x, {}).get('program', 'Unknown') if x else 'Unknown'
        )
        all_students_df['faculty'] = all_students_df['program_prefix'].map(
            lambda x: PROGRAM_MAPPING.get(x, {}).get('faculty', 'Unknown') if x else 'Unknown'
        )
        all_students_df['department'] = all_students_df['program_prefix'].map(
            lambda x: PROGRAM_MAPPING.get(x, {}).get('department', 'Unknown') if x else 'Unknown'
        )
        
        print(f"Total all students processed: {len(all_students_df)}")
        
        return all_students_df
    
    except Exception as e:
        raise Exception(f"Error processing CSV file: {str(e)}")


def create_styled_excel(leavers_df, timestamp):
    """Create a styled Excel file with multiple sheets organized by program and year"""
    
    output = io.BytesIO()
    
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        
        # 1. Summary Sheet
        summary_data = []
        
        # Group by program and year
        grouped = leavers_df.groupby(['program_name', 'year']).size().reset_index(name='count')
        grouped = grouped.sort_values(['program_name', 'year'])
        
        # Header
        summary_data.append(['STUDENT LEAVER REPORT'])
        summary_data.append([f'Generated: {datetime.now().strftime("%B %d, %Y %H:%M")}'])
        summary_data.append([f'Total Students Who Left: {len(leavers_df)}'])
        summary_data.append([])
        
        # Overall stats by program
        program_stats = leavers_df.groupby('program_name').size().reset_index(name='Total')
        program_stats = program_stats.sort_values('Total', ascending=False)
        
        summary_data.append(['SUMMARY BY PROGRAM'])
        summary_data.append(['Program', 'Total Leavers'])
        for _, row in program_stats.iterrows():
            summary_data.append([row['program_name'], row['Total']])
        
        summary_data.append([])
        summary_data.append(['DETAILED BREAKDOWN BY PROGRAM AND YEAR'])
        summary_data.append(['Program', 'Year', 'Number of Students'])
        for _, row in grouped.iterrows():
            summary_data.append([row['program_name'], row['year'], row['count']])
        
        summary_df = pd.DataFrame(summary_data)
        summary_df.to_excel(writer, sheet_name='Summary', index=False, header=False)
        
        # 2. All Leavers Sheet
        leavers_display = leavers_df[['original_id', 'fullname', 'sex', 'dob', 'program_name', 'year', 'faculty', 'department']].copy()
        leavers_display.columns = ['ID Number', 'Full Name', 'Gender', 'DOB', 'Program', 'Year', 'Faculty', 'Department']
        leavers_display = leavers_display.sort_values(['Program', 'Year', 'ID Number'])
        leavers_display.to_excel(writer, sheet_name='All Leavers', index=False)
        
        # 3. Program-wise sheets with year grouping
        for program in leavers_df['program_name'].unique():
            if program == 'Unknown':
                continue
            
            program_data = leavers_df[leavers_df['program_name'] == program]
            
            faculty = program_data['faculty'].iloc[0] if len(program_data) > 0 else 'N/A'
            department = program_data['department'].iloc[0] if len(program_data) > 0 else 'N/A'
            
            sheet_name = program[:31]
            
            rows = []
            rows.append([f'Program: {program}'])
            rows.append([f'Faculty: {faculty}'])
            rows.append([f'Department: {department}'])
            rows.append([f'Total Students: {len(program_data)}'])
            rows.append([])
            
            # Group by year - sort years properly
            years = sorted(program_data['year'].unique())
            
            for year in years:
                year_data = program_data[program_data['year'] == year]
                rows.append([f'YEAR: {year} ({len(year_data)} students)'])
                rows.append(['ID Number', 'Full Name', 'Gender', 'DOB', 'Status'])
                
                for _, student in year_data.iterrows():
                    rows.append([
                        student['original_id'],
                        student['fullname'],
                        student['sex'],
                        student['dob'],
                        'Not Registered _Feb_2026'
                    ])
                rows.append([])
            
            df_program = pd.DataFrame(rows)
            df_program.to_excel(writer, sheet_name=sheet_name, index=False, header=False)
    
    # Apply styling
    output.seek(0)
    wb = load_workbook(output)
    
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        for row in ws.iter_rows(min_row=1, max_row=1):
            for cell in row:
                if cell.value and 'SUMMARY' not in str(cell.value).upper():
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    cell.border = border
    
    styled_output = io.BytesIO()
    wb.save(styled_output)
    styled_output.seek(0)
    
    return styled_output


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/process', methods=['POST'])
def process_files():
    registered_path = None
    all_students_path = None
    
    try:
        if 'registered_file' not in request.files or 'all_students_file' not in request.files:
            flash('Both files are required!', 'error')
            return redirect(url_for('index'))
        
        registered_file = request.files['registered_file']
        all_students_file = request.files['all_students_file']
        
        if registered_file.filename == '' or all_students_file.filename == '':
            flash('Please select both files!', 'error')
            return redirect(url_for('index'))
        
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        
        registered_path = os.path.join(app.config['UPLOAD_FOLDER'], f"registered_{timestamp}_{secure_filename(registered_file.filename)}")
        all_students_path = os.path.join(app.config['UPLOAD_FOLDER'], f"allstudents_{timestamp}_{secure_filename(all_students_file.filename)}")
        
        registered_file.save(registered_path)
        all_students_file.save(all_students_path)
        
        time.sleep(0.5)
        
        registered_df = process_registered_excel(registered_path)
        all_students_df = process_all_students_csv(all_students_path)
        
        all_ids = set(all_students_df['cleaned_id'])
        registered_ids = set(registered_df['cleaned_id'])
        leavers_ids = all_ids - registered_ids
        leavers_df = all_students_df[all_students_df['cleaned_id'].isin(leavers_ids)].copy()
        
        stats = {
            'total_all_students': len(all_students_df),
            'total_registered': len(registered_df),
            'total_leavers': len(leavers_df),
            'registration_rate': f"{(len(registered_df)/len(all_students_df)*100):.1f}%" if len(all_students_df) > 0 else "0%",
            'programs': leavers_df['program_name'].nunique(),
            'years': leavers_df['year'].nunique()
        }
        
        excel_output = create_styled_excel(leavers_df, timestamp)
        
        output_filename = f'leavers_report_{timestamp}.xlsx'
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)
        
        with open(output_path, 'wb') as f:
            f.write(excel_output.getvalue())
        
        csv_filename = f'leavers_data_{timestamp}.csv'
        csv_path = os.path.join(app.config['OUTPUT_FOLDER'], csv_filename)
        leavers_df[['original_id', 'fullname', 'sex', 'dob', 'program_name', 'year', 'faculty', 'department']].to_csv(csv_path, index=False)
        
        preview_data = leavers_df[['original_id', 'fullname', 'program_name', 'year']].head(10).to_dict('records')
        
        program_breakdown = leavers_df.groupby('program_name').size().reset_index(name='count')
        program_breakdown = program_breakdown.sort_values('count', ascending=False)
        program_breakdown = program_breakdown.to_dict('records')
        
        return render_template('results.html', 
                             stats=stats,
                             preview=preview_data,
                             total_leavers=len(leavers_df),
                             output_filename=output_filename,
                             csv_filename=csv_filename,
                             program_breakdown=program_breakdown)
    
    except Exception as e:
        print(f"Error: {str(e)}")
        flash(f'Error processing files: {str(e)}', 'error')
        return redirect(url_for('index'))
    
    finally:
        for path in [registered_path, all_students_path]:
            if path and os.path.exists(path):
                try:
                    os.remove(path)
                except:
                    pass


@app.route('/download/<filename>')
def download_file(filename):
    try:
        file_path = os.path.join(app.config['OUTPUT_FOLDER'], filename)
        if os.path.exists(file_path):
            return send_file(file_path, as_attachment=True, download_name=filename)
        else:
            flash('File not found!', 'error')
            return redirect(url_for('index'))
    except Exception as e:
        flash(f'Error downloading file: {str(e)}', 'error')
        return redirect(url_for('index'))


if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)