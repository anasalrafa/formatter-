import pandas as pd
from datetime import datetime, timedelta
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

class AttendanceProcessor:
    def __init__(self):
        self.raw_data = None
        self.processed_data = None
        
    def load_excel(self, file_path):
        """Load raw attendance data from Excel file"""
        try:
            self.raw_data = pd.read_excel(file_path)
            return True, "File loaded successfully"
        except Exception as e:
            return False, f"Error loading file: {str(e)}"
    
    def process_attendance(self):
        """Process raw attendance data into formatted monthly report"""
        if self.raw_data is None:
            return False, "No data loaded"
        
        try:
            # Group by employee
            employees = {}
            
            for _, row in self.raw_data.iterrows():
                emp_id = str(row['Employee ID']).strip()
                first_name = str(row['First Name']).strip()
                department = str(row['Department']).strip()
                date_str = str(row['Date']).split()[0]
                time_str = str(row['Time']).strip()
                punch_state = str(row['Punch State']).strip().lower()
                
                # Parse date
                try:
                    punch_date = datetime.strptime(date_str, '%Y-%m-%d')
                except:
                    continue
                
                # Initialize employee if not exists
                if emp_id not in employees:
                    employees[emp_id] = {
                        'name': first_name,
                        'department': department,
                        'punches': defaultdict(list)
                    }
                
                # Add punch record
                employees[emp_id]['punches'][punch_date].append({
                    'time': time_str,
                    'state': punch_state
                })
            
            # Process each employee's punches
            self.processed_data = []
            
            for emp_id in sorted(employees.keys(), key=lambda x: (isinstance(x, str), x)):
                emp_info = employees[emp_id]
                emp_record = {
                    'Employee ID': emp_id,
                    'First Name': emp_info['name'],
                    'Department': emp_info['department']
                }
                
                # Get all dates and find month range
                all_dates = list(emp_info['punches'].keys())
                if not all_dates:
                    continue
                
                all_dates.sort()
                month_date = all_dates[0]
                
                # Process each day of the month
                for day in range(1, 32):
                    try:
                        current_date = month_date.replace(day=day)
                    except ValueError:
                        emp_record[f'Day {day}'] = ""
                        continue
                    
                    if current_date not in emp_info['punches']:
                        emp_record[f'Day {day}'] = ""
                        continue
                    
                    punches = emp_info['punches'][current_date]
                    formatted_punch = self._format_punch(punches, current_date, emp_info['punches'])
                    emp_record[f'Day {day}'] = formatted_punch
                
                self.processed_data.append(emp_record)
            
            return True, f"Processed {len(self.processed_data)} employees"
            
        except Exception as e:
            return False, f"Error processing data: {str(e)}"
    
    def _format_punch(self, punches, date, all_punches):
        """Format punch records for a single day"""
        # Separate check-ins and check-outs
        check_ins = []
        check_outs = []
        
        for punch in punches:
            if 'check in' in punch['state'] or 'in' in punch['state']:
                check_ins.append(punch['time'])
            elif 'check out' in punch['state'] or 'out' in punch['state']:
                check_outs.append(punch['time'])
        
        # Remove duplicates and sort
        check_ins = sorted(list(set(check_ins)))
        check_outs = sorted(list(set(check_outs)))
        
        # Case 1: Same day check-in and check-out
        if check_ins and check_outs:
            earliest_in = check_ins[0]
            latest_out = check_outs[-1]
            return f"{earliest_in} - {latest_out}"
        
        # Case 2: Only check-in (might be next day checkout)
        if check_ins and not check_outs:
            earliest_in = check_ins[0]
            
            # Look for checkout on next day
            next_date = date + timedelta(days=1)
            if next_date in all_punches:
                next_punches = all_punches[next_date]
                next_check_outs = []
                for punch in next_punches:
                    if 'check out' in punch['state'] or 'out' in punch['state']:
                        next_check_outs.append(punch['time'])
                
                if next_check_outs:
                    next_check_outs = sorted(list(set(next_check_outs)))
                    earliest_next_out = next_check_outs[0]
                    return f"{earliest_in}-{earliest_next_out}"
            
            return earliest_in
        
        # Case 3: Only check-out
        if check_outs:
            earliest_out = check_outs[0]
            return earliest_out
        
        return ""
    
    def save_excel(self, output_path):
        """Save processed data to Excel file"""
        if self.processed_data is None:
            return False, "No processed data to save"
        
        try:
            df = pd.DataFrame(self.processed_data)
            
            # Save to Excel
            df.to_excel(output_path, index=False, sheet_name='Attendance', engine='openpyxl')
            
            # Style the Excel file
            from openpyxl import load_workbook
            wb = load_workbook(output_path)
            ws = wb.active
            
            # Style header row
            header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            header_font = Font(bold=True, color="FFFFFF")
            
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            
            # Set column widths and center align data
            for col_num, column_title in enumerate(df.columns, 1):
                column_letter = ws.cell(row=1, column=col_num).column_letter
                
                if col_num <= 3:
                    ws.column_dimensions[column_letter].width = 20
                else:
                    ws.column_dimensions[column_letter].width = 12
                
                # Center align data in this column
                for row_num in range(2, len(df) + 2):
                    cell = ws.cell(row=row_num, column=col_num)
                    cell.alignment = Alignment(horizontal="center", vertical="center")
            
            wb.save(output_path)
            return True, f"File saved successfully: {output_path}"
            
        except Exception as e:
            return False, f"Error saving file: {str(e)}"
    
    def get_preview_data(self, limit=10):
        """Get preview of processed data"""
        if self.processed_data is None:
            return None
        
        df = pd.DataFrame(self.processed_data[:limit])
        return df
