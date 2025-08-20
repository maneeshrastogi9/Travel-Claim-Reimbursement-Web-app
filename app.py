from flask import Flask, render_template, request, send_file, jsonify, session
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
import io

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024
app.secret_key = 'your-secret-key-here'

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

class ExcelGenerator:
    def __init__(self):
        self.header_font = Font(bold=True, size=12)
        self.normal_font = Font(size=11)
        self.border = Border(
            left=Side(style='thin'), 
            right=Side(style='thin'), 
            top=Side(style='thin'), 
            bottom=Side(style='thin')
        )
        self.center_aligned = Alignment(horizontal='center', vertical='center')
        self.left_aligned = Alignment(horizontal='left', vertical='center')
        self.header_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
    
    def setup_worksheet(self, ws):
        """Set up the basic worksheet structure"""
        column_widths = [5, 15, 20, 20, 15, 15, 15, 15, 15, 15, 15, 15, 15]
        for i, width in enumerate(column_widths, 1):
            ws.column_dimensions[chr(64 + i)].width = width
        
        return ws
    
    def add_title(self, ws, employee_data):
        """Add title and claim period to worksheet"""
        ws.merge_cells('A1:M1')
        ws['A1'] = "Travel Claim Reimbursement"
        ws['A1'].font = Font(bold=True, size=16)
        ws['A1'].alignment = self.center_aligned
        
        ws.merge_cells('A2:M2')
        ws['A2'] = f"Claim Period: {employee_data['claim_period']}"
        ws['A2'].alignment = self.center_aligned
        ws['A2'].font = Font(bold=True)
        
        return ws
    
    def add_employee_info(self, ws, employee_data):
        """Add employee information to worksheet"""
        info_rows = [
            ["EMPLOYEE NAME", employee_data['name'], "", "EMPLOYEE EMAIL", employee_data['email']],
            ["ERP CODE", employee_data['erp_code'], "", "CADRE", employee_data['cadre']],
            ["DESIGNATION", employee_data['designation'], "", "DEPARTMENT", employee_data['department']],
            ["BASE LOCATION", employee_data['base_location'], "", "REPORTING MANAGER", employee_data['reporting_manager']],
            ["MOBILE NO.", employee_data['mobile'], "", "APPROVED BY", employee_data['approver']],
            ["", "", "", "APPROVAL DATE", employee_data['approval_date']]
        ]
        
        for i, row in enumerate(info_rows, 3):
            for j, value in enumerate(row, 1):
                cell = ws.cell(row=i, column=j, value=value)
                if j in [1, 4]:
                    cell.font = self.header_font
                    cell.fill = self.header_fill
        
        return ws
    
    def add_section_headers(self, ws):
        """Add section headers to worksheet"""
        ws.merge_cells('A9:M9')
        ws['A9'] = "Accommodation"
        ws['A9'].font = self.header_font
        ws['A9'].alignment = self.center_aligned
        ws['A9'].fill = self.header_fill
        
        ws.merge_cells('A10:M10')
        ws['A10'] = "Travel"
        ws['A10'].font = self.header_font
        ws['A10'].alignment = self.center_aligned
        ws['A10'].fill = self.header_fill
        
        return ws
    
    def add_travel_headers(self, ws):
        """Add travel table headers to worksheet"""
        headers = [
            "Date of Travel", "Purpose of Travel", "Mode of Travel", 
            "Travel from (City name)", "Travel to (City name)", 
            "From Landmark (Google)", "To Landmark (Google)", 
            "Distance (Kms)", "Mode of Travel approved by Reporting Manager", 
            "Amount to be approved by Reporting Manager", "MOA", 
            "Number of days of stay", "Amount"
        ]
        
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=11, column=col, value=header)
            cell.font = self.header_font
            cell.alignment = self.center_aligned
            cell.fill = self.header_fill
            cell.border = self.border
        
        return ws
    
    def add_travel_entries(self, ws, travel_entries):
        """Add travel entries to worksheet"""
        for i, entry in enumerate(travel_entries, 12):
            ws.cell(row=i, column=1, value=entry['date_of_travel']).border = self.border
            ws.cell(row=i, column=2, value=entry['purpose']).border = self.border
            ws.cell(row=i, column=3, value=entry['mode_of_travel']).border = self.border
            ws.cell(row=i, column=4, value=entry['travel_from']).border = self.border
            ws.cell(row=i, column=5, value=entry['travel_to']).border = self.border
            ws.cell(row=i, column=6, value=entry['from_landmark']).border = self.border
            ws.cell(row=i, column=7, value=entry['to_landmark']).border = self.border
            ws.cell(row=i, column=8, value=entry['distance']).border = self.border
            ws.cell(row=i, column=13, value=entry['amount']).border = self.border
        
        return ws, len(travel_entries) + 12
    
    def add_total_row(self, ws, total_row):
        """Add total row to worksheet"""
        ws.merge_cells(f'A{total_row}:L{total_row}')
        ws[f'A{total_row}'] = "Grand Total"
        ws[f'A{total_row}'].font = self.header_font
        ws[f'A{total_row}'].alignment = self.center_aligned
        ws[f'A{total_row}'].border = self.border
        
        total_formula = f"=SUM(M12:M{total_row-1})"
        ws[f'M{total_row}'] = total_formula
        ws[f'M{total_row}'].font = self.header_font
        ws[f'M{total_row}'].border = self.border
        
        return ws
    
    def generate_excel(self, employee_data, travel_entries):
        """Generate Excel file from employee data and travel entries"""
        wb = Workbook()
        ws = wb.active
        ws.title = "Travel Claim"
        
        # Build the Excel sheet step by step
        ws = self.setup_worksheet(ws)
        ws = self.add_title(ws, employee_data)
        ws = self.add_employee_info(ws, employee_data)
        ws = self.add_section_headers(ws)
        ws = self.add_travel_headers(ws)
        ws, total_row = self.add_travel_entries(ws, travel_entries)
        ws = self.add_total_row(ws, total_row)
        
        # Save to bytes buffer
        excel_buffer = io.BytesIO()
        wb.save(excel_buffer)
        excel_buffer.seek(0)
        
        return excel_buffer

@app.route('/')
def index():
    session.pop('employee_data', None)
    session.pop('travel_entries', None)
    return render_template('index.html')

@app.route('/add_travel', methods=['POST'])
def add_travel():
    try:
        # Get form data
        if 'employee_data' not in session:
            employee_data = {
                'name': request.form.get('employee_name'),
                'email': request.form.get('employee_email'),
                'erp_code': request.form.get('erp_code'),
                'cadre': request.form.get('cadre'),
                'designation': request.form.get('designation'),
                'department': request.form.get('department'),
                'base_location': request.form.get('base_location'),
                'reporting_manager': request.form.get('reporting_manager'),
                'mobile': request.form.get('mobile'),
                'approver': request.form.get('approver'),
                'approval_date': request.form.get('approval_date'),
                'claim_period': request.form.get('claim_period')
            }
            session['employee_data'] = employee_data
        else:
            employee_data = session['employee_data']
        
        # Validate required fields
        required_fields = ['travel_from', 'travel_to', 'date_of_travel', 'purpose', 
                          'mode_of_travel', 'distance', 'amount']
        for field in required_fields:
            if not request.form.get(field):
                return jsonify({'success': False, 'error': f'Missing required field: {field}'}), 400
        
        # Get travel entry
        travel_entry = {
            'travel_from': request.form.get('travel_from'),
            'travel_to': request.form.get('travel_to'),
            'date_of_travel': request.form.get('date_of_travel'),
            'purpose': request.form.get('purpose'),
            'mode_of_travel': request.form.get('mode_of_travel'),
            'distance': request.form.get('distance'),
            'amount': request.form.get('amount'),
            'from_landmark': request.form.get('from_landmark', ''),
            'to_landmark': request.form.get('to_landmark', '')
        }
        
        # Add to session storage
        if 'travel_entries' not in session:
            session['travel_entries'] = []
        
        session['travel_entries'].append(travel_entry)
        session.modified = True
        
        # Return success response
        return jsonify({
            'success': True, 
            'message': 'Travel entry added successfully',
            'entries_count': len(session['travel_entries'])
        })
        
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500

@app.route('/get_entries')
def get_entries():
    try:
        travel_entries = session.get('travel_entries', [])
        return jsonify({'entries': travel_entries})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/generate_excel')
def generate_excel_route():
    try:
        # Get data from session
        employee_data = session.get('employee_data', {})
        travel_entries = session.get('travel_entries', [])
        
        if not employee_data:
            return jsonify({'error': 'Employee data not found. Please fill in the employee information first.'}), 400
            
        if not travel_entries:
            return jsonify({'error': 'No travel entries found. Please add at least one travel entry.'}), 400
        
        # Generate Excel
        generator = ExcelGenerator()
        excel_buffer = generator.generate_excel(employee_data, travel_entries)
        
        # Generate filename
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"Travel_Claim_{employee_data['name']}_{timestamp}.xlsx"
        
        # Clear session data after generating Excel
        session.pop('employee_data', None)
        session.pop('travel_entries', None)
        
        return send_file(
            excel_buffer,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/clear_session')
def clear_session():
    session.pop('employee_data', None)
    session.pop('travel_entries', None)
    return jsonify({'success': True})

if __name__ == '__main__':
    try:
        port = 5000
        while port < 5010:
            try:
                print(f"Trying to start server on port {port}...")
                app.run(debug=True, port=port, use_reloader=False)
                break
            except OSError as e:
                if "Address already in use" in str(e):
                    print(f"Port {port} is already in use, trying next port...")
                    port += 1
                else:
                    raise e
        else:
            print("Could not find an available port. Please close other applications and try again.")
    except KeyboardInterrupt:
        print("\nServer stopped by user")
    except Exception as e:
        print(f"Error starting server: {e}")