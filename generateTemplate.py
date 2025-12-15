import json
import os
from datetime import datetime, timedelta
from calendar import monthrange
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

def load_json_file(filepath):
    """Load JSON data from a file."""
    with open(filepath, 'r', encoding='utf-8') as f:
        return json.load(f)

def get_weekday_name(date):
    """Get the weekday name for a given date."""
    weekdays = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']
    return weekdays[date.weekday()]

def get_month_name(month_num):
    """Get the month name from month number."""
    months = ['', 'January', 'February', 'March', 'April', 'May', 'June',
              'July', 'August', 'September', 'October', 'November', 'December']
    return months[month_num]

def get_quarter(month):
    """Get the quarter number (1-4) from month number."""
    return (month - 1) // 3 + 1

def generate_timeline_data(start_date_str, end_date_str, data_input="monthly"):
    """Generate timeline data based on starting and ending dates and data input type."""
    start_date = datetime.strptime(start_date_str, "%Y-%m-%d")
    end_date = datetime.strptime(end_date_str, "%Y-%m-%d")
    
    timeline_data = []
    period_no = 1
    current_date = start_date
    
    data_input_lower = data_input.lower() if data_input else "monthly"
    
    if data_input_lower == "daily":
        # Daily: startdate == enddate, daily increments
        while current_date <= end_date:
            period_start = current_date
            period_end = current_date  # Same as start date for daily
            
            weekday = get_weekday_name(period_start)
            month_name = get_month_name(period_start.month)
            quarter = get_quarter(period_start.month)
            year = period_start.year
            month_year = f"{month_name} {year}"
            period = f"{quarter}Q{str(year)[-2:]}"
            
            timeline_data.append({
                'No': period_no,
                'Starting Date': period_start.strftime("%Y-%m-%d"),
                'End Date': period_end.strftime("%Y-%m-%d"),
                'Starting Week Day': weekday,
                'Month': period_start.month,
                'Quarter': quarter,
                'Year': year,
                'Month & Year': month_year,
                'Period': period
            })
            
            period_no += 1
            current_date += timedelta(days=1)
    
    elif data_input_lower == "weekly":
        # Weekly: end date equals end of the week (Sunday), weekly increments
        # Starting Week Day defaults to Monday (constant)
        default_weekday = "Monday"
        
        while current_date <= end_date:
            # Find the start of the week (Monday)
            days_since_monday = current_date.weekday()  # 0=Monday, 6=Sunday
            period_start = current_date - timedelta(days=days_since_monday)
            
            # Find the end of the week (Sunday)
            days_until_sunday = 6 - current_date.weekday()
            period_end = current_date + timedelta(days=days_until_sunday)
            
            # If period_end exceeds end_date, use end_date
            if period_end > end_date:
                period_end = end_date
            
            # Use constant weekday (Monday) for Starting Week Day
            weekday = default_weekday
            
            month_name = get_month_name(period_start.month)
            quarter = get_quarter(period_start.month)
            year = period_start.year
            month_year = f"{month_name} {year}"
            period = f"{quarter}Q{str(year)[-2:]}"
            
            timeline_data.append({
                'No': period_no,
                'Starting Date': period_start.strftime("%Y-%m-%d"),
                'End Date': period_end.strftime("%Y-%m-%d"),
                'Starting Week Day': weekday,
                'Month': period_start.month,
                'Quarter': quarter,
                'Year': year,
                'Month & Year': month_year,
                'Period': period
            })
            
            period_no += 1
            # Move to next week (next Monday)
            current_date = period_end + timedelta(days=1)
    
    else:  # monthly (default)
        # Monthly: end date equals end of the month, monthly increments
        # Starting Week Day is the start day of that month
        current_date = start_date.replace(day=1)  # Start from first day of starting month
        
        while current_date <= end_date:
            # Calculate period start (first day of month)
            period_start = current_date.replace(day=1)
            
            # Calculate period end (last day of month)
            last_day = monthrange(current_date.year, current_date.month)[1]
            period_end = current_date.replace(day=last_day)
            
            # If period_end exceeds end_date, use end_date
            if period_end > end_date:
                period_end = end_date
            
            # Get weekday name for the start of the month
            weekday = get_weekday_name(period_start)
            
            month_name = get_month_name(period_start.month)
            quarter = get_quarter(period_start.month)
            year = period_start.year
            month_year = f"{month_name} {year}"
            period = f"{quarter}Q{str(year)[-2:]}"
            
            timeline_data.append({
                'No': period_no,
                'Starting Date': period_start.strftime("%Y-%m-%d"),
                'End Date': period_end.strftime("%Y-%m-%d"),
                'Starting Week Day': weekday,
                'Month': period_start.month,
                'Quarter': quarter,
                'Year': year,
                'Month & Year': month_year,
                'Period': period
            })
            
            period_no += 1
            
            # Move to next month
            if current_date.month == 12:
                current_date = current_date.replace(year=current_date.year + 1, month=1)
            else:
                current_date = current_date.replace(month=current_date.month + 1)
    
    return timeline_data

def create_excel_template(input_file, sector_file, output_file):
    """Create Excel template with i_Actuals tab based on input and sector data."""
    
    # Load input data
    input_data = load_json_file(input_file)
    sector_data = load_json_file(sector_file)
    
    # Get the sector from input
    sector_name = input_data.get("Sector", "")
    
    # Get dates from input
    starting_date = input_data.get("Starting Date", "")
    ending_date = input_data.get("Ending Date", "")
    data_input = input_data.get("Data Input", "monthly")
    
    if not starting_date or not ending_date:
        raise ValueError("Starting Date and Ending Date must be provided in input.json")
    
    # Generate timeline data
    timeline_data = generate_timeline_data(starting_date, ending_date, data_input)
    
    # Get sector line items
    if sector_name not in sector_data:
        raise ValueError(f"Sector '{sector_name}' not found in sectorLineItems.json")
    
    sector_line_items = sector_data[sector_name]
    
    # Create workbook and worksheet
    wb = Workbook()
    ws = wb.active
    ws.title = "i_Actuals"
    
    # Define timeline columns
    timeline_columns = [
        "No",
        "Starting Date",
        "End Date",
        "Starting Week Day",
        "Month",
        "Quarter",
        "Year",
        "Month & Year",
        "Period"
    ]
    
    # Build header rows
    row1 = []
    row2 = []
    
    # Track group boundaries for borders
    group_boundaries = []
    
    # Add TIMELINE group
    row1.append("TIMELINE")
    row2.extend(timeline_columns)
    group_boundaries.append((1, len(timeline_columns)))  # (start_col, num_cols)
    
    # Add sector groups
    current_col = len(timeline_columns) + 1
    for category in sector_line_items.keys():
        line_items = sector_line_items[category]
        # Add category name to row 1 (will be merged later)
        row1.append(category)
        # Add line items to row 2, plus a "Total" column at the end
        row2.extend(line_items)
        row2.append(f"Total ({category})")  # Add Total column
        # Include Total column in the group count
        total_cols = len(line_items) + 1
        group_boundaries.append((current_col, total_cols))  # (start_col, num_cols)
        current_col += total_cols
    
    # Write headers to worksheet
    ws.append(row1)
    ws.append(row2)
    
    # Style and merge cells
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    # Define border styles
    thick_border = Border(
        left=Side(style='thick'),
        right=Side(style='thick'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Style row 1 - merge and set values properly
    current_col = 1
    for i, header in enumerate(row1):
        # Determine how many columns to merge
        if i == 0:  # TIMELINE
            num_cols = len(timeline_columns)
        else:  # Sector categories (including Total column)
            category = list(sector_line_items.keys())[i - 1]
            num_cols = len(sector_line_items[category]) + 1  # +1 for Total column
        
        # Set value and merge cells for this header
        cell = ws.cell(row=1, column=current_col)
        cell.value = header  # Explicitly set the value
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = align_center
        
        # Merge cells for this header
        if num_cols > 1:
            ws.merge_cells(start_row=1, start_column=current_col, 
                          end_row=1, end_column=current_col + num_cols - 1)
            # After merging, set the value on the merged cell
            merged_cell = ws.cell(row=1, column=current_col)
            merged_cell.value = header
            merged_cell.font = header_font
            merged_cell.fill = header_fill
            merged_cell.alignment = align_center
        
        current_col += num_cols
    
    # Define normal border style for headers
    header_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Style row 1 - add borders to header cells
    for col in range(1, len(row2) + 1):
        cell = ws.cell(row=1, column=col)
        cell.border = header_border
    
    # Style row 2 - add borders and styling
    for col in range(1, len(row2) + 1):
        cell = ws.cell(row=2, column=col)
        cell.font = Font(bold=True, size=10)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        cell.border = header_border
    
    # Populate timeline data
    timeline_start_row = 3  # Start after headers (rows 1 and 2)
    for idx, period_data in enumerate(timeline_data):
        row = timeline_start_row + idx
        col = 1
        ws.cell(row=row, column=col).value = period_data['No']
        col += 1
        ws.cell(row=row, column=col).value = period_data['Starting Date']
        col += 1
        ws.cell(row=row, column=col).value = period_data['End Date']
        col += 1
        ws.cell(row=row, column=col).value = period_data['Starting Week Day']
        col += 1
        ws.cell(row=row, column=col).value = period_data['Month']
        col += 1
        ws.cell(row=row, column=col).value = period_data['Quarter']
        col += 1
        ws.cell(row=row, column=col).value = period_data['Year']
        col += 1
        ws.cell(row=row, column=col).value = period_data['Month & Year']
        col += 1
        ws.cell(row=row, column=col).value = period_data['Period']
    
    # Calculate the maximum row needed (headers + timeline data)
    max_data_row = timeline_start_row + len(timeline_data) - 1
    border_end_row = max(50, max_data_row)  # At least row 50, or more if needed
    for start_col, num_cols in group_boundaries:
        end_col = start_col + num_cols - 1
        
        # Apply thick left border on first column of each group (rows 1 to 50)
        for row in range(1, border_end_row + 1):
            cell = ws.cell(row=row, column=start_col)
            existing = cell.border or Border()
            cell.border = Border(
                left=Side(style='thick'),
                right=existing.right if existing.right else Side(),
                top=existing.top if existing.top else Side(),
                bottom=existing.bottom if existing.bottom else Side()
            )
        
        # Apply thick right border on last column of each group (rows 1 to 50)
        for row in range(1, border_end_row + 1):
            cell = ws.cell(row=row, column=end_col)
            existing = cell.border or Border()
            cell.border = Border(
                left=existing.left if existing.left else Side(),
                right=Side(style='thick'),
                top=existing.top if existing.top else Side(),
                bottom=existing.bottom if existing.bottom else Side()
            )
    
    # Adjust column widths
    for col in range(1, len(row2) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 15
    
    # Save workbook
    wb.save(output_file)
    print(f"Excel template created successfully: {output_file}")

if __name__ == "__main__":
    input_file = "input.json"
    sector_file = "sectorLineItems.json"
    
    # Load input to get sector name and data input for filename
    input_data = load_json_file(input_file)
    sector_name = input_data.get("Sector", "")
    data_input = input_data.get("Data Input", "monthly")
    data_input_lower = data_input.lower() if data_input else "monthly"
    
    # Create filename with sector name and data input
    if sector_name:
        # Clean sector name for filename (remove special characters)
        clean_sector = "".join(c for c in sector_name if c.isalnum() or c in (' ', '-', '_')).strip()
        clean_sector = clean_sector.replace(' ', '_')
        output_file = f"{clean_sector}_{data_input_lower}_financial_template.xlsx"
    else:
        output_file = f"{data_input_lower}_financial_template.xlsx"
    
    create_excel_template(input_file, sector_file, output_file)

