# PAC Forecast Tool

An enhanced graphical tool to help you quickly generate forecasts for your area of responsibility in PAC (Planning and Analysis Cycle). This tool matches the structure of the Automotive PD_SE_MFG_Budget template and supports monthly breakdowns.

## Features

- **Excel Template Compatibility**: Matches the structure of your existing budget templates
- **Monthly Breakdown**: Enter forecasts by month for detailed planning
- **Budget Overview Tab**: Manage Turnover, Direct Costs, and Overheads with monthly columns
- **Project Detail Tab**: Track individual projects/cost centres with cost breakdowns
- **Excel Import/Export**: Import from existing templates and export in matching format
- **Real-time Calculations**: Automatic totals and margin calculations
- **Save/Load**: Save forecasts as JSON for version control and easy editing

## Installation

1. Make sure you have Python 3.7 or higher installed
2. Install required packages:
   ```bash
   pip install -r requirements.txt
   ```

## Usage

### Running the Tool

Run the enhanced version:
```bash
python pac_forecast_tool.py
```

Or the original simple version:
```bash
python forecast_tool.py
```

### Budget Overview Tab

1. **Set Year and Area**: Enter the forecast year and your area of responsibility
2. **Edit Monthly Values**: 
   - Select a category (Turnover, Direct Costs, Overheads)
   - Select an item from that category
   - Choose a month
   - Enter the amount
   - Click "Update" to save
3. **View Totals**: Total column automatically calculates sum of all months

**Categories Available:**
- **Turnover**: Sales, Internal Sales, WIP & Other Income
- **Direct Costs**: PAC Direct Cost, Sub-Contractor Costs, Materials, Expenses, Existing PAC Team, Business Unit Direct OH
- **Overheads**: Personnel Costs, Administration Costs, Establishment Costs, Financial Costs, Motor Travel and Entertaining

### Project Detail Tab

1. **Add Projects**: 
   - Enter project/cost centre name
   - Enter total revenue
   - Click "Add Project"
   - Default cost structure will be created automatically

2. **Add Cost Items**:
   - Select a project
   - Choose cost type
   - Enter percentage or total amount
   - Click "Add Cost"
   - Monthly distribution is calculated automatically

### Export and Import

- **Export to Excel**: Creates an Excel file matching your template structure with:
  - Cover sheet
  - Budget Overview sheet with monthly columns
  - Turnover Detail sheet with project breakdowns
  
- **Import from Excel**: Load data from existing Excel templates (manual review may be needed for complex structures)

- **Save/Load JSON**: Save your work as JSON for:
  - Version control
  - Quick loading and editing
  - Data portability

### Generate Summary

Click "Generate Summary" to view:
- Total Turnover
- Total Direct Costs
- Net Margin and percentage
- Total Overheads
- Operating Profit/(Loss) and percentage

## Excel Template Structure

The tool is designed to match the structure of your budget template:

- **Cover Sheet**: Title page with area and date
- **Budget Overview Sheet**: 
  - Categories and items in rows
  - Monthly columns (12 months)
  - Total column
- **Turnover Detail Sheet**:
  - Projects/Cost Centres
  - Cost breakdowns with percentages
  - Monthly distribution

## Tips

- Start with the Budget Overview tab for high-level planning
- Use Project Detail tab for project-specific forecasts
- Monthly amounts are automatically distributed evenly (you can adjust manually)
- Save frequently using "Save Forecast"
- Export to Excel when ready to share or submit
- Use "Generate Summary" to quickly check key metrics

## Requirements

- Python 3.7+
- tkinter (usually included with Python)
- pandas >= 2.0.0
- openpyxl >= 3.1.0
- pdfplumber >= 0.10.0 (for reading PDF reference documents)

## Files

- `pac_forecast_tool.py` - Enhanced version with monthly breakdowns and Excel template matching
- `forecast_tool.py` - Original simple version
- `requirements.txt` - Python package dependencies
- `README.md` - This file

## License

This tool is provided as-is for internal use.
