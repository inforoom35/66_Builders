from fastapi import FastAPI, APIRouter, UploadFile, File, HTTPException
from fastapi.responses import FileResponse, StreamingResponse
from dotenv import load_dotenv
from starlette.middleware.cors import CORSMiddleware
from motor.motor_asyncio import AsyncIOMotorClient
import os
import logging
from pathlib import Path
from pydantic import BaseModel, Field
from typing import List, Dict, Any, Optional
import uuid
from datetime import datetime, timezone, timedelta, time
import openpyxl
from openpyxl.utils import get_column_letter
from collections import defaultdict
import shutil
import tempfile
import re
import zipfile
import io

ROOT_DIR = Path(__file__).parent
load_dotenv(ROOT_DIR / '.env')

# MongoDB connection
mongo_url = os.environ['MONGO_URL']
client = AsyncIOMotorClient(mongo_url)
db = client[os.environ['DB_NAME']]

# Create the main app without a prefix
app = FastAPI()

# Create a router with the /api prefix
api_router = APIRouter(prefix="/api")

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

# Directories for file storage
UPLOAD_DIR = Path("/app/uploads")
OUTPUT_DIR = Path("/app/outputs")
TEMPLATE_DIR = Path("/app/templates")
CHEATSHEET_DIR = Path("/app/cheatsheets")
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)
TEMPLATE_DIR.mkdir(exist_ok=True)
CHEATSHEET_DIR.mkdir(exist_ok=True)

# Default template path
DEFAULT_TEMPLATE_PATH = TEMPLATE_DIR / "wh347_template.xlsx"

# Service Item to SOC Code Mapping
SERVICE_ITEM_TO_SOC = {
    "carpenter helpers": "47-3012",
    "carpenters": "47-2031",
    "hazardous materials removal workers": "47-4041",
    "demo": "47-4041",
    "construction trade helpers": "47-3019",
    "roofers": "47-2181",
    "painters": "47-2141",
    "floor layers": "47-2042",
    "fence erectors": "47-4031",
    "hvac": "49-9021",
    "cement mason and concrete finishers": "47-2051",
    "plumbers": "47-2152",
    "brickmasons and blockmasons": "47-2021",
    "brickmasons and blockmasons helpers": "47-3011",
    "roofer helpers": "47-3016",
    "asbestos worker": "ASBE0047-002",
    # Common service items from QuickBooks
    "interior": "47-4041",
    "debris removal": "47-4041",
    "exterior": "47-4041",
    "roofing": "47-2181",
    "painting": "47-2141",
    "carpentry": "47-2031",
    "plumbing": "47-2152",
    "electrical": "47-2111",
    "masonry": "47-2021",
    "concrete": "47-2051",
    "framing": "47-2031",
    "drywall": "47-2081",
    "flooring": "47-2042",
    "insulation": "47-2131",
    "general labor": "47-3019",
    "cleanup": "47-4041",
    "demolition": "47-4041",
}

# SOC Code to Hourly Wage Mapping (from cheat sheet)
SOC_TO_HOURLY_WAGE = {
    "47-3012": 17,  # Carpenter Helpers
    "47-2031": 20,  # Carpenters
    "47-4041": 18,  # Hazardous Materials Removal Workers / Demo
    "47-3019": 16,  # Construction Trade Helpers
    "47-2181": 18,  # Roofers
    "47-2141": 16,  # Painters
    "47-2042": 16,  # Floor Layers
    "47-4031": 18,  # Fence Erectors
    "49-9021": 20,  # HVAC
    "47-2051": 20,  # Cement Mason and Concrete Finishers
    "47-2152": 21,  # Plumbers
    "47-2021": 23,  # Brickmasons and Blockmasons
    "47-3011": 18,  # Brickmasons and Blockmasons Helpers
    "47-3016": 18,  # Roofer Helpers
    "ASBE0047-002": 40,  # Asbestos worker / Demo
    "47-2111": 20,  # Electrical (default)
    "47-2081": 18,  # Drywall (default)
    "47-2131": 18,  # Insulation (default)
}

# Excluded job codes (not actual work)
EXCLUDED_JOBCODES = {"lunch break", "paid time off", "holiday", "pto", "break", "vacation", "sick"}

# Pydantic Models
class OutputFile(BaseModel):
    project: str
    filename: str
    file_id: str
    workers: int
    total_hours: float

class ProjectConfig(BaseModel):
    """Optional project configuration for WH-347 header fields."""
    project_no: Optional[str] = None
    certified_payroll_no: Optional[str] = None
    contractor_name: Optional[str] = None
    project_location: Optional[str] = None
    wage_determination_no: Optional[str] = None
    contractor_address: Optional[str] = None
    phone: Optional[str] = None
    email: Optional[str] = None

class ProcessingResult(BaseModel):
    success: bool
    message: str
    projects: List[Dict[str, Any]] = []
    warnings: List[str] = []
    output_files: List[OutputFile] = []
    week_ending: Optional[str] = None

class ProjectInfo(BaseModel):
    project_name: str
    job_address: str
    workers: List[Dict[str, Any]]
    total_hours: float
    week_ending: str

class CheatSheetMapping(BaseModel):
    service_item: str
    soc_code: str
    hourly_wage: float

def normalize_service_item(service_item: str) -> str:
    """Normalize service item for lookup."""
    if not service_item:
        return ""
    # Remove special characters and normalize
    normalized = service_item.lower().strip()
    normalized = re.sub(r'[^a-z0-9\s]', '', normalized)
    normalized = re.sub(r'\s+', ' ', normalized)
    return normalized

def parse_cheat_sheet(file_path: Path) -> Dict[str, Dict[str, Any]]:
    """Parse cheat sheet Excel file and extract SOC code and wage mappings.
    
    Returns a dict with structure:
    - '_global': {normalized_title: {soc_code, hourly_wage}} for entries without project
    - project_name: {normalized_title: {soc_code, hourly_wage}} for project-specific entries
    """
    mappings = {'_global': {}}
    
    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        ws = wb.active
        
        # Find header row and column indices
        headers = {}
        header_row = 1
        
        for row_num in range(1, 6):  # Check first 5 rows for headers
            for col_num in range(1, 15):  # Check first 15 columns
                cell = ws.cell(row=row_num, column=col_num)
                if cell.value:
                    val = str(cell.value).lower().strip().rstrip(':')
                    if 'project' in val and 'name' in val:
                        headers['project'] = col_num
                        header_row = row_num
                    elif 'soc title' in val or ('title' in val and 'project' not in val):
                        headers['title'] = col_num
                        header_row = row_num
                    elif 'soc code' in val or 'code' in val:
                        headers['code'] = col_num
                    elif 'hourly' in val or 'wage' in val or 'rate' in val:
                        headers['wage'] = col_num
                    elif 'fringe' in val:
                        headers['fringe'] = col_num
        
        logger.info(f"Cheat sheet headers found: {headers} at row {header_row}")
        
        # Determine column positions
        has_project_col = 'project' in headers
        
        if has_project_col:
            # New format with project column: A=Project, B=Title, C=Code, D=Wage
            project_col = headers.get('project', 1)
            title_col = headers.get('title', 2)
            code_col = headers.get('code', 3)
            wage_col = headers.get('wage', 4)
        elif 'title' in headers and 'code' in headers:
            # Old format without project column
            project_col = None
            title_col = headers['title']
            code_col = headers['code']
            wage_col = headers.get('wage', code_col + 1)
        else:
            # Fallback: assume format A=Project, B=Title, C=Code, D=Wage
            project_col = 1
            title_col = 2
            code_col = 3
            wage_col = 4
            logger.info("Using fallback column positions: A=project, B=title, C=code, D=wage")
        
        # Parse data rows (starting after header row)
        for row_num in range(header_row + 1, ws.max_row + 1):
            try:
                project = ws.cell(row=row_num, column=project_col).value if project_col else None
                title = ws.cell(row=row_num, column=title_col).value
                code = ws.cell(row=row_num, column=code_col).value
                wage = ws.cell(row=row_num, column=wage_col).value
                
                if not title or not code:
                    continue
                
                # Normalize the title for matching
                normalized_title = normalize_service_item(str(title))
                
                # Parse wage (handle both numeric and string formats)
                wage_float = 16.0  # Default
                if wage:
                    if isinstance(wage, (int, float)):
                        wage_float = float(wage)
                    else:
                        # Try to extract number from string like "$18/hr"
                        wage_match = re.search(r'[\d.]+', str(wage))
                        if wage_match:
                            wage_float = float(wage_match.group())
                
                entry = {
                    'soc_code': str(code).strip(),
                    'hourly_wage': wage_float
                }
                
                # Determine which bucket to store in
                if project and str(project).strip():
                    # Project-specific entry
                    project_key = str(project).strip().lower()
                    if project_key not in mappings:
                        mappings[project_key] = {}
                    mappings[project_key][normalized_title] = entry
                    
                    # Also add code as key for this project
                    code_str = str(code).strip()
                    mappings[project_key][code_str] = entry
                else:
                    # Global entry (no project specified)
                    mappings['_global'][normalized_title] = entry
                    
                    # Also add the SOC code as a key for direct lookups
                    code_str = str(code).strip()
                    mappings['_global'][code_str] = entry
                
                # Also add variations of the title for better matching
                simple_title = re.sub(r'[^a-z0-9\s]', '', normalized_title)
                if simple_title:
                    if project and str(project).strip():
                        project_key = str(project).strip().lower()
                        mappings[project_key][simple_title] = entry
                    else:
                        mappings['_global'][simple_title] = entry
                    
                logger.debug(f"Parsed cheat sheet entry: {project or 'GLOBAL'} | {title} -> {code} @ ${wage_float}/hr")
                
            except Exception as e:
                logger.warning(f"Error parsing cheat sheet row {row_num}: {e}")
                continue
        
        wb.close()
        
        total_entries = sum(len(v) for v in mappings.values())
        project_count = len([k for k in mappings.keys() if k != '_global'])
        logger.info(f"Parsed {total_entries} mappings from cheat sheet ({project_count} project-specific, {len(mappings.get('_global', {}))} global)")
        
    except Exception as e:
        logger.error(f"Error parsing cheat sheet: {e}")
    
    return mappings

def get_soc_code(service_item: str, custom_mappings: Optional[Dict] = None, project_name: Optional[str] = None) -> str:
    """Get SOC code from service item, with optional project-specific lookup."""
    normalized = normalize_service_item(service_item)
    
    # Check custom mappings first
    if custom_mappings:
        # Try project-specific mapping first
        if project_name:
            project_key = project_name.strip().lower()
            if project_key in custom_mappings:
                project_mappings = custom_mappings[project_key]
                if normalized in project_mappings:
                    return project_mappings[normalized]['soc_code']
                # Partial match in project mappings
                for key, data in project_mappings.items():
                    if key in normalized or normalized in key:
                        return data['soc_code']
        
        # Fall back to global mappings
        global_mappings = custom_mappings.get('_global', {})
        if normalized in global_mappings:
            return global_mappings[normalized]['soc_code']
        # Partial match in global mappings
        for key, data in global_mappings.items():
            if isinstance(data, dict) and (key in normalized or normalized in key):
                return data['soc_code']
    
    # Direct match in default
    if normalized in SERVICE_ITEM_TO_SOC:
        return SERVICE_ITEM_TO_SOC[normalized]
    
    # Partial match in default
    for key, code in SERVICE_ITEM_TO_SOC.items():
        if key in normalized or normalized in key:
            return code
    
    # Default fallback
    return "47-3019"  # Construction Trade Helpers as default

def get_hourly_wage(soc_code: str, custom_mappings: Optional[Dict] = None, project_name: Optional[str] = None, service_item: Optional[str] = None) -> float:
    """Get hourly wage for a SOC code, with optional project-specific lookup."""
    # Extract just the code without "SOC " prefix
    code = soc_code.replace("SOC ", "").strip()
    normalized_service = normalize_service_item(service_item) if service_item else None
    
    # Check custom mappings first
    if custom_mappings:
        # Try project-specific mapping first
        if project_name:
            project_key = project_name.strip().lower()
            if project_key in custom_mappings:
                project_mappings = custom_mappings[project_key]
                # Try service item match first (more specific)
                if normalized_service and normalized_service in project_mappings:
                    return project_mappings[normalized_service]['hourly_wage']
                # Try SOC code match
                if code in project_mappings:
                    return project_mappings[code]['hourly_wage']
                # Check all entries for matching SOC code
                for key, data in project_mappings.items():
                    if isinstance(data, dict) and data.get('soc_code') == code:
                        return data['hourly_wage']
        
        # Fall back to global mappings
        global_mappings = custom_mappings.get('_global', {})
        if normalized_service and normalized_service in global_mappings:
            return global_mappings[normalized_service]['hourly_wage']
        if code in global_mappings:
            return global_mappings[code]['hourly_wage']
        # Check all global entries for matching SOC code
        for key, data in global_mappings.items():
            if isinstance(data, dict) and data.get('soc_code') == code:
                return data['hourly_wage']
    
    return SOC_TO_HOURLY_WAGE.get(code, 16)  # Default to $16 if not found

def round_hours(hours: float) -> int:
    """Round hours: 0.5+ rounds up, 0.4 and below rounds down."""
    if hours - int(hours) >= 0.5:
        return int(hours) + 1
    return int(hours)

def parse_timesheet(file_path: Path) -> Dict[str, Any]:
    """Parse QuickBooks or contractor timesheet and extract relevant data."""
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.active
    
    # Get headers from first row
    headers = []
    for cell in ws[1]:
        headers.append(str(cell.value).lower().strip() if cell.value else "")
    
    # Find column indices - support both QuickBooks and contractor formats
    col_map = {}
    for i, h in enumerate(headers):
        if h == 'payroll_id':
            col_map['payroll_id'] = i
        elif h == 'fname':
            col_map['fname'] = i
        elif h == 'lname':
            col_map['lname'] = i
        elif h == 'local_date':
            col_map['date'] = i
        elif h == 'hours':  # Exact match to avoid "sum of hours"
            col_map['hours'] = i
        elif h == 'jobcode_1':
            col_map['jobcode_1'] = i
        elif h == 'jobcode_2':
            col_map['jobcode_2'] = i
        elif h == 'service item':
            col_map['service_item'] = i
        elif h == 'local_day':
            col_map['day'] = i
    
    logger.info(f"Column mapping: {col_map}")
    
    # Parse rows
    entries = []
    warnings = []
    excluded_count = 0
    
    for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        try:
            # Skip if no data
            if not row or not any(row):
                continue
            
            # Extract values - use column map with fallbacks for different formats
            payroll_id = str(row[col_map.get('payroll_id', 0)] or "").strip() if 'payroll_id' in col_map else ""
            fname = str(row[col_map.get('fname', 1 if 'payroll_id' in col_map else 2)] or "").strip()
            lname = str(row[col_map.get('lname', 2 if 'payroll_id' in col_map else 3)] or "").strip()
            date_val = row[col_map.get('date', 4 if 'payroll_id' in col_map else 6)]
            hours = row[col_map.get('hours', 8 if 'payroll_id' in col_map else 11)]
            jobcode_1 = str(row[col_map.get('jobcode_1', 9 if 'payroll_id' in col_map else 12)] or "").strip()
            jobcode_2 = str(row[col_map.get('jobcode_2', 10 if 'payroll_id' in col_map else 13)] or "").strip()
            service_item = str(row[col_map.get('service_item', 11 if 'payroll_id' in col_map else 17)] or "").strip()
            day = str(row[col_map.get('day', 5 if 'payroll_id' in col_map else 7)] or "").strip()
            
            # Skip if missing essential data
            if not fname or not lname:
                continue
            
            # Check if excluded
            if jobcode_1.lower() in EXCLUDED_JOBCODES:
                excluded_count += 1
                continue
            
            # Parse hours - handle different formats
            try:
                if isinstance(hours, time):
                    # Time object like datetime.time(4, 52) -> convert to decimal hours
                    hours_float = hours.hour + hours.minute / 60 + hours.second / 3600
                elif isinstance(hours, timedelta):
                    # Timedelta object -> convert to hours
                    hours_float = hours.total_seconds() / 3600
                elif isinstance(hours, str) and ':' in str(hours):
                    # String like "04:52:00" -> parse as time
                    parts = str(hours).split(':')
                    hours_float = int(parts[0]) + int(parts[1]) / 60
                    if len(parts) > 2:
                        hours_float += int(parts[2]) / 3600
                else:
                    hours_float = float(hours) if hours else 0
            except (ValueError, TypeError):
                hours_float = 0
            
            if hours_float <= 0:
                continue
            
            # Parse date
            if isinstance(date_val, datetime):
                date_obj = date_val
            elif date_val:
                try:
                    date_obj = datetime.strptime(str(date_val), "%Y-%m-%d")
                except:
                    continue
            else:
                continue
            
            entries.append({
                'payroll_id': payroll_id,
                'fname': fname,
                'lname': lname,
                'date': date_obj,
                'day': day,
                'hours': hours_float,
                'project': jobcode_1,
                'job_address': jobcode_2,
                'service_item': service_item
            })
            
        except Exception as e:
            logger.warning(f"Error parsing row {row_num}: {e}")
            continue
    
    if excluded_count > 0:
        warnings.append(f"Excluded {excluded_count} rows (Lunch break/PTO/Holiday)")
    
    wb.close()
    return {'entries': entries, 'warnings': warnings}

def merge_timesheet_entries(all_entries: List[List[Dict]]) -> List[Dict]:
    """Merge entries from multiple timesheet files."""
    merged = []
    for entries in all_entries:
        merged.extend(entries)
    return merged

def group_by_project(entries: List[Dict]) -> Dict[str, List[Dict]]:
    """Group entries by project (jobcode_1 + jobcode_2)."""
    projects = defaultdict(list)
    for entry in entries:
        # Use job_address (jobcode_2) as primary project identifier if available
        project_key = entry['job_address'] if entry['job_address'] else entry['project']
        if project_key:
            projects[project_key].append(entry)
    return dict(projects)

def calculate_week_ending(entries: List[Dict]) -> datetime:
    """Calculate week ending date (Saturday) from entries."""
    if not entries:
        return datetime.now()
    
    # Find the latest date
    max_date = max(e['date'] for e in entries)
    
    # Calculate week ending (Saturday)
    # Python weekday(): Monday=0, Sunday=6
    days_until_saturday = (5 - max_date.weekday()) % 7
    if days_until_saturday == 0 and max_date.weekday() != 5:
        days_until_saturday = 7
    week_ending = max_date + timedelta(days=days_until_saturday)
    
    return week_ending

def get_week_dates(week_ending: datetime) -> Dict[str, str]:
    """Get dates for each day of the week ending on the given Saturday.
    Returns just the day number (e.g., '3' not '03/03')."""
    # Week ending is Saturday, so calculate dates for Fri, Sat, Sun, Mon, Tue, Wed, Thu
    # WH-347 shows: F, S, S, M, T, W, T (Fri, Sat, Sun, Mon, Tue, Wed, Thu)
    dates = {}
    # Saturday is week_ending, work backwards
    sat = week_ending
    fri_prev = sat - timedelta(days=8)  # Previous Friday
    sat_prev = sat - timedelta(days=7)  # Previous Saturday
    sun = sat - timedelta(days=6)
    mon = sat - timedelta(days=5)
    tue = sat - timedelta(days=4)
    wed = sat - timedelta(days=3)
    thu = sat - timedelta(days=2)
    
    # Return just the day number (no leading zero)
    dates['Fri'] = str(fri_prev.day)
    dates['Sat'] = str(sat_prev.day)
    dates['Sun'] = str(sun.day)
    dates['Mon'] = str(mon.day)
    dates['Tue'] = str(tue.day)
    dates['Wed'] = str(wed.day)
    dates['Thu'] = str(thu.day)
    
    return dates

def generate_worker_id(first_name: str, last_name: str) -> str:
    """Generate worker ID as FirstInitialLastName (e.g., JDoe for John Doe)."""
    first_initial = first_name[0].upper() if first_name else ""
    last_clean = last_name.strip().replace(" ", "")
    return f"{first_initial}{last_clean}"

def process_project_data(project_name: str, entries: List[Dict], week_ending: datetime, custom_mappings: Optional[Dict] = None) -> Dict[str, Any]:
    """Process entries for a single project."""
    # Group by worker
    workers = defaultdict(lambda: {
        'hours_by_day': defaultdict(float),
        'hours_by_date': {},  # Store date for day display
        'service_items': defaultdict(float),
        'total_hours': 0,
        'fname': '',
        'lname': '',
        'payroll_id': ''
    })
    
    for entry in entries:
        worker_key = f"{entry['lname']}, {entry['fname']}"
        day_of_week = entry['date'].strftime('%a')  # Mon, Tue, etc.
        
        workers[worker_key]['hours_by_day'][day_of_week] += entry['hours']
        workers[worker_key]['hours_by_date'][day_of_week] = entry['date']
        workers[worker_key]['total_hours'] += entry['hours']
        workers[worker_key]['fname'] = entry['fname']
        workers[worker_key]['lname'] = entry['lname']
        workers[worker_key]['payroll_id'] = entry.get('payroll_id', '')
        
        if entry['service_item']:
            workers[worker_key]['service_items'][entry['service_item']] += entry['hours']
    
    # Determine classification for each worker (service item with most hours)
    worker_list = []
    for worker_name, data in workers.items():
        # Get classification from service item with most hours
        if data['service_items']:
            primary_service = max(data['service_items'].items(), key=lambda x: x[1])[0]
            soc_code = get_soc_code(primary_service, custom_mappings, project_name)
        else:
            primary_service = "General Labor"
            soc_code = "47-3019"
        
        # Get hourly wage with project-specific lookup
        hourly_wage = get_hourly_wage(soc_code, custom_mappings, project_name, primary_service)
        # Use payroll_id as worker_id if available, otherwise empty
        worker_id = data['payroll_id'] if data['payroll_id'] else ""
        
        # Round hours for each day (0.5+ rounds up)
        rounded_hours_by_day = {}
        for day, hours in data['hours_by_day'].items():
            rounded_hours_by_day[day] = round_hours(hours)
        
        worker_list.append({
            'name': worker_name,
            'fname': data['fname'],
            'lname': data['lname'],
            'payroll_id': data['payroll_id'],
            'worker_id': worker_id,
            'classification': f"SOC {soc_code}",
            'soc_code': soc_code,
            'hourly_wage': hourly_wage,
            'service_item': primary_service,
            'hours_by_day': rounded_hours_by_day,
            'hours_by_date': data['hours_by_date'],
            'total_hours': sum(rounded_hours_by_day.values())  # Sum of rounded hours
        })
    
    # Sort workers by last name
    worker_list.sort(key=lambda x: x['name'])
    
    # Get dates for the work week (day number only)
    week_dates = get_week_dates(week_ending)
    
    return {
        'project_name': project_name,
        'workers': worker_list,
        'week_ending': week_ending.strftime('%m/%d/%Y'),
        'week_dates': week_dates,
        'total_hours': sum(w['total_hours'] for w in worker_list)
    }

def fill_wh347_template(template_path: Path, project_data: Dict, output_path: Path, 
                        config: Optional[Dict] = None, worker_total_wages: Optional[Dict] = None) -> List[str]:
    """Fill WH-347 template with project data.
    
    Args:
        template_path: Path to WH-347 template
        project_data: Project-specific data (workers, hours, etc.)
        output_path: Output file path
        config: Optional config with project_no, contractor_name, etc.
        worker_total_wages: Dict of worker_name -> total wages across all projects (for 7B, 9)
    """
    warnings = []
    config = config or {}
    worker_total_wages = worker_total_wages or {}
    
    # Copy template to output
    shutil.copy(template_path, output_path)
    
    wb = openpyxl.load_workbook(output_path)
    ws = wb.active
    
    # Build a lookup for merged cell ranges
    merged_cell_map = {}  # Maps any cell in a merged range to the top-left cell
    for merged_range in ws.merged_cells.ranges:
        top_left = merged_range.start_cell.coordinate
        for row in range(merged_range.min_row, merged_range.max_row + 1):
            for col in range(merged_range.min_col, merged_range.max_col + 1):
                cell_coord = f"{get_column_letter(col)}{row}"
                merged_cell_map[cell_coord] = top_left
    
    def safe_write(cell_ref: str, value):
        """Safely write to a cell, handling merged cells by writing to top-left."""
        try:
            # If cell is in a merged range, write to the top-left cell instead
            target_cell = merged_cell_map.get(cell_ref, cell_ref)
            ws[target_cell] = value
        except Exception as e:
            logger.warning(f"Could not write to {cell_ref} (target: {merged_cell_map.get(cell_ref, cell_ref)}): {e}")
    
    # ===== PAGE 1 HEADER (Rows 3-6) =====
    # Row 4: Project Name
    safe_write('C4', project_data['project_name'])
    # Row 4: Project No / Contract No
    if config.get('project_no'):
        safe_write('K4', config['project_no'])
    # Row 4: Certified Payroll No
    if config.get('certified_payroll_no'):
        safe_write('S4', config['certified_payroll_no'])
    # Row 4: Contractor Business Name
    if config.get('contractor_name'):
        safe_write('AA4', config['contractor_name'])
    
    # Row 6: Project Location
    if config.get('project_location'):
        safe_write('C6', config['project_location'])
    # Row 6: Wage Determination No
    if config.get('wage_determination_no'):
        safe_write('K6', config['wage_determination_no'])
    # Row 6: Week Ending Date
    safe_write('S6', project_data['week_ending'])
    # Row 6: Contractor Address
    if config.get('contractor_address'):
        safe_write('AA6', config['contractor_address'])
    
    # ===== DAY COLUMNS MAPPING =====
    DAY_COLUMNS = {
        'Fri': 'S',
        'Sat': 'T',
        'Sun': 'U',
        'Mon': 'V',
        'Tue': 'W',
        'Wed': 'X',
        'Thu': 'Y'
    }
    
    # Fill in dates of work week (row 10) - just day number
    week_dates = project_data.get('week_dates', {})
    for day_abbr, col in DAY_COLUMNS.items():
        if day_abbr in week_dates:
            safe_write(f'{col}10', week_dates[day_abbr])
    
    # ===== WORKER DATA (Rows 12-27) =====
    START_ROW = 12
    MAX_WORKERS = 8
    
    workers = project_data['workers']
    
    if len(workers) > MAX_WORKERS:
        warnings.append(f"Project has {len(workers)} workers, but template supports {MAX_WORKERS}. Additional workers truncated.")
        workers = workers[:MAX_WORKERS]
    
    for idx, worker in enumerate(workers):
        st_row = START_ROW + (idx * 2)  # Straight time row
        ot_row = st_row + 1  # Overtime row
        
        # Worker entry number (column C)
        safe_write(f'C{st_row}', idx + 1)
        
        # Worker last name (column E)
        safe_write(f'E{st_row}', worker.get('lname', ''))
        
        # Worker first name (column F)
        safe_write(f'F{st_row}', worker.get('fname', ''))
        
        # Worker identifying number (column K) - use payroll_id
        safe_write(f'K{st_row}', worker.get('worker_id', ''))
        
        # Labor classification (column N)
        safe_write(f'N{st_row}', worker['classification'])
        
        # Daily hours (already rounded)
        for day_abbr, hours in worker['hours_by_day'].items():
            if day_abbr in DAY_COLUMNS:
                col = DAY_COLUMNS[day_abbr]
                safe_write(f'{col}{st_row}', hours if hours else "")
        
        # Total hours formula (column Z - 5)
        safe_write(f'Z{st_row}', f'=SUM(S{st_row}:Y{ot_row})')
        
        # Hourly wage rate (column AC - 6A)
        hourly_wage = worker.get('hourly_wage', 16)
        safe_write(f'AC{st_row}', hourly_wage)
        
        # Gross amount for THIS project (column AF - 7A)
        safe_write(f'AF{st_row}', f'=Z{st_row}*AC{st_row}')
        
        # 7B - Total wages for this employee across ALL projects
        worker_name = worker['name']
        if worker_name in worker_total_wages:
            safe_write(f'AH{st_row}', round(worker_total_wages[worker_name], 2))
        
        # 9 - Net wages (column AO - net pay to worker for all work)
        if worker_name in worker_total_wages:
            safe_write(f'AO{st_row}', round(worker_total_wages[worker_name], 2))
        
        if not worker.get('service_item'):
            warnings.append(f"Worker {worker['name']} has no service item/classification")
    
    # ===== PAGE 2 HEADER (Rows 31 and 33 - data rows below labels) =====
    # Row 31: Data for PROJECT NAME, PROJECT NO., PAYROLL NO., CONTRACTOR NAME
    safe_write('B31', project_data['project_name'])  # Project Name
    if config.get('project_no'):
        safe_write('M31', config['project_no'])  # Project No
    if config.get('certified_payroll_no'):
        safe_write('V31', config['certified_payroll_no'])  # Payroll No
    if config.get('contractor_name'):
        safe_write('AC31', config['contractor_name'])  # Contractor Name
    
    # Row 33: Data for PROJECT LOCATION, WEEK ENDING DATE, CERTIFYING OFFICIAL
    if config.get('project_location'):
        safe_write('B33', config['project_location'])  # Project Location
    safe_write('V33', project_data['week_ending'])  # Week Ending Date
    # AC33 is for Certifying Official's name - leave blank for user to fill
    
    # ===== CHECKBOXES (Rows 35-57) =====
    # Template has Webdings font for these cells. Write 'a' character which 
    # displays as a checked checkbox in Webdings font
    from openpyxl.styles import Font
    checkbox_char = 'a'  # 'a' in Webdings = checked checkbox
    checkbox_font = Font(name='Webdings', size=9)
    
    for row in [35, 36, 37, 38, 43, 57]:
        cell_ref = f'B{row}'
        target_cell = merged_cell_map.get(cell_ref, cell_ref)
        ws[target_cell] = checkbox_char
        ws[target_cell].font = checkbox_font
    
    # ===== CONTACT INFO (Row 61) =====
    # AC61:AI61 is merged for phone, AJ61:AP61 is merged for email
    if config.get('phone'):
        safe_write('AC61', config['phone'])
    if config.get('email'):
        safe_write('AJ61', config['email'])
    
    # Save
    wb.save(output_path)
    wb.close()
    
    return warnings

@api_router.get("/")
async def root():
    return {"message": "PayBridge API - WH-347 Generator"}

@api_router.get("/download-cheatsheet-template")
async def download_cheatsheet_template():
    """Download the cheat sheet template file."""
    template_path = TEMPLATE_DIR / "cheatsheet_template.xlsx"
    if not template_path.exists():
        raise HTTPException(status_code=404, detail="Cheat sheet template not found")
    return FileResponse(
        template_path, 
        filename="Davis_Bacon_Cheat_Sheet_Template.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

@api_router.get("/download-timesheet-template")
async def download_timesheet_template():
    """Download the timesheet template file."""
    template_path = TEMPLATE_DIR / "timesheet_template.xlsx"
    if not template_path.exists():
        raise HTTPException(status_code=404, detail="Timesheet template not found")
    return FileResponse(
        template_path, 
        filename="Contractor_Timesheet_Template.xlsx",
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

@api_router.post("/upload-timesheet")
async def upload_timesheet(file: UploadFile = File(...)):
    """Upload and parse a timesheet file."""
    try:
        # Save uploaded file
        file_id = str(uuid.uuid4())[:8]
        file_ext = Path(file.filename).suffix
        file_path = UPLOAD_DIR / f"timesheet_{file_id}{file_ext}"
        
        with open(file_path, "wb") as f:
            content = await file.read()
            f.write(content)
        
        # Parse timesheet
        result = parse_timesheet(file_path)
        entries = result['entries']
        warnings = result['warnings']
        
        if not entries:
            return {
                "success": False,
                "message": "No valid work entries found in timesheet",
                "warnings": warnings
            }
        
        # Group by project
        projects = group_by_project(entries)
        
        # Calculate week ending
        week_ending = calculate_week_ending(entries)
        
        # Get project summaries
        project_summaries = []
        for project_name, project_entries in projects.items():
            workers = set(f"{e['lname']}, {e['fname']}" for e in project_entries)
            total_hours = sum(e['hours'] for e in project_entries)
            project_summaries.append({
                'name': project_name,
                'worker_count': len(workers),
                'total_hours': round(total_hours, 2)
            })
        
        # Store file info for later processing
        await db.uploads.insert_one({
            'file_id': file_id,
            'filename': file.filename,
            'file_path': str(file_path),
            'upload_time': datetime.now(timezone.utc).isoformat(),
            'week_ending': week_ending.isoformat(),
            'projects': [p['name'] for p in project_summaries],
            'entry_count': len(entries)
        })
        
        return {
            "success": True,
            "message": f"Parsed {len(entries)} work entries",
            "file_id": file_id,
            "filename": file.filename,
            "week_ending": week_ending.strftime('%m/%d/%Y'),
            "projects": project_summaries,
            "warnings": warnings
        }
        
    except Exception as e:
        logger.error(f"Error uploading timesheet: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@api_router.post("/upload-timesheets")
async def upload_multiple_timesheets(files: List[UploadFile] = File(...)):
    """Upload and parse multiple timesheet files."""
    try:
        all_entries = []
        all_warnings = []
        file_ids = []
        filenames = []
        
        for file in files:
            file_id = str(uuid.uuid4())[:8]
            file_ext = Path(file.filename).suffix
            file_path = UPLOAD_DIR / f"timesheet_{file_id}{file_ext}"
            
            with open(file_path, "wb") as f:
                content = await file.read()
                f.write(content)
            
            # Parse timesheet
            result = parse_timesheet(file_path)
            entries = result['entries']
            warnings = result['warnings']
            
            all_entries.extend(entries)
            all_warnings.extend(warnings)
            file_ids.append(file_id)
            filenames.append(file.filename)
            
            # Store individual file info
            await db.uploads.insert_one({
                'file_id': file_id,
                'filename': file.filename,
                'file_path': str(file_path),
                'upload_time': datetime.now(timezone.utc).isoformat(),
                'entry_count': len(entries)
            })
        
        if not all_entries:
            return {
                "success": False,
                "message": "No valid work entries found in any timesheet",
                "warnings": all_warnings
            }
        
        # Create combined upload record
        combined_id = str(uuid.uuid4())[:8]
        
        # Group by project
        projects = group_by_project(all_entries)
        
        # Calculate week ending
        week_ending = calculate_week_ending(all_entries)
        
        # Get project summaries
        project_summaries = []
        for project_name, project_entries in projects.items():
            workers = set(f"{e['lname']}, {e['fname']}" for e in project_entries)
            total_hours = sum(e['hours'] for e in project_entries)
            project_summaries.append({
                'name': project_name,
                'worker_count': len(workers),
                'total_hours': round(total_hours, 2)
            })
        
        # Store combined record
        await db.uploads.insert_one({
            'file_id': combined_id,
            'type': 'combined',
            'source_file_ids': file_ids,
            'source_filenames': filenames,
            'upload_time': datetime.now(timezone.utc).isoformat(),
            'week_ending': week_ending.isoformat(),
            'projects': [p['name'] for p in project_summaries],
            'entry_count': len(all_entries)
        })
        
        return {
            "success": True,
            "message": f"Parsed {len(all_entries)} work entries from {len(files)} files",
            "file_id": combined_id,
            "source_files": filenames,
            "week_ending": week_ending.strftime('%m/%d/%Y'),
            "projects": project_summaries,
            "warnings": all_warnings
        }
        
    except Exception as e:
        logger.error(f"Error uploading timesheets: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@api_router.post("/upload-template")
async def upload_template(file: UploadFile = File(...)):
    """Upload WH-347 template and save as default."""
    try:
        # Save to both upload dir and as default template
        file_id = str(uuid.uuid4())[:8]
        file_ext = Path(file.filename).suffix
        file_path = UPLOAD_DIR / f"template_{file_id}{file_ext}"
        
        content = await file.read()
        
        with open(file_path, "wb") as f:
            f.write(content)
        
        # Also save as the default template
        with open(DEFAULT_TEMPLATE_PATH, "wb") as f:
            f.write(content)
        
        # Verify it's a valid Excel file
        try:
            wb = openpyxl.load_workbook(file_path)
            sheet_names = wb.sheetnames
            wb.close()
        except Exception as e:
            raise HTTPException(status_code=400, detail=f"Invalid Excel file: {e}")
        
        # Store template info
        await db.templates.insert_one({
            'file_id': file_id,
            'filename': file.filename,
            'file_path': str(file_path),
            'is_default': True,
            'upload_time': datetime.now(timezone.utc).isoformat()
        })
        
        return {
            "success": True,
            "message": "Template uploaded and saved as default",
            "file_id": file_id,
            "filename": file.filename,
            "sheets": sheet_names
        }
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Error uploading template: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@api_router.get("/template-status")
async def get_template_status():
    """Check if default template exists."""
    has_template = DEFAULT_TEMPLATE_PATH.exists()
    return {
        "has_default_template": has_template,
        "template_path": str(DEFAULT_TEMPLATE_PATH) if has_template else None
    }

@api_router.post("/upload-cheatsheet")
async def upload_cheatsheet(file: UploadFile = File(...)):
    """Upload custom cheat sheet for SOC code and wage mappings."""
    try:
        file_id = str(uuid.uuid4())[:8]
        file_ext = Path(file.filename).suffix
        file_path = CHEATSHEET_DIR / f"cheatsheet_{file_id}{file_ext}"
        
        content = await file.read()
        
        with open(file_path, "wb") as f:
            f.write(content)
        
        # Parse and validate cheat sheet
        mappings = parse_cheat_sheet(file_path)
        
        if not mappings:
            raise HTTPException(status_code=400, detail="Could not parse cheat sheet. Ensure it has columns for SOC Title, SOC Code, and Hourly Wage.")
        
        # Store cheat sheet info
        await db.cheatsheets.insert_one({
            'file_id': file_id,
            'filename': file.filename,
            'file_path': str(file_path),
            'mapping_count': len(mappings),
            'upload_time': datetime.now(timezone.utc).isoformat()
        })
        
        # Get sample mappings for preview
        sample_mappings = []
        for key, data in list(mappings.items())[:5]:
            if not key.startswith('47-') and not key.startswith('ASBE'):  # Skip SOC code keys
                sample_mappings.append({
                    'service_item': key,
                    'soc_code': data['soc_code'],
                    'hourly_wage': data['hourly_wage']
                })
        
        return {
            "success": True,
            "message": f"Cheat sheet uploaded with {len(mappings)} mappings",
            "file_id": file_id,
            "filename": file.filename,
            "mapping_count": len(mappings),
            "sample_mappings": sample_mappings
        }
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Error uploading cheat sheet: {e}")
        raise HTTPException(status_code=500, detail=str(e))

class GlobalConfig(BaseModel):
    """Global configuration applied to all forms (phone, email)."""
    phone: Optional[str] = None
    email: Optional[str] = None

class GenerateRequest(BaseModel):
    timesheet_id: str
    template_id: Optional[str] = None
    cheatsheet_id: Optional[str] = None
    global_config: Optional[GlobalConfig] = None
    project_configs: Optional[Dict[str, Dict[str, Any]]] = None
    # Legacy support for old single config format
    config: Optional[ProjectConfig] = None

@api_router.post("/generate", response_model=ProcessingResult)
async def generate_wh347(request: GenerateRequest):
    """Generate WH-347 files for all projects. Uses default template if template_id not provided."""
    try:
        timesheet_id = request.timesheet_id
        template_id = request.template_id
        cheatsheet_id = request.cheatsheet_id
        
        # Get global config (phone, email - shared across all forms)
        global_config = request.global_config.dict() if request.global_config else {}
        
        # Get per-project configs
        project_configs = request.project_configs or {}
        
        # Legacy support: if old 'config' field is provided, use it as fallback
        legacy_config = request.config.dict() if request.config else {}
        
        # Get file info from database
        timesheet_info = await db.uploads.find_one({'file_id': timesheet_id}, {'_id': 0})
        
        if not timesheet_info:
            raise HTTPException(status_code=404, detail="Timesheet not found")
        
        # Use provided template or default
        if template_id:
            template_info = await db.templates.find_one({'file_id': template_id}, {'_id': 0})
            if not template_info:
                raise HTTPException(status_code=404, detail="Template not found")
            template_path = Path(template_info['file_path'])
        else:
            # Use default template
            if not DEFAULT_TEMPLATE_PATH.exists():
                raise HTTPException(status_code=400, detail="No default template. Please upload a WH-347 template first.")
            template_path = DEFAULT_TEMPLATE_PATH
        
        # Load custom cheat sheet mappings if provided
        custom_mappings = None
        if cheatsheet_id:
            cheatsheet_info = await db.cheatsheets.find_one({'file_id': cheatsheet_id}, {'_id': 0})
            if cheatsheet_info:
                cheatsheet_path = Path(cheatsheet_info['file_path'])
                if cheatsheet_path.exists():
                    custom_mappings = parse_cheat_sheet(cheatsheet_path)
                    logger.info(f"Using custom cheat sheet with {len(custom_mappings)} mappings")
        
        # Handle combined uploads (multiple timesheet files)
        if timesheet_info.get('type') == 'combined':
            all_entries = []
            all_warnings_from_files = []
            for source_id in timesheet_info.get('source_file_ids', []):
                source_info = await db.uploads.find_one({'file_id': source_id}, {'_id': 0})
                if source_info:
                    source_path = Path(source_info['file_path'])
                    result = parse_timesheet(source_path)
                    all_entries.extend(result['entries'])
                    all_warnings_from_files.extend(result['warnings'])
            entries = all_entries
            all_warnings = all_warnings_from_files
        else:
            timesheet_path = Path(timesheet_info['file_path'])
            result = parse_timesheet(timesheet_path)
            entries = result['entries']
            all_warnings = result['warnings']
        
        if not entries:
            return ProcessingResult(
                success=False,
                message="No valid work entries found",
                warnings=all_warnings
            )
        
        # Group by project
        projects = group_by_project(entries)
        week_ending = calculate_week_ending(entries)
        
        # Calculate total wages for each worker across ALL projects (for 7B, 9)
        worker_total_wages = defaultdict(float)
        for project_name, project_entries in projects.items():
            project_data = process_project_data(project_name, project_entries, week_ending, custom_mappings)
            for worker in project_data['workers']:
                worker_name = worker['name']
                hourly_wage = worker.get('hourly_wage', 16)
                total_hours = worker.get('total_hours', 0)
                worker_total_wages[worker_name] += hourly_wage * total_hours
        
        # Generate WH-347 for each project
        output_files = []
        project_results = []
        
        for project_name, project_entries in projects.items():
            # Process project data with custom mappings if provided
            project_data = process_project_data(project_name, project_entries, week_ending, custom_mappings)
            project_results.append(project_data)
            
            # Generate safe filename
            safe_name = re.sub(r'[^\w\s-]', '', project_name).strip()
            safe_name = re.sub(r'\s+', '_', safe_name)
            week_str = week_ending.strftime('%Y%m%d')
            output_filename = f"WH347_{safe_name}_{week_str}.xlsx"
            output_path = OUTPUT_DIR / output_filename
            
            # Build config for this specific project
            # Start with per-project config, then add global config (phone, email)
            project_specific_config = project_configs.get(project_name, {})
            combined_config = {
                **legacy_config,  # Legacy fallback
                **project_specific_config,  # Per-project settings
                **global_config  # Global phone/email (overrides per-project if set)
            }
            
            # Fill template with config and total wages
            fill_warnings = fill_wh347_template(
                template_path, project_data, output_path, 
                config=combined_config, 
                worker_total_wages=dict(worker_total_wages)
            )
            all_warnings.extend(fill_warnings)
            
            output_files.append({
                'project': project_name,
                'filename': output_filename,
                'file_id': f"{safe_name}_{week_str}",
                'workers': len(project_data['workers']),
                'total_hours': project_data['total_hours']
            })
        
        # Add notice about custom cheat sheet usage
        if custom_mappings:
            all_warnings.insert(0, f"Using custom cheat sheet ({len(custom_mappings)} mappings)")
        
        # Store generation result
        gen_id = str(uuid.uuid4())[:8]
        await db.generations.insert_one({
            'gen_id': gen_id,
            'timesheet_id': timesheet_id,
            'template_id': template_id,
            'cheatsheet_id': cheatsheet_id,
            'global_config': global_config,
            'project_configs': project_configs,
            'generated_at': datetime.now(timezone.utc).isoformat(),
            'output_files': output_files,
            'warnings': all_warnings
        })
        
        return ProcessingResult(
            success=True,
            message=f"Generated {len(output_files)} WH-347 file(s)",
            projects=project_results,
            warnings=all_warnings,
            output_files=output_files,
            week_ending=week_ending.strftime('%m/%d/%Y')
        )
        
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Error generating WH-347: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@api_router.get("/download/{filename}")
async def download_file(filename: str):
    """Download generated WH-347 file."""
    file_path = OUTPUT_DIR / filename
    
    if not file_path.exists():
        raise HTTPException(status_code=404, detail="File not found")
    
    return FileResponse(
        path=file_path,
        filename=filename,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

@api_router.post("/download-all")
async def download_all_files(filenames: List[str]):
    """Download all generated WH-347 files as a ZIP."""
    try:
        # Create ZIP in memory
        zip_buffer = io.BytesIO()
        
        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
            for filename in filenames:
                file_path = OUTPUT_DIR / filename
                if file_path.exists():
                    zip_file.write(file_path, filename)
        
        zip_buffer.seek(0)
        
        # Generate ZIP filename with timestamp
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        zip_filename = f"WH347_All_Projects_{timestamp}.zip"
        
        return StreamingResponse(
            zip_buffer,
            media_type="application/zip",
            headers={
                "Content-Disposition": f"attachment; filename={zip_filename}"
            }
        )
        
    except Exception as e:
        logger.error(f"Error creating ZIP: {e}")
        raise HTTPException(status_code=500, detail=str(e))

@api_router.get("/status")
async def get_status():
    """Get system status."""
    return {
        "status": "operational",
        "upload_dir": str(UPLOAD_DIR),
        "output_dir": str(OUTPUT_DIR),
        "timestamp": datetime.now(timezone.utc).isoformat()
    }

# Include the router in the main app
app.include_router(api_router)

app.add_middleware(
    CORSMiddleware,
    allow_credentials=True,
    allow_origins=os.environ.get('CORS_ORIGINS', '*').split(','),
    allow_methods=["*"],
    allow_headers=["*"],
)

@app.on_event("shutdown")
async def shutdown_db_client():
    client.close()
