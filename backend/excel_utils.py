# excel_utils.py
import io
import json
import pickle
from typing import List, Dict, Any, Tuple, Optional
from openpyxl import load_workbook
from openpyxl.workbook.workbook import Workbook
from openpyxl.utils import get_column_letter, column_index_from_string
from rapidfuzz import fuzz, process
from collections import defaultdict
import os
import re
from datetime import datetime

# ML model storage
MODEL_FILE = "excel_matcher_model.pkl"
TRAINING_DATA_FILE = "training_data.json"

class ExcelMatcherModel:
    def __init__(self):
        self.pattern_weights = defaultdict(lambda: 1.0)
        self.column_context = defaultdict(lambda: defaultdict(int))
        self.sheet_patterns = defaultdict(lambda: defaultdict(int))
        self.tracker_patterns = defaultdict(lambda: defaultdict(int))
        
    def update_weights(self, training_data):
        """Update model weights based on training data"""
        for data in training_data:
            key = data['key']
            sheet = data['sheet_name']
            col_context = data.get('column_context', '')
            tracker_type = data.get('tracker_type', '')
            
            # Update pattern weights based on successful matches
            if data.get('correct', False):
                self.pattern_weights[key] += 0.1
                self.column_context[key][col_context] += 1
                self.sheet_patterns[sheet][key] += 1
                if tracker_type:
                    self.tracker_patterns[tracker_type][key] += 1
    
    def predict_confidence(self, key, cell_value, sheet_name, column_context="", tracker_type=""):
        """Predict confidence score using learned patterns"""
        base_confidence = 0.5
        
        # Apply pattern weights
        key_weight = self.pattern_weights[key]
        base_confidence *= key_weight
        
        # Apply column context matching
        if column_context in self.column_context[key]:
            context_match = self.column_context[key][column_context] / max(1, sum(self.column_context[key].values()))
            base_confidence += context_match * 0.2
        
        # Apply sheet patterns
        if key in self.sheet_patterns[sheet_name]:
            sheet_match = self.sheet_patterns[sheet_name][key] / max(1, sum(self.sheet_patterns[sheet_name].values()))
            base_confidence += sheet_match * 0.2
            
        # Apply tracker type patterns
        if tracker_type and key in self.tracker_patterns[tracker_type]:
            tracker_match = self.tracker_patterns[tracker_type][key] / max(1, sum(self.tracker_patterns[tracker_type].values()))
            base_confidence += tracker_match * 0.3
        
        return min(base_confidence, 1.0)

def load_model():
    """Load trained model from file"""
    try:
        if os.path.exists(MODEL_FILE):
            with open(MODEL_FILE, 'rb') as f:
                return pickle.load(f)
    except:
        pass
    return ExcelMatcherModel()

def save_model(model):
    """Save model to file"""
    try:
        with open(MODEL_FILE, 'wb') as f:
            pickle.dump(model, f)
    except Exception as e:
        print(f"Error saving model: {e}")

def detect_tracker_type(sheet_name, headers, sample_data):
    """Detect the type of tracker based on sheet name and headers"""
    sheet_lower = sheet_name.lower()
    headers_lower = [str(h).lower() for h in headers if h]
    
    # Check for attendance patterns
    attendance_indicators = ['date', 'day', 'present', 'absent', 'leave', 'attendance', 'check-in', 'check-out']
    if any(indicator in sheet_lower for indicator in attendance_indicators) or \
       any(any(indicator in str(h) for indicator in attendance_indicators) for h in headers_lower):
        return "attendance"
    
    # Check for leave tracker patterns
    leave_indicators = ['leave', 'vacation', 'holiday', 'sick', 'casual', 'earned', 'balance']
    if any(indicator in sheet_lower for indicator in leave_indicators) or \
       any(any(indicator in str(h) for indicator in leave_indicators) for h in headers_lower):
        return "leave"
    
    # Check for effort tracker patterns
    effort_indicators = ['hours', 'effort', 'task', 'project', 'timesheet', 'work', 'activity']
    if any(indicator in sheet_lower for indicator in effort_indicators) or \
       any(any(indicator in str(h) for indicator in effort_indicators) for h in headers_lower):
        return "effort"
    
    # Check for team information patterns
    team_indicators = ['employee', 'team', 'member', 'role', 'designation', 'department']
    if any(indicator in sheet_lower for indicator in team_indicators) or \
       any(any(indicator in str(h) for indicator in team_indicators) for h in headers_lower):
        return "team"
    
    # Check for project information patterns
    project_indicators = ['project', 'milestone', 'deliverable', 'deadline', 'status']
    if any(indicator in sheet_lower for indicator in project_indicators) or \
       any(any(indicator in str(h) for indicator in project_indicators) for h in headers_lower):
        return "project"
    
    return "general"

def find_header_row(ws):
    """Find the header row in a worksheet"""
    for row_idx in range(1, min(ws.max_row, 20)):  # Check first 20 rows
        row_data = []
        for col_idx in range(1, min(ws.max_column, 50)):  # Check first 50 columns
            cell = ws.cell(row=row_idx, column=col_idx)
            if cell.value and str(cell.value).strip():
                row_data.append(str(cell.value).strip())
        
        # If we have several non-empty cells, this might be the header row
        if len(row_data) >= 3 and not any(cell.isnumeric() for cell in row_data[:5] if cell.replace('.', '').isdigit()):
            return row_idx
    
    return 1  # Default to first row

def find_data_start_row(ws, header_row):
    """Find the row where actual data starts (after header)"""
    return header_row + 1

def get_structured_headers(ws, header_row):
    """Extract structured headers from the header row"""
    headers = []
    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=header_row, column=col_idx)
        if cell.value:
            headers.append({
                'col_idx': col_idx,
                'name': str(cell.value).strip(),
                'letter': get_column_letter(col_idx)
            })
        else:
            headers.append({
                'col_idx': col_idx,
                'name': f'Column_{col_idx}',
                'letter': get_column_letter(col_idx)
            })
    return headers

def find_best_cells(
    files: List[Tuple[str, bytes]], keys: List[str]
) -> List[Dict[str, Any]]:
    """Advanced ML-enhanced fuzzy match for tracker Excel files."""
    predictions: List[Dict[str, Any]] = []
    ml_model = load_model()
    
    for wb_index, (filename, content) in enumerate(files):
        try:
            wb: Workbook = load_workbook(io.BytesIO(content))
            for ws in wb.worksheets:
                # Detect tracker type
                header_row = find_header_row(ws)
                headers = get_structured_headers(ws, header_row)
                header_names = [h['name'] for h in headers]
                sample_data = get_sample_data(ws, header_row + 1, 5)
                
                tracker_type = detect_tracker_type(ws.title, header_names, sample_data)
                
                # Build list of label candidates from the sheet
                candidates = []
                
                # Scan header row and first data rows more thoroughly
                for row_idx in range(header_row, min(ws.max_row, header_row + 100)):  # Scan more rows
                    for col_idx in range(1, min(ws.max_column, 100)):  # Scan more columns
                        cell = ws.cell(row=row_idx, column=col_idx)
                        text = str(cell.value).strip() if cell.value is not None else ""
                        if not text or len(text) < 2:
                            continue
                            
                        col_context = get_column_context(ws, col_idx, row_idx)
                        candidates.append({
                            "coord": cell.coordinate,
                            "text": text,
                            "col_context": col_context,
                            "row": row_idx,
                            "col": col_idx,
                            "sheet": ws.title,
                            "is_header": (row_idx == header_row),
                            "tracker_type": tracker_type
                        })

                # Skip if no candidates found in this sheet
                if not candidates:
                    continue

                for key in keys:
                    if not key:
                        continue
                        
                    # Phase 1: Enhanced matching for tracker data
                    text_matches = []
                    for cand in candidates:
                        # Exact match in headers (highest priority)
                        if cand["is_header"] and cand["text"].lower() == key.lower():
                            text_matches.append((cand, 1.0))
                            continue
                            
                        # Fuzzy match with higher weight for headers
                        ratio = fuzz.WRatio(key, cand["text"])
                        adjusted_ratio = ratio
                        if cand["is_header"]:
                            adjusted_ratio = min(ratio * 1.2, 100)  # Boost header matches
                        
                        if adjusted_ratio > 60:  # Reasonable threshold
                            text_matches.append((cand, adjusted_ratio/100.0))
                    
                    # Skip if no matches found for this key
                    if not text_matches:
                        continue
                    
                    # Phase 2: Apply ML confidence adjustment with tracker context
                    for cand, base_confidence in text_matches:
                        ml_confidence = ml_model.predict_confidence(
                            key, cand["text"], cand["sheet"], 
                            cand["col_context"], cand["tracker_type"]
                        )
                        
                        # Combine fuzzy match with ML confidence
                        final_confidence = (base_confidence * 0.6) + (ml_confidence * 0.4)
                        
                        # If it's a header match, suggest data cell below
                        target_cell = cand["coord"]
                        reason = f"ML-enhanced match for '{key}' -> '{cand['text']}'"
                        
                        if cand["is_header"]:
                            # For header matches, suggest the cell below for data entry
                            data_row = cand["row"] + 1
                            target_cell = f"{get_column_letter(cand['col'])}{data_row}"
                            reason = f"Header match for '{key}' -> '{cand['text']}', suggesting data cell below"
                            final_confidence = min(final_confidence + 0.1, 1.0)  # Boost confidence for header matches
                        
                        predictions.append(
                            {
                                "workbook_index": wb_index,
                                "filename": filename,
                                "sheet_name": cand["sheet"],
                                "cell": target_cell,
                                "confidence": final_confidence,
                                "reason": reason,
                                "key": key,
                                "column_context": cand["col_context"],
                                "row": cand["row"],
                                "col": cand["col"],
                                "tracker_type": cand["tracker_type"],
                                "is_header_match": cand["is_header"]
                            }
                        )
                        
            wb.close()
        except Exception as e:
            print(f"Error processing workbook {filename}: {e}")
            
    # Sort by confidence and limit duplicates
    predictions.sort(key=lambda x: x["confidence"], reverse=True)
    seen = set()
    filtered_predictions = []
    
    for pred in predictions:
        key = (pred["workbook_index"], pred["sheet_name"], pred["key"])
        if key not in seen:
            seen.add(key)
            filtered_predictions.append(pred)
    
    return filtered_predictions

def write_values(
    files: List[Tuple[str, bytes]], assignments: List[Dict[str, Any]], values: Dict[str, str]
) -> List[Tuple[str, bytes]]:
    """Enhanced bulk data writer for tracker Excel files."""
    modified: List[Tuple[str, bytes]] = []

    for wb_index, (filename, content) in enumerate(files):
        wb: Workbook = load_workbook(io.BytesIO(content))
        
        # Group assignments by sheet for bulk processing
        sheet_assignments = defaultdict(list)
        for assignment in assignments:
            if assignment.get("workbook_index") == wb_index:
                sheet_assignments[assignment["sheet_name"]].append(assignment)
        
        # Process each sheet
        for sheet_name, sheet_assigns in sheet_assignments.items():
            if sheet_name not in wb.sheetnames:
                continue
                
            ws = wb[sheet_name]
            
            # Find header row and structured headers
            header_row = find_header_row(ws)
            headers = get_structured_headers(ws, header_row)
            data_start_row = find_data_start_row(ws, header_row)
            
            # Create header name to column mapping
            header_map = {h['name'].lower(): h for h in headers}
            
            # Process assignments
            for assignment in sheet_assigns:
                key = assignment.get("key")
                value = values.get(key)
                
                if value is None:
                    continue
                
                # Strategy 1: If this was a header match, find or create data row
                if assignment.get("is_header_match"):
                    col_idx = assignment.get("col")
                    if col_idx:
                        # Find first empty row in this column starting from data_start_row
                        for row_idx in range(data_start_row, ws.max_row + 2):
                            cell = ws.cell(row=row_idx, column=col_idx)
                            if cell.value is None or str(cell.value).strip() == "":
                                cell.value = value
                                break
                
                # Strategy 2: Direct cell assignment (original logic)
                else:
                    cell_ref = assignment["cell"]
                    try:
                        cell = ws[cell_ref]
                        # If it's a header cell, write to the cell below
                        if cell.row == header_row:
                            ws.cell(row=cell.row + 1, column=cell.column, value=value)
                        else:
                            cell.value = value
                    except:
                        # If cell reference is invalid, try to parse and use
                        pass
            
            # Strategy 3: Add missing keys as new columns
            assigned_keys = [a.get("key") for a in sheet_assigns]
            for key, value in values.items():
                if key not in assigned_keys:
                    # Check if key matches any header (case insensitive)
                    matching_headers = [h for h in headers if h['name'].lower() == key.lower()]
                    if matching_headers:
                        # Key exists as header, find empty cell in that column
                        col_idx = matching_headers[0]['col_idx']
                        for row_idx in range(data_start_row, ws.max_row + 2):
                            cell = ws.cell(row=row_idx, column=col_idx)
                            if cell.value is None or str(cell.value).strip() == "":
                                cell.value = value
                                break
                    else:
                        # Add as new column
                        new_col = len(headers) + 1
                        ws.cell(row=header_row, column=new_col, value=key)
                        ws.cell(row=data_start_row, column=new_col, value=value)
        
        buf = io.BytesIO()
        wb.save(buf)
        modified.append((filename, buf.getvalue()))
        wb.close()

    return modified

# Keep the existing helper functions (get_column_context, get_sample_data, etc.)
def get_column_context(ws, col_idx, row_idx):
    """Get context from column headers and nearby cells"""
    context = ""
    try:
        # Get header if available
        header_row = find_header_row(ws)
        if header_row and header_row <= ws.max_row:
            header_cell = ws.cell(row=header_row, column=col_idx)
            if header_cell.value:
                context += f"Header:{header_cell.value} "
        
        # Get left and right cell context
        for offset in [-1, 1]:
            adj_col = col_idx + offset
            if 1 <= adj_col <= ws.max_column:
                adj_cell = ws.cell(row=row_idx, column=adj_col)
                if adj_cell.value:
                    context += f"Adj:{adj_cell.value} "
                    
    except:
        pass
    return context.strip()

def get_sample_data(ws, start_row=1, max_rows=10):
    """Extract sample data from worksheet for context analysis"""
    sample_data = []
    for row in ws.iter_rows(min_row=start_row, max_row=min(ws.max_row, start_row + max_rows), 
                           max_col=min(ws.max_column, 10)):
        row_data = [str(cell.value) if cell.value is not None else "" for cell in row]
        sample_data.append(row_data)
    return sample_data

def train_model(corrections: List[Dict[str, Any]]):
    """Train the ML model with user corrections"""
    training_data = load_training_data()
    training_data.extend(corrections)
    
    ml_model = load_model()
    ml_model.update_weights(training_data)
    
    save_model(ml_model)
    save_training_data(training_data)
    
    return {"status": "success", "training_samples": len(training_data)}

def load_training_data():
    """Load training data from file"""
    try:
        if os.path.exists(TRAINING_DATA_FILE):
            with open(TRAINING_DATA_FILE, 'r') as f:
                return json.load(f)
    except:
        pass
    return []

def save_training_data(training_data):
    """Save training data to file"""
    try:
        with open(TRAINING_DATA_FILE, 'w') as f:
            json.dump(training_data, f)
    except Exception as e:
        print(f"Error saving training data: {e}")