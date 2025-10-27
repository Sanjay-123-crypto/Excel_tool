# models.py
from typing import List, Optional, Dict, Any, Union
from pydantic import BaseModel

class KeyValuePair(BaseModel):
    key: str
    value: str

class PredictionCell(BaseModel):
    workbook_index: int
    filename: str
    sheet_name: str
    cell: str
    confidence: float
    reason: Optional[str] = None
    key: Optional[str] = None
    column_context: Optional[str] = None
    tracker_type: Optional[str] = None
    is_header_match: Optional[bool] = None

class PredictResponse(BaseModel):
    predictions: List[PredictionCell]
    files_meta: List[Dict[str, Any]]

class ExecuteRequest(BaseModel):
    assignments: List[PredictionCell]
    values: Dict[str, str]
    corrections: Optional[List[Dict[str, Any]]] = None

class TrainRequest(BaseModel):
    corrections: List[Dict[str, Any]]

class TrainingCorrection(BaseModel):
    key: str
    sheet_name: str
    cell_value: str
    column_context: str
    correct: bool
    user_correction: Optional[str] = None
    tracker_type: Optional[str] = None