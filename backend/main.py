# main.py
import io
import zipfile
from typing import List, Dict, Any

from fastapi import FastAPI, UploadFile, File, Form
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, StreamingResponse

from .models import KeyValuePair, PredictResponse, PredictionCell, ExecuteRequest, TrainRequest
from .excel_utils import read_workbooks, find_best_cells, write_values, train_model

app = FastAPI(title="Advanced Smart Excel Data Inserter")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

@app.get("/health")
async def health() -> Dict[str, str]:
    return {"status": "ok"}

@app.post("/predict", response_model=PredictResponse)
async def predict(
    files: List[UploadFile] = File(...),
    keys: str = Form(...),  # JSON-encoded list of keys
):
    # Read files into memory and store them for later use
    in_memory_files: List[tuple[str, bytes]] = []
    for f in files:
        content = await f.read()
        in_memory_files.append((f.filename, content))

    # Parse keys
    import json
    keys_list: List[str] = json.loads(keys)

    files_meta = read_workbooks(in_memory_files)
    preds = find_best_cells(in_memory_files, keys_list)
    
    # Normalize for response model
    predictions: List[PredictionCell] = []
    for p in preds:
        predictions.append(
            PredictionCell(
                workbook_index=p["workbook_index"],
                filename=p["filename"],
                sheet_name=p["sheet_name"],
                cell=p["cell"],
                confidence=p["confidence"],
                reason=p.get("reason"),
                key=p.get("key"),  # Include key for training
                column_context=p.get("column_context", ""),
            )
        )
    
    # Store the file content in response for later use in execute
    response_data = PredictResponse(predictions=predictions, files_meta=files_meta)
    # Note: We can't directly store binary data in response, so we'll handle this differently
    return response_data

@app.post("/execute")
async def execute(
    files: List[UploadFile] = File(...),
    assignments: str = Form(...),  # JSON-encoded list of PredictionCell with extra "key"
    values: str = Form(...),  # JSON-encoded dict of key->value
    corrections: str = Form(None),  # JSON-encoded training corrections
):
    import json
    in_memory_files: List[tuple[str, bytes]] = []
    for f in files:
        content = await f.read()
        in_memory_files.append((f.filename, content))

    assignments_list: List[Dict[str, Any]] = json.loads(assignments)
    values_dict: Dict[str, str] = json.loads(values)

    # Train model with corrections if provided
    if corrections:
        corrections_list = json.loads(corrections)
        from .excel_utils import train_model
        train_model(corrections_list)

    modified_files = write_values(in_memory_files, assignments_list, values_dict)

    # Build a zip in memory
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for filename, content in modified_files:
            zf.writestr(filename, content)

    zip_buf.seek(0)
    return StreamingResponse(
        zip_buf,
        media_type="application/zip",
        headers={"Content-Disposition": "attachment; filename=modified_excels.zip"},
    )

@app.post("/train")
async def train_model_endpoint(train_request: TrainRequest):
    """Endpoint to manually train the model"""
    from .excel_utils import train_model
    result = train_model(train_request.corrections)
    return JSONResponse(content=result)

if __name__ == "__main__":
    import uvicorn
    uvicorn.run("backend.main:app", host="0.0.0.0", port=8000, reload=True)