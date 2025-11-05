
from fastapi import FastAPI, UploadFile, File, HTTPException, Response
from .optimizer import optimise_schedule, optimise_xlsx_bytes, schedules_to_excel
from io import BytesIO
import pandas as pd

app = FastAPI(title="Water Compliance Scheduler (MVP)")

@app.get("/health")
def health():
    return {"status": "ok"}

@app.post("/optimise")
def optimise(data: dict):
    return optimise_schedule(data)

@app.post("/optimise-xlsx")
async def optimise_xlsx(file: UploadFile = File(...), start_time: str = "08:00", end_time: str = "16:00"):
    if not file.filename.lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="File must be .xlsx")
    blob = await file.read()
    return optimise_xlsx_bytes(blob, start_time, end_time)

@app.post("/optimise-xlsx-export")
async def optimise_xlsx_export(file: UploadFile = File(...), start_time: str = "08:00", end_time: str = "16:00"):
    if not file.filename.lower().endswith(".xlsx"):
        raise HTTPException(status_code=400, detail="File must be .xlsx")
    blob = await file.read()
    result = optimise_xlsx_bytes(blob, start_time, end_time)
    xlsx_bytes = schedules_to_excel(result)
    headers = {
        "Content-Disposition": 'attachment; filename="Optimised_Schedule.xlsx"'
    }
    return Response(content=xlsx_bytes,
                    media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers=headers)