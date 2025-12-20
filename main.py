from fastapi import FastAPI, UploadFile, File, Form
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
import shutil
import os
from pathlib import Path
import pandas as pd
import re
from typing import Optional
import uuid

# ---------- SAFE EXCEL READER ----------
def read_excel(path, header=None):
    ext = path.lower().split(".")[-1]
    engine = "xlrd" if ext == "xls" else "openpyxl"
    return pd.read_excel(path, header=header, engine=engine)

# ---------- METADATA DETECTION ----------
def detect_date(df):
    # scan top 10 rows
    for i in range(min(10, len(df))):
        for j in range(df.shape[1]):
            cell = str(df.iloc[i, j])
            # look for DATE: pattern
            m = re.search(r"DATE[:\s]*([0-9]{1,2}\s+\w+,\s+\d{4})", cell, flags=re.I)
            if m:
                try:
                    return pd.to_datetime(m.group(1), dayfirst=True).strftime("%d-%m-%Y")
                except:
                    return m.group(1)
    return ""


def detect_shift(df):
    for i in range(min(4, len(df))):
        for j in range(df.shape[1]):
            text = str(df.iloc[i, j]).upper()
            m = re.search(r"\b[A-C]\b", text)
            if m:
                return m.group()
    return ""


def detect_furnace(df):
    for i in range(min(10, len(df))):
        for j in range(df.shape[1]):
            cell = str(df.iloc[i, j]).upper()
            # look for FURNACE <number>
            m = re.search(r"FURNACE\s*(\d+)", cell)
            if m:
                return f"F{m.group(1)}"
            # fallback: standalone number 1–20
            if cell.isdigit() and 1 <= int(cell) <= 20:
                return f"F{cell}"
    return ""


# ---------- HEADER ROW ----------
def find_header_row(df):
    for i, row in df.iterrows():
        if "TIME" in row.astype(str).str.upper().values:
            return i
    return None

# ---------- PROCESS SINGLE FILE ----------
def process_file(path) -> Optional[pd.DataFrame]:

    df_raw = read_excel(path, header=None)

    date = detect_date(df_raw)
    shift = detect_shift(df_raw)
    furnace = detect_furnace(df_raw)
    print(f"Detected → Date={date}, Shift={shift}, Furnace={furnace}")

    header_row = find_header_row(df_raw)
    if header_row is None:
        print(f"⚠ Header not found: {os.path.basename(path)}")
        return None

    df = read_excel(path, header=header_row)

    # Insert metadata columns
    df.insert(0, "Date", "")
    df.insert(1, "Shift", "")
    df.insert(2, "Furnace", "")

    mask = df["TIME"].notna() if "TIME" in df.columns else df.iloc[:, 3].notna()


    df.loc[mask, "Date"] = date
    df.loc[mask, "Shift"] = shift
    df.loc[mask, "Furnace"] = furnace

    return df

# ---------- MAIN MERGE FUNCTION ----------
from pathlib import Path

def merge_excels(input_folder: str, output_path: str):
    if not os.path.isdir(input_folder):
        raise ValueError("Input folder does not exist")

    excel_files = [
        os.path.join(input_folder, f)
        for f in os.listdir(input_folder)
        if f.lower().endswith((".xlsx", ".xls"))
    ]
    if not excel_files:
        raise ValueError("No Excel files found")

    merged = []
    for file in excel_files:
        print(f"Processing: {os.path.basename(file)}")
        df = process_file(file)
        if df is not None:
            merged.append(df)

    if not merged:
        raise ValueError("No valid data extracted")

    final_df = pd.concat(merged, ignore_index=True)

    # Cleanup
    final_df = final_df.loc[:, ~final_df.columns.str.contains("^Unnamed")]
    final_df = final_df.dropna(axis=1, how="all")

    # Ensure folder exists
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    # Save safely
    if output_path.suffix.lower() == ".csv":
        final_df.to_csv(output_path, index=False)
    else:
        with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
            final_df.to_excel(writer, index=False)

    print(f"\n✅ Merged file created: {output_path}")

                
# ---------- FastAPI server ----------
app = FastAPI(title="Auto Merger API")

# Allow your frontend to access the backend
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # change to your frontend domain in production
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

UPLOAD_DIR = Path("uploads")
UPLOAD_DIR.mkdir(exist_ok=True)

@app.post("/api/login")
async def login(user_id: str = Form(...), password: str = Form(...)):
    # Dummy login - always succeed for demo
    if user_id and password:
        return {"message": "Login successful"}
    return {"detail": "Invalid credentials"}

@app.post("/api/upload")
async def upload_endpoint(files: list[UploadFile] = File(...)):
    saved_files = []
    for file in files:
        file_path = UPLOAD_DIR / file.filename
        with open(file_path, "wb") as f:
            shutil.copyfileobj(file.file, f)
        saved_files.append(file_path)

    # Output path
    output_path = UPLOAD_DIR / f"Merged_{uuid.uuid4().hex}.xlsx"

    # Merge all uploaded files
    try:
        merge_excels(str(UPLOAD_DIR), str(output_path))
    except Exception as e:
        return {"detail": str(e)}

    # Return the merged file as download
    return FileResponse(path=output_path, filename="Merged_Furnaces.xlsx", media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
