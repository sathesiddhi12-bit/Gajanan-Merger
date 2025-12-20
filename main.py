from fastapi import FastAPI, UploadFile, File, Form
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
import pandas as pd
import re
from io import BytesIO

app = FastAPI(title="Auto Merger API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # adjust in production
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)
# ---------- Login endpoint ----------
@app.post("/api/login")
async def login(user_id: str = Form(...), password: str = Form(...)):
    # Dummy login: accepts any non-empty credentials
    if user_id and password:
        return {"message": "Login successful"}
    return {"detail": "Invalid credentials"}

# ---------- Metadata detection ----------
def detect_date(df):
    for i in range(min(10, len(df))):
        for j in range(df.shape[1]):
            cell = str(df.iloc[i, j])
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
            m = re.search(r"FURNACE\s*(\d+)", cell)
            if m:
                return f"F{m.group(1)}"
            if cell.isdigit() and 1 <= int(cell) <= 20:
                return f"F{cell}"
    return ""

def find_header_row(df):
    for i, row in df.iterrows():
        if "TIME" in row.astype(str).str.upper().values:
            return i
    return None

# ---------- Process single file in memory ----------
def process_file(file) -> pd.DataFrame:
    df_raw = pd.read_excel(file, header=None)
    date = detect_date(df_raw)
    shift = detect_shift(df_raw)
    furnace = detect_furnace(df_raw)
    header_row = find_header_row(df_raw)
    if header_row is None:
        return None
    df = pd.read_excel(file, header=header_row)
    df.insert(0, "Date", date)
    df.insert(1, "Shift", shift)
    df.insert(2, "Furnace", furnace)
    return df

# ---------- Upload and merge endpoint ----------
@app.post("/api/upload")
async def upload_endpoint(files: list[UploadFile] = File(...)):
    merged_dfs = []
    for file in files:
        df = process_file(file.file)
        if df is not None:
            merged_dfs.append(df)

    if not merged_dfs:
        return {"detail": "No valid data to merge."}

    final_df = pd.concat(merged_dfs, ignore_index=True)
    final_df = final_df.loc[:, ~final_df.columns.str.contains("^Unnamed")]
    final_df = final_df.dropna(axis=1, how="all")

    # Write to in-memory bytes buffer
    output = BytesIO()
    final_df.to_excel(output, index=False)
    output.seek(0)

    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=Merged_Furnaces.xlsx"}
    )
