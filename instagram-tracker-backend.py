from fastapi import FastAPI, HTTPException, UploadFile, File
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel
from typing import List, Dict, Any, Optional
from datetime import datetime, timedelta
import openpyxl
from openpyxl import Workbook
import os
import json
from pathlib import Path
import pandas as pd
import io

app = FastAPI(title="Instagram Split-Testing Tracker API")

# Enable CORS for GitHub Pages frontend
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # In production, replace with your GitHub Pages URL
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Data models
class AccountData(BaseModel):
    user_id: str
    password: str
    strategy: str
    account_start_date: str
    proxy_type: str
    proxy_id: str
    proxy_password: str

class UpdateData(BaseModel):
    user_id: str
    day: int
    follows: int
    likes: int
    comments: int
    time_on_app: int
    account_status: str = "Active"

class DayData(BaseModel):
    follows: int = 0
    likes: int = 0
    comments: int = 0
    time_on_app: int = 0

# Excel file path
EXCEL_PATH = Path("data/Split_Testing_Tracker.xlsx")

def ensure_excel_exists():
    """Create Excel file with proper structure if it doesn't exist"""
    if not EXCEL_PATH.exists():
        EXCEL_PATH.parent.mkdir(parents=True, exist_ok=True)
        wb = Workbook()
        ws = wb.active
        ws.title = "Data"
        
        # Set up row labels
        row_labels = [
            "User ID", "Password", "Strategy", "Account Age (Days)",
            "Date Started", "Proxy Type", "Proxy ID", "Proxy Password"
        ]
        
        for i, label in enumerate(row_labels, 1):
            ws.cell(row=i, column=1, value=label)
        
        # Add day labels (Days 1-100)
        current_row = 9
        for day in range(1, 101):
            ws.cell(row=current_row, column=1, value=f"Follows (Day {day})")
            ws.cell(row=current_row+1, column=1, value=f"Likes (Day {day})")
            ws.cell(row=current_row+2, column=1, value=f"Comments (Day {day})")
            ws.cell(row=current_row+3, column=1, value=f"Total Actions (Day {day})")
            ws.cell(row=current_row+4, column=1, value=f"Time on App (Day {day})")
            ws.cell(row=current_row+5, column=1, value=f"Account Status (Day {day})")
            current_row += 6
        
        wb.save(EXCEL_PATH)

@app.on_event("startup")
async def startup_event():
    ensure_excel_exists()

@app.get("/")
async def root():
    return {"message": "Instagram Split-Testing Tracker API", "status": "running"}

@app.get("/api/accounts")
async def get_all_accounts():
    """Get list of all account user IDs"""
    try:
        wb = openpyxl.load_workbook(EXCEL_PATH)
        ws = wb["Data"]
        
        accounts = []
        for col in range(2, ws.max_column + 1):
            user_id = ws.cell(row=1, column=col).value
            if user_id:
                accounts.append(user_id)
        
        return {"accounts": accounts}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/api/strategies")
async def get_all_strategies():
    """Get list of unique strategies"""
    try:
        wb = openpyxl.load_workbook(EXCEL_PATH)
        ws = wb["Data"]
        
        strategies = set()
        for col in range(2, ws.max_column + 1):
            strategy = ws.cell(row=3, column=col).value
            if strategy:
                strategies.add(strategy)
        
        return {"strategies": list(strategies)}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/api/user_data/{user_id}")
async def get_user_data(user_id: str):
    """Get all data for a specific user"""
    try:
        wb = openpyxl.load_workbook(EXCEL_PATH)
        ws = wb["Data"]
        
        # Find user column
        user_col = None
        for col in range(2, ws.max_column + 1):
            if ws.cell(row=1, column=col).value == user_id:
                user_col = col
                break
        
        if not user_col:
            raise HTTPException(status_code=404, detail="User not found")
        
        # Get basic info
        data = {
            "user_id": user_id,
            "password": ws.cell(row=2, column=user_col).value,
            "strategy": ws.cell(row=3, column=user_col).value,
            "account_age": ws.cell(row=4, column=user_col).value,
            "date_started": ws.cell(row=5, column=user_col).value,
            "proxy_type": ws.cell(row=6, column=user_col).value,
            "proxy_id": ws.cell(row=7, column=user_col).value,
            "proxy_password": ws.cell(row=8, column=user_col).value,
            "days_data": []
        }
        
        # Calculate current day
        if data["date_started"]:
            start_date = datetime.strptime(data["date_started"], "%Y-%m-%d")
            current_day = (datetime.now() - start_date).days + 1
            data["current_day"] = min(current_day, 100)
        else:
            data["current_day"] = 1
        
        # Get day-by-day data
        current_row = 9
        for day in range(1, 101):
            day_data = {
                "day": day,
                "follows": ws.cell(row=current_row, column=user_col).value or 0,
                "likes": ws.cell(row=current_row+1, column=user_col).value or 0,
                "comments": ws.cell(row=current_row+2, column=user_col).value or 0,
                "total_actions": ws.cell(row=current_row+3, column=user_col).value or 0,
                "time_on_app": ws.cell(row=current_row+4, column=user_col).value or 0,
                "account_status": ws.cell(row=current_row+5, column=user_col).value or "Active"
            }
            data["days_data"].append(day_data)
            current_row += 6
        
        return data
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.post("/api/update_user_data")
async def update_user_data(update_data: UpdateData):
    """Update user data for a specific day"""
    try:
        wb = openpyxl.load_workbook(EXCEL_PATH)
        ws = wb["Data"]
        
        # Find user column
        user_col = None
        for col in range(2, ws.max_column + 1):
            if ws.cell(row=1, column=col).value == update_data.user_id:
                user_col = col
                break
        
        if not user_col:
            raise HTTPException(status_code=404, detail="User not found")
        
        # Calculate row for the specific day
        day = update_data.day
        if day < 1 or day > 100:
            raise HTTPException(status_code=400, detail="Day must be between 1 and 100")
        
        base_row = 9 + (day - 1) * 6
        
        # Update values (accumulate if existing)
        current_follows = ws.cell(row=base_row, column=user_col).value or 0
        current_likes = ws.cell(row=base_row+1, column=user_col).value or 0
        current_comments = ws.cell(row=base_row+2, column=user_col).value or 0
        current_time = ws.cell(row=base_row+4, column=user_col).value or 0
        
        ws.cell(row=base_row, column=user_col, value=current_follows + update_data.follows)
        ws.cell(row=base_row+1, column=user_col, value=current_likes + update_data.likes)
        ws.cell(row=base_row+2, column=user_col, value=current_comments + update_data.comments)
        
        # Update total actions
        total = (current_follows + update_data.follows + 
                current_likes + update_data.likes + 
                current_comments + update_data.comments)
        ws.cell(row=base_row+3, column=user_col, value=total)
        
        # Update time on app
        ws.cell(row=base_row+4, column=user_col, value=current_time + update_data.time_on_app)
        
        # Update account status
        ws.cell(row=base_row+5, column=user_col, value=update_data.account_status)
        
        # Update account age
        date_started = ws.cell(row=5, column=user_col).value
        if date_started:
            start_date = datetime.strptime(date_started, "%Y-%m-%d")
            account_age = (datetime.now() - start_date).days
            ws.cell(row=4, column=user_col, value=account_age)
        
        wb.save(EXCEL_PATH)
        
        return {"success": True, "message": "Data updated successfully"}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/api/strategy_data/{strategy}")
async def get_strategy_data(strategy: str):
    """Get aggregated data for all accounts using a specific strategy"""
    try:
        wb = openpyxl.load_workbook(EXCEL_PATH)
        ws = wb["Data"]
        
        # Find all columns with this strategy
        strategy_cols = []
        for col in range(2, ws.max_column + 1):
            if ws.cell(row=3, column=col).value == strategy:
                strategy_cols.append(col)
        
        if not strategy_cols:
            raise HTTPException(status_code=404, detail="Strategy not found")
        
        # Aggregate data
        aggregated_data = {
            "strategy": strategy,
            "account_count": len(strategy_cols),
            "accounts": [],
            "daily_averages": []
        }
        
        # Get individual account data
        for col in strategy_cols:
            user_id = ws.cell(row=1, column=col).value
            aggregated_data["accounts"].append(user_id)
        
        # Calculate daily averages
        current_row = 9
        for day in range(1, 101):
            day_totals = {
                "day": day,
                "avg_follows": 0,
                "avg_likes": 0,
                "avg_comments": 0,
                "avg_total_actions": 0,
                "avg_time_on_app": 0,
                "active_accounts": 0
            }
            
            for col in strategy_cols:
                follows = ws.cell(row=current_row, column=col).value or 0
                likes = ws.cell(row=current_row+1, column=col).value or 0
                comments = ws.cell(row=current_row+2, column=col).value or 0
                total_actions = ws.cell(row=current_row+3, column=col).value or 0
                time_on_app = ws.cell(row=current_row+4, column=col).value or 0
                status = ws.cell(row=current_row+5, column=col).value
                
                day_totals["avg_follows"] += follows
                day_totals["avg_likes"] += likes
                day_totals["avg_comments"] += comments
                day_totals["avg_total_actions"] += total_actions
                day_totals["avg_time_on_app"] += time_on_app
                if status == "Active":
                    day_totals["active_accounts"] += 1
            
            # Calculate averages
            if len(strategy_cols) > 0:
                day_totals["avg_follows"] /= len(strategy_cols)
                day_totals["avg_likes"] /= len(strategy_cols)
                day_totals["avg_comments"] /= len(strategy_cols)
                day_totals["avg_total_actions"] /= len(strategy_cols)
                day_totals["avg_time_on_app"] /= len(strategy_cols)
            
            aggregated_data["daily_averages"].append(day_totals)
            current_row += 6
        
        return aggregated_data
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/api/all_data")
async def get_all_data():
    """Get all data from the Excel file"""
    try:
        wb = openpyxl.load_workbook(EXCEL_PATH)
        ws = wb["Data"]
        
        data = []
        
        # Get headers (row labels)
        headers = ["Metric"]
        for col in range(2, ws.max_column + 1):
            user_id = ws.cell(row=1, column=col).value
            if user_id:
                headers.append(user_id)
        
        data.append(headers)
        
        # Get all rows
        for row in range(1, ws.max_row + 1):
            row_data = []
            for col in range(1, ws.max_column + 1):
                value = ws.cell(row=row, column=col).value
                row_data.append(value if value is not None else "")
            if any(row_data[1:]):  # Skip empty rows
                data.append(row_data)
        
        return {"data": data}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.post("/api/add_account")
async def add_account(account_data: AccountData):
    """Add a new account to the Excel file"""
    try:
        wb = openpyxl.load_workbook(EXCEL_PATH)
        ws = wb["Data"]
        
        # Find next available column
        new_col = ws.max_column + 1
        
        # Add basic account info
        ws.cell(row=1, column=new_col, value=account_data.user_id)
        ws.cell(row=2, column=new_col, value=account_data.password)
        ws.cell(row=3, column=new_col, value=account_data.strategy)
        ws.cell(row=4, column=new_col, value=0)  # Account age starts at 0
        ws.cell(row=5, column=new_col, value=account_data.account_start_date)
        ws.cell(row=6, column=new_col, value=account_data.proxy_type)
        ws.cell(row=7, column=new_col, value=account_data.proxy_id)
        ws.cell(row=8, column=new_col, value=account_data.proxy_password)
        
        # Initialize day data with zeros
        current_row = 9
        for day in range(1, 101):
            ws.cell(row=current_row, column=new_col, value=0)  # Follows
            ws.cell(row=current_row+1, column=new_col, value=0)  # Likes
            ws.cell(row=current_row+2, column=new_col, value=0)  # Comments
            ws.cell(row=current_row+3, column=new_col, value=0)  # Total Actions
            ws.cell(row=current_row+4, column=new_col, value=0)  # Time on App
            ws.cell(row=current_row+5, column=new_col, value="Active")  # Status
            current_row += 6
        
        wb.save(EXCEL_PATH)
        
        return {"success": True, "message": f"Account {account_data.user_id} added successfully"}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.get("/api/export_csv")
async def export_csv():
    """Export Excel data as CSV"""
    try:
        wb = openpyxl.load_workbook(EXCEL_PATH)
        ws = wb["Data"]
        
        # Convert to pandas DataFrame for easy CSV export
        data = []
        for row in ws.iter_rows(values_only=True):
            data.append(row)
        
        df = pd.DataFrame(data)
        
        # Save to CSV in memory
        csv_buffer = io.StringIO()
        df.to_csv(csv_buffer, index=False, header=False)
        csv_content = csv_buffer.getvalue()
        
        # Save to temp file
        temp_path = Path("temp_export.csv")
        with open(temp_path, "w") as f:
            f.write(csv_content)
        
        return FileResponse(
            path=temp_path,
            filename="instagram_tracker_export.csv",
            media_type="text/csv"
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

@app.post("/api/compare_accounts")
async def compare_accounts(account_ids: List[str]):
    """Compare multiple accounts side by side"""
    try:
        comparison_data = []
        
        for user_id in account_ids:
            user_data = await get_user_data(user_id)
            comparison_data.append(user_data)
        
        return {"comparison": comparison_data}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)