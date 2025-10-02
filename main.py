from fastapi import FastAPI, HTTPException, Depends
from fastapi.responses import StreamingResponse
from pydantic import BaseModel
from sqlalchemy import create_engine, Column, Integer, String, Float, Boolean, DateTime, Text
from sqlalchemy.ext.declarative import declarative_base
from sqlalchemy.orm import sessionmaker, Session
from datetime import datetime, timedelta
from typing import List, Optional
import sqlite3
from fastapi.middleware.cors import CORSMiddleware
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from io import BytesIO

# Database setup
SQLALCHEMY_DATABASE_URL = "sqlite:///./loans.db"
engine = create_engine(SQLALCHEMY_DATABASE_URL, connect_args={"check_same_thread": False})
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
Base = declarative_base()

# Database Models
class Loan(Base):
    __tablename__ = "loans"
    
    id = Column(Integer, primary_key=True, index=True)
    source = Column(String, nullable=False)
    loan_type = Column(String, nullable=False)
    total_amount = Column(Float, nullable=False)
    paid_amount = Column(Float, default=0.0)
    remaining_amount = Column(Float, nullable=False)
    tenure_months = Column(Integer, nullable=False)
    monthly_payment = Column(Float, nullable=False)
    is_fully_paid = Column(Boolean, default=False)
    created_date = Column(DateTime, default=datetime.utcnow)
    next_payment_date = Column(DateTime, nullable=False)

class Payment(Base):
    __tablename__ = "payments"
    
    id = Column(Integer, primary_key=True, index=True)
    loan_id = Column(Integer, nullable=False)
    amount = Column(Float, nullable=False)
    payment_date = Column(DateTime, default=datetime.utcnow)
    notes = Column(Text, nullable=True)

# Create tables
Base.metadata.create_all(bind=engine)

# Pydantic models
class LoanCreate(BaseModel):
    source: str
    loan_type: str
    total_amount: float
    tenure_months: int
    monthly_payment: float  # Changed to manual input
    first_payment_date: Optional[str] = None  # Format: YYYY-MM-DD

class PaymentCreate(BaseModel):
    loan_id: int
    amount: float
    notes: Optional[str] = None

class LoanResponse(BaseModel):
    id: int
    source: str
    loan_type: str
    total_amount: float
    paid_amount: float
    remaining_amount: float
    tenure_months: int
    monthly_payment: float
    is_fully_paid: bool
    created_date: datetime
    next_payment_date: datetime
    
    class Config:
        from_attributes = True

class PaymentResponse(BaseModel):
    id: int
    loan_id: int
    amount: float
    payment_date: datetime
    notes: Optional[str]
    
    class Config:
        from_attributes = True

class ReminderResponse(BaseModel):
    loan_id: int
    source: str
    loan_type: str
    monthly_payment: float
    next_payment_date: datetime
    days_until_payment: int
    remaining_amount: float

# Create FastAPI app
app = FastAPI(title="Loan Management System", description="Manage your loans and payments")

# CORS configuration for React Vite development server
origins = [
    "http://localhost:5173",  # Vite default dev server
    "http://127.0.0.1:5173",  # Alternative localhost format
    "http://localhost:3000",  # Common React dev server port (backup)
    "https://loan.accountsonline.info",  # Production frontend
    "http://loan.accountsonline.info",   # HTTP version (if needed)
    "https://accountsonline.info",       # Root domain
    "http://accountsonline.info",        # HTTP version
]

# Add CORS middleware
app.add_middleware(
    CORSMiddleware,
    allow_origins=origins,           # List of allowed origins
    allow_credentials=True,          # Allow cookies/auth headers
    allow_methods=["*"],            # Allow all HTTP methods (GET, POST, PUT, DELETE, etc.)
    allow_headers=["*"],            # Allow all headers
)

# Dependency to get database session
def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()

# Helper function to calculate monthly payment (kept for reference/suggestions)
def calculate_monthly_payment(total_amount: float, tenure_months: int) -> float:
    return round(total_amount / tenure_months, 2)

# Helper function to calculate next payment date
def calculate_next_payment_date(first_payment_date: str = None) -> datetime:
    if first_payment_date:
        try:
            return datetime.strptime(first_payment_date, "%Y-%m-%d")
        except ValueError:
            pass
    
    # Default to next month from today
    today = datetime.now()
    if today.month == 12:
        return datetime(today.year + 1, 1, today.day)
    else:
        return datetime(today.year, today.month + 1, today.day)

# Excel export helper function
def create_excel_report(loans_data, payments_data):
    """Create an Excel file with formatted loan and payment data"""
    
    # Create a new workbook
    wb = Workbook()
    
    # Define colors and styles
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    fully_paid_fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
    active_fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
    overdue_fill = PatternFill(start_color="E74C3C", end_color="E74C3C", fill_type="solid")
    payment_fill = PatternFill(start_color="D5E8D4", end_color="D5E8D4", fill_type="solid")
    
    header_font = Font(color="FFFFFF", bold=True)
    bold_font = Font(bold=True)
    
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Create Loans Summary sheet
    ws_loans = wb.active
    ws_loans.title = "Loans Summary"
    
    # Loans data headers
    loan_headers = [
        "Loan ID", "Source", "Loan Type", "Total Amount", "Paid Amount", 
        "Remaining Amount", "Tenure (Months)", "Monthly Payment", "Status", 
        "Created Date", "Next Payment Date", "Progress %"
    ]
    
    # Add headers
    for col, header in enumerate(loan_headers, 1):
        cell = ws_loans.cell(row=1, column=col, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
        cell.border = border
    
    # Add loan data
    today = datetime.now()
    for row, loan in enumerate(loans_data, 2):
        progress = round((loan['paid_amount'] / loan['total_amount']) * 100, 1) if loan['total_amount'] > 0 else 0
        status = "Fully Paid" if loan['is_fully_paid'] else "Active"
        
        # Check if payment is overdue
        next_payment = datetime.fromisoformat(loan['next_payment_date'].replace('Z', '+00:00')).replace(tzinfo=None)
        is_overdue = not loan['is_fully_paid'] and next_payment < today
        
        row_data = [
            loan['id'],
            loan['source'],
            loan['loan_type'],
            loan['total_amount'],
            loan['paid_amount'],
            loan['remaining_amount'],
            loan['tenure_months'],
            loan['monthly_payment'],
            status,
            loan['created_date'][:10],  # Date only
            loan['next_payment_date'][:10] if not loan['is_fully_paid'] else "N/A",
            f"{progress}%"
        ]
        
        for col, value in enumerate(row_data, 1):
            cell = ws_loans.cell(row=row, column=col, value=value)
            cell.border = border
            
            # Apply color coding based on loan status
            if loan['is_fully_paid']:
                cell.fill = fully_paid_fill
            elif is_overdue:
                cell.fill = overdue_fill
            else:
                cell.fill = active_fill
            
            # Format currency columns
            if col in [4, 5, 6, 8]:  # Amount columns
                cell.number_format = '"$"#,##0.00'
    
    # Auto-adjust column widths
    for column in ws_loans.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 20)
        ws_loans.column_dimensions[column_letter].width = adjusted_width
    
    # Create Payments History sheet
    ws_payments = wb.create_sheet(title="Payments History")
    
    payment_headers = ["Payment ID", "Loan ID", "Source", "Loan Type", "Payment Amount", "Payment Date", "Notes"]
    
    # Add headers for payments sheet
    for col, header in enumerate(payment_headers, 1):
        cell = ws_payments.cell(row=1, column=col, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
        cell.border = border
    
    # Add payment data
    for row, payment in enumerate(payments_data, 2):
        # Find corresponding loan data
        loan_info = next((loan for loan in loans_data if loan['id'] == payment['loan_id']), {})
        
        row_data = [
            payment['id'],
            payment['loan_id'],
            loan_info.get('source', 'N/A'),
            loan_info.get('loan_type', 'N/A'),
            payment['amount'],
            payment['payment_date'][:10],  # Date only
            payment.get('notes', '') or ''
        ]
        
        for col, value in enumerate(row_data, 1):
            cell = ws_payments.cell(row=row, column=col, value=value)
            cell.fill = payment_fill
            cell.border = border
            
            # Format currency column
            if col == 5:  # Payment amount column
                cell.number_format = '"$"#,##0.00'
    
    # Auto-adjust column widths for payments sheet
    for column in ws_payments.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 25)
        ws_payments.column_dimensions[column_letter].width = adjusted_width
    
    # Create Summary Dashboard sheet
    ws_summary = wb.create_sheet(title="Dashboard")
    
    # Calculate summary statistics
    total_loans = len(loans_data)
    active_loans = len([loan for loan in loans_data if not loan['is_fully_paid']])
    completed_loans = len([loan for loan in loans_data if loan['is_fully_paid']])
    total_borrowed = sum(loan['total_amount'] for loan in loans_data)
    total_paid = sum(loan['paid_amount'] for loan in loans_data)
    total_remaining = sum(loan['remaining_amount'] for loan in loans_data)
    
    # Dashboard data
    dashboard_data = [
        ["Metric", "Value"],
        ["Total Loans", total_loans],
        ["Active Loans", active_loans],
        ["Completed Loans", completed_loans],
        ["Total Borrowed", f"${total_borrowed:,.2f}"],
        ["Total Paid", f"${total_paid:,.2f}"],
        ["Total Remaining", f"${total_remaining:,.2f}"],
        ["Overall Progress", f"{(total_paid/total_borrowed*100):.1f}%" if total_borrowed > 0 else "0%"]
    ]
    
    # Add dashboard data
    for row, (metric, value) in enumerate(dashboard_data, 1):
        ws_summary.cell(row=row, column=1, value=metric).font = bold_font
        ws_summary.cell(row=row, column=2, value=value)
        
        if row == 1:  # Header row
            ws_summary.cell(row=row, column=1).fill = header_fill
            ws_summary.cell(row=row, column=1).font = header_font
            ws_summary.cell(row=row, column=2).fill = header_fill
            ws_summary.cell(row=row, column=2).font = header_font
    
    # Auto-adjust column widths for summary sheet
    ws_summary.column_dimensions['A'].width = 20
    ws_summary.column_dimensions['B'].width = 15
    
    return wb

# API Endpoints

@app.get("/")
def root():
    return {"message": "Loan Management System API"}

@app.post("/loans/", response_model=LoanResponse)
def create_loan(loan: LoanCreate, db: Session = Depends(get_db)):
    # Use the provided monthly_payment directly instead of calculating
    next_payment_date = calculate_next_payment_date(loan.first_payment_date)
    
    db_loan = Loan(
        source=loan.source,
        loan_type=loan.loan_type,
        total_amount=loan.total_amount,
        remaining_amount=loan.total_amount,
        tenure_months=loan.tenure_months,
        monthly_payment=loan.monthly_payment,  # Use input value
        next_payment_date=next_payment_date
    )
    
    db.add(db_loan)
    db.commit()
    db.refresh(db_loan)
    return db_loan

@app.get("/loans/", response_model=List[LoanResponse])
def get_all_loans(db: Session = Depends(get_db)):
    loans = db.query(Loan).all()
    return loans

@app.get("/loans/{loan_id}", response_model=LoanResponse)
def get_loan(loan_id: int, db: Session = Depends(get_db)):
    loan = db.query(Loan).filter(Loan.id == loan_id).first()
    if not loan:
        raise HTTPException(status_code=404, detail="Loan not found")
    return loan

@app.post("/payments/", response_model=PaymentResponse)
def make_payment(payment: PaymentCreate, db: Session = Depends(get_db)):
    # Get the loan
    loan = db.query(Loan).filter(Loan.id == payment.loan_id).first()
    if not loan:
        raise HTTPException(status_code=404, detail="Loan not found")
    
    if loan.is_fully_paid:
        raise HTTPException(status_code=400, detail="Loan is already fully paid")
    
    if payment.amount <= 0:
        raise HTTPException(status_code=400, detail="Payment amount must be positive")
    
    if payment.amount > loan.remaining_amount:
        raise HTTPException(status_code=400, detail="Payment amount exceeds remaining balance")
    
    # Create payment record
    db_payment = Payment(
        loan_id=payment.loan_id,
        amount=payment.amount,
        notes=payment.notes
    )
    
    # Update loan
    loan.paid_amount += payment.amount
    loan.remaining_amount -= payment.amount
    
    # Check if fully paid
    if loan.remaining_amount <= 0.01:  # Allow for small floating point errors
        loan.remaining_amount = 0
        loan.is_fully_paid = True
    else:
        # Update next payment date (add one month)
        current_date = loan.next_payment_date
        if current_date.month == 12:
            loan.next_payment_date = datetime(current_date.year + 1, 1, current_date.day)
        else:
            loan.next_payment_date = datetime(current_date.year, current_date.month + 1, current_date.day)
    
    db.add(db_payment)
    db.commit()
    db.refresh(db_payment)
    
    return db_payment

@app.get("/loans/{loan_id}/payments", response_model=List[PaymentResponse])
def get_loan_payments(loan_id: int, db: Session = Depends(get_db)):
    # Check if loan exists
    loan = db.query(Loan).filter(Loan.id == loan_id).first()
    if not loan:
        raise HTTPException(status_code=404, detail="Loan not found")
    
    payments = db.query(Payment).filter(Payment.loan_id == loan_id).all()
    return payments

@app.delete("/loans/{loan_id}")
def delete_loan(loan_id: int, db: Session = Depends(get_db)):
    # Get the loan
    loan = db.query(Loan).filter(Loan.id == loan_id).first()
    if not loan:
        raise HTTPException(status_code=404, detail="Loan not found")
    
    # Delete associated payments first
    db.query(Payment).filter(Payment.loan_id == loan_id).delete()
    
    # Delete the loan
    db.delete(loan)
    db.commit()
    
    return {"message": f"Loan {loan_id} and all associated payments deleted successfully"}

@app.get("/reminders/", response_model=List[ReminderResponse])
def get_payment_reminders(days_ahead: int = 30, db: Session = Depends(get_db)):
    """Get upcoming payment reminders for the next specified days"""
    today = datetime.now()
    future_date = today + timedelta(days=days_ahead)
    
    # Get loans that are not fully paid and have payments due within the specified period
    loans = db.query(Loan).filter(
        Loan.is_fully_paid == False,
        Loan.next_payment_date <= future_date
    ).all()
    
    reminders = []
    for loan in loans:
        days_until = (loan.next_payment_date - today).days
        reminder = ReminderResponse(
            loan_id=loan.id,
            source=loan.source,
            loan_type=loan.loan_type,
            monthly_payment=loan.monthly_payment,
            next_payment_date=loan.next_payment_date,
            days_until_payment=days_until,
            remaining_amount=loan.remaining_amount
        )
        reminders.append(reminder)
    
    # Sort by next payment date
    reminders.sort(key=lambda x: x.next_payment_date)
    return reminders

@app.get("/dashboard/")
def get_dashboard(db: Session = Depends(get_db)):
    """Get dashboard summary"""
    total_loans = db.query(Loan).count()
    active_loans = db.query(Loan).filter(Loan.is_fully_paid == False).count()
    completed_loans = db.query(Loan).filter(Loan.is_fully_paid == True).count()
    
    # Calculate totals
    all_loans = db.query(Loan).all()
    total_borrowed = sum(loan.total_amount for loan in all_loans)
    total_paid = sum(loan.paid_amount for loan in all_loans)
    total_remaining = sum(loan.remaining_amount for loan in all_loans)
    
    # Upcoming payments this month
    today = datetime.now()
    end_of_month = datetime(today.year, today.month + 1, 1) if today.month < 12 else datetime(today.year + 1, 1, 1)
    
    upcoming_payments = db.query(Loan).filter(
        Loan.is_fully_paid == False,
        Loan.next_payment_date < end_of_month
    ).all()
    
    monthly_payment_due = sum(loan.monthly_payment for loan in upcoming_payments)
    
    return {
        "total_loans": total_loans,
        "active_loans": active_loans,
        "completed_loans": completed_loans,
        "total_borrowed": round(total_borrowed, 2),
        "total_paid": round(total_paid, 2),
        "total_remaining": round(total_remaining, 2),
        "monthly_payment_due": round(monthly_payment_due, 2),
        "upcoming_payments_count": len(upcoming_payments)
    }

@app.get("/export/excel")
def export_to_excel(db: Session = Depends(get_db)):
    """Export all loan and payment data to Excel with color coding"""
    try:
        # Get all loans and payments data
        loans = db.query(Loan).all()
        payments = db.query(Payment).all()
        
        # Convert to dictionaries for easier handling
        loans_data = []
        for loan in loans:
            loans_data.append({
                'id': loan.id,
                'source': loan.source,
                'loan_type': loan.loan_type,
                'total_amount': loan.total_amount,
                'paid_amount': loan.paid_amount,
                'remaining_amount': loan.remaining_amount,
                'tenure_months': loan.tenure_months,
                'monthly_payment': loan.monthly_payment,
                'is_fully_paid': loan.is_fully_paid,
                'created_date': loan.created_date.isoformat(),
                'next_payment_date': loan.next_payment_date.isoformat()
            })
        
        payments_data = []
        for payment in payments:
            payments_data.append({
                'id': payment.id,
                'loan_id': payment.loan_id,
                'amount': payment.amount,
                'payment_date': payment.payment_date.isoformat(),
                'notes': payment.notes
            })
        
        # Create Excel workbook
        wb = create_excel_report(loans_data, payments_data)
        
        # Save to BytesIO buffer
        buffer = BytesIO()
        wb.save(buffer)
        buffer.seek(0)
        
        # Generate filename with current date
        filename = f"loan_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        
        # Return as streaming response
        return StreamingResponse(
            BytesIO(buffer.read()),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename={filename}"}
        )
        
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error generating Excel report: {str(e)}")

# Run the application
if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
