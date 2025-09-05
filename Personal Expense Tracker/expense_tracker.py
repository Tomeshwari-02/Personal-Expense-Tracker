import streamlit as st
from datetime import datetime, timedelta
import pandas as pd
import matplotlib.pyplot as plt
import bcrypt
import os
import io
import random
import sqlite3
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils.dataframe import dataframe_to_rows

# Initialize database with proper schema
def init_db():
    conn = sqlite3.connect('expenses.db')
    c = conn.cursor()
    
    # Users table
    c.execute('''CREATE TABLE IF NOT EXISTS users (
                 id INTEGER PRIMARY KEY AUTOINCREMENT,
                 username TEXT UNIQUE NOT NULL,
                 password TEXT NOT NULL)''')
    
    # Categories table
    c.execute('''CREATE TABLE IF NOT EXISTS categories (
                 id INTEGER PRIMARY KEY AUTOINCREMENT,
                 name TEXT NOT NULL,
                 user_id INTEGER,
                 FOREIGN KEY (user_id) REFERENCES users(id))''')
    
    # Check if expenses table exists and get its schema
    c.execute('''SELECT name FROM sqlite_master 
                 WHERE type='table' AND name='expenses';''')
    table_exists = c.fetchone()
    
    if table_exists:
        # Get the current schema
        c.execute("PRAGMA table_info(expenses)")
        columns = [column[1] for column in c.fetchall()]
        
        # Check if we have the problematic 'category' column
        if 'category' in columns:
            # Rename the table to create a new one
            c.execute("ALTER TABLE expenses RENAME TO expenses_old")
            
            # Create the new expenses table with correct schema
            c.execute('''CREATE TABLE expenses (
                         id INTEGER PRIMARY KEY AUTOINCREMENT,
                         amount REAL NOT NULL,
                         category_id INTEGER,
                         date TEXT NOT NULL,
                         description TEXT,
                         user_id INTEGER,
                         FOREIGN KEY (category_id) REFERENCES categories(id),
                         FOREIGN KEY (user_id) REFERENCES users(id))''')
            
            # Migrate data from old table if needed
            c.execute('''SELECT * FROM expenses_old''')
            old_expenses = c.fetchall()
            
            for expense in old_expenses:
                # Map old columns to new schema
                # Assuming old schema: id, amount, category, date, description, user_id
                old_id, amount, category, date, description, user_id = expense
                
                # Get category_id from category name
                c.execute("SELECT id FROM categories WHERE name = ?", (category,))
                category_row = c.fetchone()
                category_id = category_row[0] if category_row else None
                
                # Insert into new table
                c.execute('''INSERT INTO expenses (amount, category_id, date, description, user_id)
                               VALUES (?, ?, ?, ?, ?)''', 
                            (amount, category_id, date, description, user_id))
            
            # Drop the old table
            c.execute("DROP TABLE expenses_old")
        else:
            # Check if we need to add missing columns
            if 'category_id' not in columns:
                c.execute("ALTER TABLE expenses ADD COLUMN category_id INTEGER")
            
            if 'user_id' not in columns:
                c.execute("ALTER TABLE expenses ADD COLUMN user_id INTEGER")
    else:
        # Create expenses table with correct schema
        c.execute('''CREATE TABLE expenses (
                     id INTEGER PRIMARY KEY AUTOINCREMENT,
                     amount REAL NOT NULL,
                     category_id INTEGER,
                     date TEXT NOT NULL,
                     description TEXT,
                     user_id INTEGER,
                     FOREIGN KEY (category_id) REFERENCES categories(id),
                     FOREIGN KEY (user_id) REFERENCES users(id))''')
    
    # Budgets table - Check if it exists and has the correct schema
    c.execute('''SELECT name FROM sqlite_master 
                 WHERE type='table' AND name='budgets';''')
    budgets_exists = c.fetchone()
    
    if budgets_exists:
        # Check if the table has the expected columns
        c.execute("PRAGMA table_info(budgets)")
        columns = [column[1] for column in c.fetchall()]
        expected_columns = {'id', 'category_id', 'limit_amount', 'user_id'}
        
        if set(columns) != expected_columns:
            # Drop the table and recreate it
            c.execute("DROP TABLE budgets")
            c.execute('''CREATE TABLE budgets (
                         id INTEGER PRIMARY KEY AUTOINCREMENT,
                         category_id INTEGER,
                         limit_amount REAL NOT NULL,
                         user_id INTEGER,
                         FOREIGN KEY (category_id) REFERENCES categories(id),
                         FOREIGN KEY (user_id) REFERENCES users(id))''')
    else:
        # Create budgets table with correct schema
        c.execute('''CREATE TABLE budgets (
                     id INTEGER PRIMARY KEY AUTOINCREMENT,
                     category_id INTEGER,
                     limit_amount REAL NOT NULL,
                     user_id INTEGER,
                     FOREIGN KEY (category_id) REFERENCES categories(id),
                     FOREIGN KEY (user_id) REFERENCES users(id))''')
    
    # Check and add missing columns to categories table
    c.execute("PRAGMA table_info(categories)")
    columns = [column[1] for column in c.fetchall()]
    
    if 'user_id' not in columns:
        c.execute("ALTER TABLE categories ADD COLUMN user_id INTEGER")
    
    # Create default categories if they don't exist
    c.execute("SELECT * FROM categories")
    if c.fetchone() is None:
        default_categories = ["Food", "Transport", "Entertainment", "Utilities", "Healthcare", "Education", "Other"]
        for category in default_categories:
            c.execute("INSERT INTO categories (name) VALUES (?)", (category,))
    
    conn.commit()
    conn.close()

# Initialize database on startup
init_db()

# Password hashing functions
def hash_password(password):
    return bcrypt.hashpw(password.encode('utf-8'), bcrypt.gensalt())

def verify_password(stored_password, provided_password):
    return bcrypt.checkpw(provided_password.encode('utf-8'), stored_password)

# Database connection
def get_db_connection():
    conn = sqlite3.connect('expenses.db')
    conn.row_factory = sqlite3.Row
    return conn

# Authentication functions
def register_user(username, password):
    try:
        hashed_password = hash_password(password)
        conn = get_db_connection()
        conn.execute("INSERT INTO users (username, password) VALUES (?, ?)", 
                    (username, hashed_password))
        conn.commit()
        conn.close()
        return True
    except sqlite3.IntegrityError:
        return False

def login_user(username, password):
    conn = get_db_connection()
    user = conn.execute("SELECT id, password FROM users WHERE username = ?", (username,)).fetchone()
    conn.close()
    if user and verify_password(user['password'], password):
        return user['id']
    return None

# Function to add dummy data
def add_dummy_data(user_id):
    conn = get_db_connection()
    
    # Add some custom categories
    custom_categories = ["Shopping", "Dining Out", "Gym", "Subscriptions"]
    for category in custom_categories:
        try:
            conn.execute("INSERT INTO categories (name, user_id) VALUES (?, ?)", (category, user_id))
        except sqlite3.IntegrityError:
            pass  # Category already exists
    
    # Get all categories for this user
    categories = conn.execute('''SELECT id, name FROM categories 
                               WHERE user_id IS NULL OR user_id = ?
                               ORDER BY user_id DESC, name''', (user_id,)).fetchall()
    
    # Add sample expenses
    expense_descriptions = {
        "Food": ["Grocery shopping", "Restaurant meal", "Coffee shop", "Snacks", "Lunch at work"],
        "Transport": ["Gas refill", "Uber ride", "Bus ticket", "Parking fee", "Car maintenance"],
        "Entertainment": ["Movie tickets", "Concert", "Streaming service", "Video game", "Book purchase"],
        "Utilities": ["Electricity bill", "Water bill", "Internet bill", "Phone bill", "Gas bill"],
        "Healthcare": ["Doctor visit", "Pharmacy", "Dental checkup", "Vitamins", "Health insurance"],
        "Education": ["Online course", "Textbooks", "School supplies", "Tutoring", "Conference fee"],
        "Other": ["Gift", "Donation", "Home repair", "Clothing", "Electronics"],
        "Shopping": ["Clothes", "Electronics", "Home goods", "Shoes", "Accessories"],
        "Dining Out": ["Restaurant", "Fast food", "Takeout", "Coffee", "Dessert"],
        "Gym": ["Monthly membership", "Personal trainer", "Protein powder", "Workout gear", "Yoga class"],
        "Subscriptions": ["Netflix", "Spotify", "Gym membership", "Magazine", "Software"]
    }
    
    # Generate expenses for the last 30 days
    for i in range(30):
        date = (datetime.now() - timedelta(days=i)).strftime("%Y-%m-%d")
        
        # Add 1-3 expenses per day
        num_expenses = random.randint(1, 3)
        for _ in range(num_expenses):
            category = random.choice(categories)
            category_name = category['name']
            category_id = category['id']
            
            # Random amount based on category
            if category_name in ["Utilities", "Healthcare"]:
                amount = round(random.uniform(50, 300), 2)
            elif category_name in ["Entertainment", "Shopping", "Education"]:
                amount = round(random.uniform(20, 150), 2)
            elif category_name == "Food":
                amount = round(random.uniform(10, 100), 2)
            elif category_name == "Transport":
                amount = round(random.uniform(5, 80), 2)
            else:
                amount = round(random.uniform(5, 50), 2)
            
            # Get a random description for this category
            description = random.choice(expense_descriptions.get(category_name, ["Miscellaneous"]))
            
            conn.execute('''INSERT INTO expenses (amount, category_id, date, description, user_id)
                           VALUES (?, ?, ?, ?, ?)''', 
                        (amount, category_id, date, description, user_id))
    
    # Set budgets for some categories
    budget_limits = {
        "Food": 5000,
        "Transport": 3000,
        "Entertainment": 2000,
        "Utilities": 4000,
        "Healthcare": 2000,
        "Education": 3000,
        "Shopping": 2500,
        "Dining Out": 2000,
        "Gym": 1500,
        "Subscriptions": 1000
    }
    
    for category_name, limit in budget_limits.items():
        # Get category ID
        category = conn.execute("SELECT id FROM categories WHERE name = ?", (category_name,)).fetchone()
        if category:
            category_id = category['id']
            
            # Check if budget already exists
            existing = conn.execute('''SELECT id FROM budgets 
                                     WHERE category_id = ? AND user_id = ?''', 
                                    (category_id, user_id)).fetchone()
            if not existing:
                conn.execute('''INSERT INTO budgets (category_id, limit_amount, user_id)
                               VALUES (?, ?, ?)''', (category_id, limit, user_id))
    
    conn.commit()
    conn.close()

# Expense functions
def add_expense(user_id, amount, category_id, description):
    conn = get_db_connection()
    date = datetime.now().strftime("%Y-%m-%d")
    conn.execute('''INSERT INTO expenses (amount, category_id, date, description, user_id)
                   VALUES (?, ?, ?, ?, ?)''', 
                (amount, category_id, date, description, user_id))
    conn.commit()
    conn.close()

def get_expenses(user_id):
    conn = get_db_connection()
    expenses = conn.execute('''SELECT e.id, e.amount, c.name, e.date, e.description 
                              FROM expenses e
                              JOIN categories c ON e.category_id = c.id
                              WHERE e.user_id = ?
                              ORDER BY e.date DESC''', (user_id,)).fetchall()
    conn.close()
    return expenses

# Category functions
def get_categories(user_id):
    conn = get_db_connection()
    categories = conn.execute('''SELECT id, name FROM categories 
                               WHERE user_id IS NULL OR user_id = ?
                               ORDER BY user_id DESC, name''', (user_id,)).fetchall()
    conn.close()
    return categories

def add_category(user_id, name):
    try:
        conn = get_db_connection()
        conn.execute("INSERT INTO categories (name, user_id) VALUES (?, ?)", 
                    (name, user_id))
        conn.commit()
        conn.close()
        return True
    except sqlite3.IntegrityError:
        return False

# Budget functions
def set_budget(user_id, category_id, limit):
    conn = get_db_connection()
    # Check if budget already exists
    budget = conn.execute('''SELECT id FROM budgets 
                           WHERE category_id = ? AND user_id = ?''', 
                          (category_id, user_id)).fetchone()
    if budget:
        conn.execute('''UPDATE budgets SET limit_amount = ? 
                       WHERE id = ?''', (limit, budget['id']))
    else:
        conn.execute('''INSERT INTO budgets (category_id, limit_amount, user_id)
                       VALUES (?, ?, ?)''', (category_id, limit, user_id))
    conn.commit()
    conn.close()

def get_budget_status(user_id):
    conn = get_db_connection()
    budget_status = conn.execute('''SELECT c.name, b.limit_amount, COALESCE(SUM(e.amount), 0) as spent
                                  FROM budgets b
                                  JOIN categories c ON b.category_id = c.id
                                  LEFT JOIN expenses e ON b.category_id = e.category_id 
                                      AND e.user_id = ? 
                                      AND e.date >= date('now', 'start of month')
                                  WHERE b.user_id = ?
                                  GROUP BY c.name, b.limit_amount''', 
                              (user_id, user_id)).fetchall()
    conn.close()
    return budget_status

# Report functions
def get_monthly_summary(user_id):
    conn = get_db_connection()
    summary = conn.execute('''SELECT c.name, SUM(e.amount) as total
                             FROM expenses e
                             JOIN categories c ON e.category_id = c.id
                             WHERE e.user_id = ? AND e.date >= date('now', 'start of month')
                             GROUP BY c.name''', (user_id,)).fetchall()
    conn.close()
    return summary

def get_yearly_summary(user_id):
    conn = get_db_connection()
    summary = conn.execute('''SELECT strftime('%Y-%m', date) as month, SUM(amount) as total
                             FROM expenses
                             WHERE user_id = ?
                             GROUP BY month
                             ORDER BY month''', (user_id,)).fetchall()
    conn.close()
    return summary

# Export functions
def export_to_csv(user_id):
    expenses = get_expenses(user_id)
    df = pd.DataFrame(expenses, columns=['ID', 'Amount', 'Category', 'Date', 'Description'])
    return df.to_csv(index=False)

def export_to_excel(user_id):
    # Create a new Excel workbook
    wb = Workbook()
    
    # Remove the default sheet
    default_sheet = wb.active
    wb.remove(default_sheet)
    
    # Expenses sheet
    expenses = get_expenses(user_id)
    expenses_df = pd.DataFrame(expenses, columns=['ID', 'Amount', 'Category', 'Date', 'Description'])
    
    expenses_ws = wb.create_sheet("Expenses")
    expenses_ws.append(['ID', 'Amount', 'Category', 'Date', 'Description'])
    
    # Style the header
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="3498db", end_color="3498db", fill_type="solid")
    
    for cell in expenses_ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
    
    # Add data
    for r in dataframe_to_rows(expenses_df, index=False, header=False):
        expenses_ws.append(r)
    
    # Monthly Summary sheet
    monthly_summary = get_monthly_summary(user_id)
    monthly_df = pd.DataFrame(monthly_summary, columns=['Category', 'Amount'])
    
    monthly_ws = wb.create_sheet("Monthly Summary")
    monthly_ws.append(['Category', 'Amount'])
    
    # Style the header
    for cell in monthly_ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
    
    # Add data
    for r in dataframe_to_rows(monthly_df, index=False, header=False):
        monthly_ws.append(r)
    
    # Budget Status sheet
    budget_status = get_budget_status(user_id)
    budget_df = pd.DataFrame(budget_status, columns=['Category', 'Budget', 'Spent'])
    budget_df['Remaining'] = budget_df['Budget'] - budget_df['Spent']
    budget_df['Status'] = budget_df['Remaining'].apply(lambda x: "On Track" if x >= 0 else "Over Budget")
    
    budget_ws = wb.create_sheet("Budget Status")
    budget_ws.append(['Category', 'Budget', 'Spent', 'Remaining', 'Status'])
    
    # Style the header
    for cell in budget_ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
    
    # Add data
    for r in dataframe_to_rows(budget_df, index=False, header=False):
        budget_ws.append(r)
    
    # Yearly Summary sheet
    yearly_summary = get_yearly_summary(user_id)
    yearly_df = pd.DataFrame(yearly_summary, columns=['Month', 'Total'])
    
    yearly_ws = wb.create_sheet("Yearly Summary")
    yearly_ws.append(['Month', 'Total'])
    
    # Style the header
    for cell in yearly_ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
    
    # Add data
    for r in dataframe_to_rows(yearly_df, index=False, header=False):
        yearly_ws.append(r)
    
    # Adjust column widths
    for sheet in wb:
        for column in sheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = (max_length + 2) * 1.2
            sheet.column_dimensions[column_letter].width = adjusted_width
    
    # Save to BytesIO
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    return output

# Set page config
st.set_page_config(
    page_title="Personal Expense Tracker",
    page_icon="💰",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for styling
st.markdown("""
<style>
    .main {
        background-color: rgba(255, 255, 255, 0.9);
        border-radius: 10px;
        padding: 20px;
        margin-bottom: 20px;
    }
    
    div[data-testid="stMetricValue"] {
        background-color: #f0f2f6;
        padding: 10px;
        border-radius: 5px;
        text-align: center;
    }
    
    .stButton > button {
        background-color: #3498db;
        color: white;
        border: none;
        border-radius: 5px;
        padding: 10px 20px;
        font-weight: bold;
        transition: background-color 0.3s;
    }
    
    .stButton > button:hover {
        background-color: #2980b9;
    }
    
    div[data-testid="stForm"] {
        background-color: #f9f9f9;
        padding: 20px;
        border-radius: 10px;
        border: 1px solid #ddd;
    }
    
    div[data-testid="stDataFrame"] {
        background-color: white;
        border-radius: 5px;
        padding: 10px;
    }
    
    div[data-testid="stFigure"] {
        background-color: white;
        border-radius: 5px;
        padding: 10px;
        margin-bottom: 20px;
    }
    
    .streamlit-tabs > div > div > div > button {
        background-color: #f0f2f6;
        border: none;
        border-radius: 5px 5px 0 0;
        padding: 10px 20px;
        font-weight: bold;
    }
    
    .streamlit-tabs > div > div > div > button:hover {
        background-color: #e0e2e6;
    }
    
    .streamlit-tabs > div > div > div > button[data-selected="true"] {
        background-color: #3498db;
        color: white;
    }
    
    div[data-testid="stExpander"] {
        background-color: #f9f9f9;
        border-radius: 5px;
        margin-bottom: 20px;
    }
    
    div[data-testid="stExpanderHeader"] {
        background-color: #3498db;
        color: white;
        padding: 10px;
        border-radius: 5px 5px 0 0;
        font-weight: bold;
    }
    
    .dummy-data-button {
        background-color: #2ecc71;
        color: white;
        border: none;
        border-radius: 5px;
        padding: 10px 20px;
        font-weight: bold;
        margin-top: 20px;
    }
    
    .export-button {
        background-color: #e74c3c;
        color: white;
        border: none;
        border-radius: 5px;
        padding: 10px 20px;
        font-weight: bold;
        margin-top: 20px;
    }
</style>
""", unsafe_allow_html=True)

# Initialize session state
if 'logged_in' not in st.session_state:
    st.session_state.logged_in = False
if 'user_id' not in st.session_state:
    st.session_state.user_id = None

# Authentication UI
if not st.session_state.logged_in:
    st.title("💰 Personal Expense Tracker")
    
    auth_tab, register_tab = st.tabs(["Login", "Register"])
    
    with auth_tab:
        st.subheader("Login to Your Account")
        username = st.text_input("Username", key="login_username")
        password = st.text_input("Password", type="password", key="login_password")
        
        if st.button("Login", use_container_width=True):
            if not username or not password:
                st.error("Please enter both username and password")
            else:
                user_id = login_user(username, password)
                if user_id:
                    st.session_state.logged_in = True
                    st.session_state.user_id = user_id
                    st.success("Login successful! Redirecting...")
                    st.rerun()
                else:
                    st.error("Invalid username or password")
    
    with register_tab:
        st.subheader("Create New Account")
        new_username = st.text_input("Username", key="reg_username")
        new_password = st.text_input("Password", type="password", key="reg_password")
        confirm_password = st.text_input("Confirm Password", type="password", key="reg_confirm_password")
        
        if st.button("Register", use_container_width=True):
            if not new_username or not new_password or not confirm_password:
                st.error("Please fill all fields")
            elif new_password != confirm_password:
                st.error("Passwords do not match")
            else:
                if register_user(new_username, new_password):
                    st.success("Registration successful! Please login.")
                else:
                    st.error("Username already exists")
else:
    # Main application
    st.title(f"💰 Personal Expense Tracker")
    
    # Logout button
    if st.sidebar.button("Logout", use_container_width=True):
        st.session_state.logged_in = False
        st.session_state.user_id = None
        st.rerun()
    
    # Navigation
    st.sidebar.title("Navigation")
    page = st.sidebar.radio("Go to", ["Dashboard", "Expenses", "Categories", "Budgets", "Reports"])
    
    user_id = st.session_state.user_id
    
    # Dashboard Page
    if page == "Dashboard":
        st.header("📊 Dashboard")
        
        # Load Sample Data button
        if st.button("Load Sample Data", key="load_dummy_data", help="This will add sample expenses, categories, and budgets for demonstration"):
            add_dummy_data(user_id)
            st.success("Sample data loaded successfully!")
            st.rerun()
        
        # Get data
        summary = get_monthly_summary(user_id)
        budget_status = get_budget_status(user_id)
        
        # Summary cards
        col1, col2, col3 = st.columns(3)
        
        total_spent = sum(item['total'] for item in summary) if summary else 0
        col1.metric("Total Spent This Month", f"₹{total_spent:.2f}")
        
        num_transactions = len(get_expenses(user_id))
        col2.metric("Total Transactions", num_transactions)
        
        num_categories = len(get_categories(user_id))
        col3.metric("Active Categories", num_categories)
        
        # Charts
        st.subheader("Spending Analysis")
        
        if summary:
            # Monthly spending by category
            categories = [item['name'] for item in summary]
            amounts = [item['total'] for item in summary]
            
            fig, ax = plt.subplots(figsize=(10, 6))
            ax.bar(categories, amounts, color='#3498db')
            ax.set_xlabel('Categories')
            ax.set_ylabel('Amount (₹)')
            ax.set_title('Monthly Spending by Category')
            plt.xticks(rotation=45)
            st.pyplot(fig)
        else:
            st.info("No expenses recorded this month. Click 'Load Sample Data' to add sample expenses.")
        
        # Budget status
        if budget_status:
            st.subheader("Budget Status")
            
            budget_data = []
            for item in budget_status:
                budget_data.append({
                    'Category': item['name'],
                    'Budget': item['limit_amount'],
                    'Spent': item['spent'],
                    'Remaining': item['limit_amount'] - item['spent']
                })
            
            df = pd.DataFrame(budget_data)
            st.dataframe(df, use_container_width=True)
            
            # Budget vs Spending chart
            fig, ax = plt.subplots(figsize=(10, 6))
            x = range(len(df))
            width = 0.35
            
            ax.bar(x, df['Budget'], width, label='Budget', color='#2ecc71')
            ax.bar([i + width for i in x], df['Spent'], width, label='Spent', color='#e74c3c')
            
            ax.set_xlabel('Categories')
            ax.set_ylabel('Amount (₹)')
            ax.set_title('Budget vs Spending')
            ax.set_xticks([i + width/2 for i in x])
            ax.set_xticklabels(df['Category'], rotation=45)
            ax.legend()
            
            st.pyplot(fig)
        else:
            st.info("No budgets set. Click 'Load Sample Data' to add sample budgets.")
    
    # Expenses Page
    elif page == "Expenses":
        st.header("💸 Expense Management")
        
        # Add expense form
        with st.expander("Add New Expense", expanded=True):
            with st.form("expense_form"):
                col1, col2 = st.columns(2)
                
                with col1:
                    amount = st.number_input("Amount (₹)", min_value=0.01, step=0.01, format="%.2f")
                    categories = get_categories(user_id)
                    category_options = [cat['name'] for cat in categories]
                    category = st.selectbox("Category", category_options)
                
                with col2:
                    description = st.text_input("Description (optional)")
                    submitted = st.form_submit_button("Add Expense")
                
                if submitted:
                    if amount <= 0:
                        st.error("Amount must be greater than 0")
                    else:
                        # Get category ID
                        cat_id = next(cat['id'] for cat in categories if cat['name'] == category)
                        add_expense(user_id, amount, cat_id, description)
                        st.success("Expense added successfully!")
                        st.rerun()
        
        # View expenses
        st.subheader("Recent Expenses")
        
        expenses = get_expenses(user_id)
        if expenses:
            df = pd.DataFrame(expenses, columns=['ID', 'Amount', 'Category', 'Date', 'Description'])
            st.dataframe(df, use_container_width=True)
        else:
            st.info("No expenses recorded yet. Go to Dashboard and click 'Load Sample Data' to add sample expenses.")
    
    # Categories Page
    elif page == "Categories":
        st.header("📂 Category Management")
        
        # Add category form
        with st.expander("Add New Category", expanded=True):
            with st.form("category_form"):
                new_category = st.text_input("Category Name")
                submitted = st.form_submit_button("Add Category")
                
                if submitted:
                    if not new_category:
                        st.error("Please enter a category name")
                    else:
                        if add_category(user_id, new_category):
                            st.success("Category added successfully!")
                            st.rerun()
                        else:
                            st.error("Category already exists")
        
        # View categories
        st.subheader("Your Categories")
        
        categories = get_categories(user_id)
        if categories:
            df = pd.DataFrame(categories, columns=['ID', 'Name'])
            st.dataframe(df, use_container_width=True)
        else:
            st.info("No categories found. Go to Dashboard and click 'Load Sample Data' to add sample categories.")
    
    # Budgets Page
    elif page == "Budgets":
        st.header("💵 Budget Management")
        
        # Set budget form
        with st.expander("Set Budget", expanded=True):
            with st.form("budget_form"):
                categories = get_categories(user_id)
                category_options = [cat['name'] for cat in categories]
                budget_category = st.selectbox("Category", category_options)
                budget_limit = st.number_input("Budget Limit (₹)", min_value=0.01, step=0.01, format="%.2f")
                submitted = st.form_submit_button("Set Budget")
                
                if submitted:
                    if budget_limit <= 0:
                        st.error("Budget limit must be greater than 0")
                    else:
                        # Get category ID
                        cat_id = next(cat['id'] for cat in categories if cat['name'] == budget_category)
                        set_budget(user_id, cat_id, budget_limit)
                        st.success("Budget set successfully!")
                        st.rerun()
        
        # View budget status
        st.subheader("Budget Status")
        
        budget_status = get_budget_status(user_id)
        if budget_status:
            budget_data = []
            for item in budget_status:
                remaining = item['limit_amount'] - item['spent']
                status = "✅ On Track" if remaining >= 0 else "⚠️ Over Budget"
                
                budget_data.append({
                    'Category': item['name'],
                    'Budget': f"₹{item['limit_amount']:.2f}",
                    'Spent': f"₹{item['spent']:.2f}",
                    'Remaining': f"₹{remaining:.2f}",
                    'Status': status
                })
            
            df = pd.DataFrame(budget_data)
            st.dataframe(df, use_container_width=True)
            
            # Visual representation
            st.subheader("Budget Overview")
            fig, ax = plt.subplots(figsize=(10, 6))
            
            # Create a horizontal bar chart
            categories = [item['name'] for item in budget_status]
            spent = [item['spent'] for item in budget_status]
            budgets = [item['limit_amount'] for item in budget_status]
            
            y_pos = range(len(categories))
            
            ax.barh(y_pos, budgets, color='#2ecc71', label='Budget')
            ax.barh(y_pos, spent, color='#e74c3c', label='Spent')
            
            ax.set_yticks(y_pos)
            ax.set_yticklabels(categories)
            ax.invert_yaxis()  # To display categories from top to bottom
            ax.set_xlabel('Amount (₹)')
            ax.set_title('Budget vs Spending')
            ax.legend()
            
            st.pyplot(fig)
        else:
            st.info("No budgets set. Go to Dashboard and click 'Load Sample Data' to add sample budgets.")
    
    # Reports Page
    elif page == "Reports":
        st.header("📈 Reports & Exports")
        
        # Export options
        st.subheader("Export Data")
        
        col1, col2 = st.columns(2)
        
        with col1:
            if st.button("Export to CSV", use_container_width=True):
                csv_data = export_to_csv(user_id)
                st.download_button(
                    label="Download CSV",
                    data=csv_data,
                    file_name=f"expenses_{datetime.now().strftime('%Y%m%d')}.csv",
                    mime="text/csv",
                    key="csv_download"
                )
        
        with col2:
            if st.button("Export to Excel", use_container_width=True):
                excel_data = export_to_excel(user_id)
                st.download_button(
                    label="Download Excel",
                    data=excel_data,
                    file_name=f"expenses_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="excel_download"
                )
        
        # Visual reports
        st.subheader("Visual Reports")
        
        # Monthly spending trend
        st.write("### Monthly Spending Trend")
        
        yearly_summary = get_yearly_summary(user_id)
        if yearly_summary:
            months = [item['month'] for item in yearly_summary]
            amounts = [item['total'] for item in yearly_summary]
            
            fig, ax = plt.subplots(figsize=(10, 6))
            ax.plot(months, amounts, marker='o', color='#3498db')
            ax.set_xlabel('Month')
            ax.set_ylabel('Amount (₹)')
            ax.set_title('Monthly Spending Trend')
            plt.xticks(rotation=45)
            st.pyplot(fig)
        else:
            st.info("No data available for spending trend. Go to Dashboard and click 'Load Sample Data' to add sample expenses.")
        
        # Category distribution
        st.write("### Category Distribution")
        
        summary = get_monthly_summary(user_id)
        if summary:
            categories = [item['name'] for item in summary]
            amounts = [item['total'] for item in summary]
            
            fig, ax = plt.subplots(figsize=(8, 8))
            ax.pie(amounts, labels=categories, autopct='%1.1f%%', startangle=90)
            ax.axis('equal')  # Equal aspect ratio ensures that pie is drawn as a circle
            st.pyplot(fig)
        else:
            st.info("No data available for category distribution. Go to Dashboard and click 'Load Sample Data' to add sample expenses.")