import pyodbc

db_path = r"C:\Users\ivanp\OneDrive\Documents\zalupa 2526 XD\floor_installation"
conn_str = (
    r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
    rf"DBQ={db_path};"
)
conn = pyodbc.connect(conn_str)
cursor = conn.cursor()

# --- Таблиця Clients ---
cursor.execute("""
CREATE TABLE Clients (
    ClientID AUTOINCREMENT PRIMARY KEY,
    Name TEXT(100),
    Phone TEXT(20),
    Email TEXT(100),
    Address TEXT(255)
)
""")

# --- Таблиця Materials ---
cursor.execute("""
CREATE TABLE Materials (
    MaterialID AUTOINCREMENT PRIMARY KEY,
    Name TEXT(100),
    Unit TEXT(20),
    PricePerUnit DOUBLE,
    StockQty INT
)
""")

# --- Таблиця Orders ---
cursor.execute("""
CREATE TABLE Orders (
    OrderID AUTOINCREMENT PRIMARY KEY,
    ClientID INT,
    OrderDate DATETIME,
    TotalCost DOUBLE,
    Status TEXT(50),
    FOREIGN KEY (ClientID) REFERENCES Clients(ClientID)
)
""")

# --- Таблиця OrderDetails ---
cursor.execute("""
CREATE TABLE OrderDetails (
    DetailID AUTOINCREMENT PRIMARY KEY,
    OrderID INT,
    MaterialID INT,
    Quantity INT,
    Subtotal DOUBLE,
    FOREIGN KEY (OrderID) REFERENCES Orders(OrderID),
    FOREIGN KEY (MaterialID) REFERENCES Materials(MaterialID)
)
""")

# --- Таблиця Workers ---
cursor.execute("""
CREATE TABLE Workers (
    WorkerID AUTOINCREMENT PRIMARY KEY,
    Name TEXT(100),
    Phone TEXT(20),
    ExperienceYears INT,
    HourlyRate DOUBLE
)
""")

# --- Таблиця Assignments ---
cursor.execute("""
CREATE TABLE Assignments (
    AssignmentID AUTOINCREMENT PRIMARY KEY,
    OrderID INT,
    WorkerID INT,
    WorkHours DOUBLE,
    FOREIGN KEY (OrderID) REFERENCES Orders(OrderID),
    FOREIGN KEY (WorkerID) REFERENCES Workers(WorkerID)
)
""")

conn.commit()
conn.close()

print("✅ Таблиці створено успішно!")
