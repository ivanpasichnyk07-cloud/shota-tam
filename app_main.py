# app_main.py
import pyodbc
import sys
import pyodbc
import re
from PyQt6 import QtWidgets, QtCore, QtGui
from datetime import datetime
from decimal import Decimal
import dialogs

# ==================== НАЛАШТУВАННЯ ====================
DB_PATH = r"C:\Users\ivanp\OneDrive\Documents\zalupa 2526 XD\floor_installation\floor_installation.accdb"
CONN_STR = (
    r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
    rf"DBQ={DB_PATH};"
)

# Бізнес-константи
OVERHEAD_PERCENT = 15  # Накладні витрати 15%
PROFIT_MARGIN_PERCENT = 25  # Прибуток 25%

def get_connection():
    return pyodbc.connect(CONN_STR)

def fetch_all(query, params=()):
    conn = get_connection()
    cur = conn.cursor()
    cur.execute(query, params)
    rows = cur.fetchall()
    desc = [col[0] for col in cur.description] if cur.description else []
    conn.close()
    return desc, rows

def get_scalar(query, params=()):
    conn = get_connection()
    cur = conn.cursor()
    cur.execute(query, params)
    row = cur.fetchone()
    conn.close()
    return row[0] if row and len(row) > 0 else None

# ==================== ФУНКЦІЇ ВАЛІДАЦІЇ ====================

def validate_phone(text):
    """Перевіряє коректність телефонного номера."""
    # Приймає формати: +380XXXXXXXXX, 0XXXXXXXXX, XXXXXXXXXX (лише цифри, +)
    # Мінімум 7 цифр
    if not text:
        return True, "" # Порожнє поле допустиме, якщо не обов'язкове
    # Видаляємо пробіли, тире, дужки для перевірки
    cleaned_text = re.sub(r'[\s()-]', '', text)
    if not re.fullmatch(r'^\+?\d{7,15}$', cleaned_text):
        return False, "Невірний формат телефону. Використовуйте лише цифри та '+'."
    return True, ""

def validate_email(text):
    """Перевіряє коректність email."""
    if not text:
        return True, ""
    if not re.fullmatch(r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$', text):
        return False, "Невірний формат електронної пошти."
    return True, ""

def validate_positive_number(text, field_name, is_integer=False):
    """Перевіряє, чи є значення додатним числом (цілим або дробовим)."""
    text = text.replace(',', '.').strip() # Заміна коми на крапку
    if not text:
        return True, "" # Порожнє поле
    
    try:
        if is_integer:
            val = int(text)
        else:
            val = float(text)
    except ValueError:
        return False, f"Поле '{field_name}' має бути числом."

    if val < 0:
        return False, f"Значення поля '{field_name}' не може бути від'ємним."
    if val == 0 and field_name not in ["Кількість на складі", "Досвід"]: # Якщо нуль не дозволено
         return False, f"Значення поля '{field_name}' не може бути нульовим."
         
    return True, ""

# Хелпер для цілих чисел
def validate_positive_int(text, field_name):
    return validate_positive_number(text, field_name, is_integer=True)

# ==========================================================

def execute_query(query, params=()):
    """Виконує INSERT/UPDATE/DELETE запит"""
    conn = get_connection()
    cur = conn.cursor()
    cur.execute(query, params)
    conn.commit()
    conn.close()

def populate_tablewidget(table: QtWidgets.QTableWidget, query, params=()):
    desc, rows = fetch_all(query, params)
    table.clear()
    table.setColumnCount(len(desc))
    table.setRowCount(len(rows))
    table.setHorizontalHeaderLabels(desc)
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            item = QtWidgets.QTableWidgetItem("" if val is None else str(val))
            if c == 0:
                item.setTextAlignment(QtCore.Qt.AlignmentFlag.AlignCenter)
            table.setItem(r, c, item)
    table.resizeColumnsToContents()

# ==================== ВАЛІДАЦІЯ ====================
def validate_email(email):
    """Перевірка формату email"""
    if not email:
        return True  # Email необов'язковий
    pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
    return re.match(pattern, email) is not None

def validate_phone(phone):
    """Перевірка формату телефону (10-15 цифр, може містити +, -, (), пробіли)"""
    if not phone:
        return True  # Телефон необов'язковий
    # Видаляємо всі символи крім цифр
    digits = re.sub(r'[^\d]', '', phone)
    return 10 <= len(digits) <= 15

def validate_positive_number(value, field_name="Значення"):
    """Перевірка що число додатнє"""
    try:
        num = float(value)
        if num < 0:
            return False, f"{field_name} не може бути від'ємним"
        return True, ""
    except ValueError:
        return False, f"{field_name} має бути числом"

def validate_positive_int(value, field_name="Значення"):
    """Перевірка що ціле число додатнє"""
    try:
        num = int(value)
        if num < 0:
            return False, f"{field_name} не може бути від'ємним"
        return True, ""
    except ValueError:
        return False, f"{field_name} має бути цілим числом"

# ==================== БІЗНЕС-ЛОГІКА ====================
def calculate_order_total(order_id):
    """
    Розраховує повну вартість замовлення:
    1. Вартість матеріалів (сума всіх OrderDetails.Subtotal)
    2. Вартість роботи (сума годин × ставка для всіх працівників)
    3. Накладні витрати (% від суми матеріалів + роботи)
    4. Прибуток (% від суми матеріалів + роботи + накладні)
    """
    try:
        # Вартість матеріалів
        materials_cost = get_scalar(
            "SELECT SUM(Subtotal) FROM OrderDetails WHERE OrderID=?", 
            (order_id,)
        ) or 0
        
        # Вартість роботи (години × ставка)
        labor_cost_query = """
            SELECT SUM(Assignments.WorkHours * Workers.HourlyRate)
            FROM Assignments 
            INNER JOIN Workers ON Assignments.WorkerID = Workers.WorkerID
            WHERE Assignments.OrderID = ?
        """
        labor_cost = get_scalar(labor_cost_query, (order_id,)) or 0
        
        # Базова вартість
        base_cost = materials_cost + labor_cost
        
        # Накладні витрати
        overhead = base_cost * (OVERHEAD_PERCENT / 100)
        
        # Прибуток
        profit = (base_cost + overhead) * (PROFIT_MARGIN_PERCENT / 100)
        
        # Фінальна ціна
        total_cost = base_cost + overhead + profit
        
        return {
            'materials_cost': round(materials_cost, 2),
            'labor_cost': round(labor_cost, 2),
            'overhead': round(overhead, 2),
            'profit': round(profit, 2),
            'total_cost': round(total_cost, 2)
        }
    except Exception as e:
        print(f"Помилка розрахунку замовлення: {e}")
        return {
            'materials_cost': 0,
            'labor_cost': 0,
            'overhead': 0,
            'profit': 0,
            'total_cost': 0
        }

def update_order_total(order_id):
    """Оновлює загальну вартість замовлення в БД"""
    calc = calculate_order_total(order_id)
    execute_query(
        "UPDATE Orders SET TotalCost=? WHERE OrderID=?",
        (calc['total_cost'], order_id)
    )

def check_material_stock(material_id, required_qty):
    """Перевіряє чи достатньо матеріалу на складі"""
    current_stock = get_scalar(
        "SELECT StockQty FROM Materials WHERE MaterialID=?",
        (material_id,)
    ) or 0
    return current_stock >= required_qty, current_stock

def update_material_stock(material_id, quantity_change):
    """Змінює кількість матеріалу на складі (може бути додатня або від'ємна)"""
    execute_query(
        "UPDATE Materials SET StockQty = StockQty + ? WHERE MaterialID=?",
        (quantity_change, material_id)
    )

# ==================== MAIN WINDOW ====================
class MainWindow(QtWidgets.QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Система монтажу підлоги")
        self.resize(1200, 760)
        self.setFont(QtGui.QFont("Segoe UI", 10))

        central = QtWidgets.QWidget()
        self.setCentralWidget(central)
        vbox = QtWidgets.QVBoxLayout(central)

        self.tabs = QtWidgets.QTabWidget()
        vbox.addWidget(self.tabs)

        self.clients_tab = ClientsTab(self)
        self.materials_tab = MaterialsTab(self)
        self.workers_tab = WorkersTab(self)
        self.orders_tab = OrdersTab(self)
        self.orderdetails_tab = OrderDetailsTab(self)
        self.assignments_tab = AssignmentsTab(self)

        self.tabs.addTab(self.clients_tab, "🧑 Клієнти")
        self.tabs.addTab(self.materials_tab, "🧱 Матеріали")
        self.tabs.addTab(self.workers_tab, "👷 Працівники")
        self.tabs.addTab(self.orders_tab, "🧾 Замовлення")
        self.tabs.addTab(self.orderdetails_tab, "📋 Деталі замовлення")
        self.tabs.addTab(self.assignments_tab, "🧰 Призначення")

    def update_all_lookups(self):
        try:
            self.orders_tab.load_clients()
            self.orders_tab.load_data()
            self.orderdetails_tab.refresh_lookups()
            self.orderdetails_tab.load_data()
            self.assignments_tab.refresh_lookups()
            self.assignments_tab.load_data()
            self.materials_tab.load_data()
            self.workers_tab.load_data()
            self.clients_tab.load_data()
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Помилка оновлення", str(e))

# ==================== БАЗОВА ВКЛАДКА ====================
class BaseTab(QtWidgets.QWidget):
    def __init__(self, main):
        super().__init__()
        self.main = main
        self.vbox = QtWidgets.QVBoxLayout(self)
        self.form_row = QtWidgets.QHBoxLayout()
        self.vbox.addLayout(self.form_row)
        self.table = QtWidgets.QTableWidget()
        self.table.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QtWidgets.QAbstractItemView.SelectionMode.SingleSelection)
        self.table.verticalHeader().setVisible(False)
        self.vbox.addWidget(self.table)
        self.btn_row = QtWidgets.QHBoxLayout()
        self.vbox.addLayout(self.btn_row)

    def show_error(self, text):
        QtWidgets.QMessageBox.critical(self, "Помилка", str(text))

    def show_warning(self, text):
        QtWidgets.QMessageBox.warning(self, "Увага", str(text))

    def show_info(self, text):
        QtWidgets.QMessageBox.information(self, "Інформація", str(text))

    def confirm(self, text="Ви впевнені?"):
        return QtWidgets.QMessageBox.question(self, "Підтвердження", text) == QtWidgets.QMessageBox.StandardButton.Yes

# ==================== ClientsTab ====================
class ClientsTab(BaseTab):
    def __init__(self, main):
        super().__init__(main)
        self.name_edit = QtWidgets.QLineEdit(); self.name_edit.setPlaceholderText("ПІБ")
        self.phone_edit = QtWidgets.QLineEdit(); self.phone_edit.setPlaceholderText("+380XXXXXXXXX")
        self.email_edit = QtWidgets.QLineEdit(); self.email_edit.setPlaceholderText("example@mail.com")
        self.address_edit = QtWidgets.QLineEdit(); self.address_edit.setPlaceholderText("Адреса")

        self.form_row.addWidget(QtWidgets.QLabel("Ім'я:")); self.form_row.addWidget(self.name_edit)
        self.form_row.addWidget(QtWidgets.QLabel("Телефон:")); self.form_row.addWidget(self.phone_edit)
        self.form_row.addWidget(QtWidgets.QLabel("Email:")); self.form_row.addWidget(self.email_edit)
        self.form_row.addWidget(QtWidgets.QLabel("Адреса:")); self.form_row.addWidget(self.address_edit)

        self.add_btn = QtWidgets.QPushButton("➕ Додати"); self.edit_btn = QtWidgets.QPushButton("✏️ Редагувати")
        self.del_btn = QtWidgets.QPushButton("🗑️ Видалити"); self.refresh_btn = QtWidgets.QPushButton("🔄 Оновити")
        self.btn_row.addWidget(self.add_btn); self.btn_row.addWidget(self.edit_btn); self.btn_row.addWidget(self.del_btn)
        self.btn_row.addStretch(); self.btn_row.addWidget(self.refresh_btn)

        self.add_btn.clicked.connect(self.add_client)
        self.edit_btn.clicked.connect(self.open_edit_dialog)
        self.del_btn.clicked.connect(self.delete_client)
        self.refresh_btn.clicked.connect(self.load_data)
        self.table.itemDoubleClicked.connect(self.load_selected_to_form)

        self.load_data()

    def load_data(self):
        try:
            populate_tablewidget(self.table, "SELECT ClientID, Name, Phone, Email, Address FROM Clients")
        except Exception as e:
            self.show_error(e)

    def add_client(self):
        name = self.name_edit.text().strip()
        if not name:
            self.show_error("Ім'я обов'язкове")
            return
        
        phone = self.phone_edit.text().strip()
        if phone and not validate_phone(phone):
            self.show_error("Невірний формат телефону")
            return
        
        email = self.email_edit.text().strip()
        if email and not validate_email(email):
            self.show_error("Невірний формат email")
            return
        
        addr = self.address_edit.text().strip()
        
        try:
            conn = get_connection(); cur = conn.cursor()
            cur.execute("INSERT INTO Clients (Name, Phone, Email, Address) VALUES (?, ?, ?, ?)", 
                       (name, phone, email, addr))
            conn.commit(); conn.close()
            self.main.update_all_lookups()
            self.load_data()
            self.name_edit.clear(); self.phone_edit.clear(); self.email_edit.clear(); self.address_edit.clear()
            self.show_info(f"Клієнта '{name}' успішно додано")
        except Exception as e:
            self.show_error(e)

    def get_selected_id(self):
        r = self.table.currentRow()
        if r < 0: return None
        return int(self.table.item(r,0).text())

    # Новий код для ClientsTab.load_selected_to_form
    def load_selected_to_form(self, item):
        r = item.row()
        self.name_edit.setText(self.table.item(r,1).text() if self.table.item(r,1) else "")
        self.phone_edit.setText(self.table.item(r,2).text() if self.table.item(r,2) else "")
        self.email_edit.setText(self.table.item(r,3).text() if self.table.item(r,3) else "")
        self.address_edit.setText(self.table.item(r,4).text() if self.table.item(r,4) else "")

    def open_edit_dialog(self):
        cid = self.get_selected_id()
        if not cid:
            self.show_error("Виберіть запис для редагування")
            return
        try:
            dlg = dialogs.ClientEditDialog(self, cid, conn_func=get_connection)
            result = dlg.exec()
            if result == QtWidgets.QDialog.DialogCode.Accepted:
                self.main.update_all_lookups()
                self.load_data()
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Помилка при відкритті діалогу", str(e))

    def delete_client(self):
        cid = self.get_selected_id()
        if not cid:
            self.show_error("Виберіть запис для видалення")
            return
        
        # Перевіряємо чи є замовлення у клієнта
        orders_count = get_scalar("SELECT COUNT(*) FROM Orders WHERE ClientID=?", (cid,))
        if orders_count > 0:
            if not self.confirm(f"У клієнта є {orders_count} замовлень.\n"
                               f"При видаленні клієнта всі його замовлення будуть також видалені!\n\n"
                               f"Продовжити?"):
                return
        
        if not self.confirm("Видалити клієнта?"):
            return
        
        try:
            conn = get_connection(); cur = conn.cursor()
            # Видаляємо спочатку залежні записи
            cur.execute("DELETE FROM OrderDetails WHERE OrderID IN (SELECT OrderID FROM Orders WHERE ClientID=?)", (cid,))
            cur.execute("DELETE FROM Assignments WHERE OrderID IN (SELECT OrderID FROM Orders WHERE ClientID=?)", (cid,))
            cur.execute("DELETE FROM Orders WHERE ClientID=?", (cid,))
            cur.execute("DELETE FROM Clients WHERE ClientID=?", (cid,))
            conn.commit(); conn.close()
            self.main.update_all_lookups()
            self.load_data()
            self.show_info("Клієнта успішно видалено")
        except Exception as e:
            self.show_error(e)
            
            
            # ==================== MaterialsTab ====================
class MaterialsTab(BaseTab):
    def __init__(self, main):
        super().__init__(main)
        self.name_edit = QtWidgets.QLineEdit(); self.name_edit.setPlaceholderText("Назва")
        self.unit_edit = QtWidgets.QLineEdit(); self.unit_edit.setPlaceholderText("Одиниця (м², шт)")
        self.price_edit = QtWidgets.QLineEdit(); self.price_edit.setPlaceholderText("Ціна за од.")
        self.stock_edit = QtWidgets.QLineEdit(); self.stock_edit.setPlaceholderText("Кількість на складі")

        self.form_row.addWidget(QtWidgets.QLabel("Назва:")); self.form_row.addWidget(self.name_edit)
        self.form_row.addWidget(QtWidgets.QLabel("Одиниця:")); self.form_row.addWidget(self.unit_edit)
        self.form_row.addWidget(QtWidgets.QLabel("Ціна:")); self.form_row.addWidget(self.price_edit)
        self.form_row.addWidget(QtWidgets.QLabel("Склад:")); self.form_row.addWidget(self.stock_edit)

        self.add_btn = QtWidgets.QPushButton("➕ Додати"); self.edit_btn = QtWidgets.QPushButton("✏️ Редагувати")
        self.del_btn = QtWidgets.QPushButton("🗑️ Видалити"); self.refresh_btn = QtWidgets.QPushButton("🔄 Оновити")
        self.btn_row.addWidget(self.add_btn); self.btn_row.addWidget(self.edit_btn); self.btn_row.addWidget(self.del_btn)
        self.btn_row.addStretch(); self.btn_row.addWidget(self.refresh_btn)

        self.add_btn.clicked.connect(self.add_material)
        self.edit_btn.clicked.connect(self.open_edit_dialog)
        self.del_btn.clicked.connect(self.delete_material)
        self.refresh_btn.clicked.connect(self.load_data)

        self.table.itemDoubleClicked.connect(self.load_selected_to_form)
        self.load_data()

    def load_data(self):
        try:
            populate_tablewidget(self.table, "SELECT MaterialID, Name, Unit, PricePerUnit, StockQty FROM Materials")
            # Підсвічуємо матеріали з низькими запасами
            for row in range(self.table.rowCount()):
                stock_item = self.table.item(row, 4)
                if stock_item:
                    stock = int(stock_item.text())
                    if stock < 10:
                        for col in range(self.table.columnCount()):
                            self.table.item(row, col).setBackground(QtGui.QColor(255, 200, 200))
        except Exception as e:
            self.show_error(e)

    def add_material(self):
        n = self.name_edit.text().strip()
        if not n:
            self.show_error("Назва обов'язкова")
            return
        
        u = self.unit_edit.text().strip()
        
        valid, msg = validate_positive_number(self.price_edit.text().strip(), "Ціна")
        if not valid:
            self.show_error(msg)
            return
        p = float(self.price_edit.text().strip())
        
        valid, msg = validate_positive_int(self.stock_edit.text().strip() or "0", "Кількість на складі")
        if not valid:
            self.show_error(msg)
            return
        s = int(self.stock_edit.text().strip() or 0)
        
        try:
            conn = get_connection(); cur = conn.cursor()
            cur.execute("INSERT INTO Materials (Name, Unit, PricePerUnit, StockQty) VALUES (?, ?, ?, ?)", (n, u, p, s))
            conn.commit(); conn.close()
            self.main.update_all_lookups()
            self.load_data()
            self.name_edit.clear(); self.unit_edit.clear(); self.price_edit.clear(); self.stock_edit.clear()
            self.show_info(f"Матеріал '{n}' успішно додано")
        except Exception as e:
            self.show_error(e)

    def get_selected_id(self):
        r = self.table.currentRow()
        if r < 0: return None
        return int(self.table.item(r,0).text())

    def load_selected_to_form(self, item):
        r = item.row()
        self.name_edit.setText(self.table.item(r,1).text() if self.table.item(r,1) else "")
        self.unit_edit.setText(self.table.item(r,2).text() if self.table.item(r,2) else "")
        self.price_edit.setText(self.table.item(r,3).text() if self.table.item(r,3) else "")
        self.stock_edit.setText(self.table.item(r,4).text() if self.table.item(r,4) else "")

    def open_edit_dialog(self):
        mid = self.get_selected_id()
        if not mid:
            self.show_error("Виберіть запис для редагування")
            return
        try:
            # Зверніть увагу, має викликатися MaterialEditDialog
            dlg = dialogs.MaterialEditDialog(self, mid, conn_func=get_connection)
            result = dlg.exec()
            if result == QtWidgets.QDialog.DialogCode.Accepted:
                self.main.update_all_lookups()
                self.load_data()
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Помилка при відкритті діалогу", str(e))

    def delete_material(self):
        mid = self.get_selected_id()
        if not mid:
            self.show_error("Виберіть запис для видалення")
            return
        
        # Перевіряємо чи є використання матеріалу в замовленнях
        details_count = get_scalar("SELECT COUNT(*) FROM OrderDetails WHERE MaterialID=?", (mid,))
        if details_count > 0:
            self.show_error(f"Матеріал не може бути видалений, оскільки він використовується у {details_count} замовленнях.")
            return

        if not self.confirm("Видалити матеріал?"):
            return
        
        try:
            conn = get_connection(); cur = conn.cursor()
            cur.execute("DELETE FROM Materials WHERE MaterialID=?", (mid,))
            conn.commit(); conn.close()
            self.main.update_all_lookups()
            self.load_data()
            self.show_info("Матеріал успішно видалено")
        except Exception as e:
            self.show_error(e)
            
# ==================== WorkersTab ====================
class WorkersTab(BaseTab):
    def __init__(self, main):
        super().__init__(main)
        self.name_edit = QtWidgets.QLineEdit(); self.name_edit.setPlaceholderText("ПІБ")
        self.phone_edit = QtWidgets.QLineEdit(); self.phone_edit.setPlaceholderText("Телефон")
        self.exp_edit = QtWidgets.QLineEdit(); self.exp_edit.setPlaceholderText("Досвід (років)")
        self.rate_edit = QtWidgets.QLineEdit(); self.rate_edit.setPlaceholderText("Погодинна ставка")

        self.form_row.addWidget(QtWidgets.QLabel("Ім'я:")); self.form_row.addWidget(self.name_edit)
        self.form_row.addWidget(QtWidgets.QLabel("Телефон:")); self.form_row.addWidget(self.phone_edit)
        self.form_row.addWidget(QtWidgets.QLabel("Досвід:")); self.form_row.addWidget(self.exp_edit)
        self.form_row.addWidget(QtWidgets.QLabel("Ставка:")); self.form_row.addWidget(self.rate_edit)

        self.add_btn = QtWidgets.QPushButton("➕ Додати"); self.edit_btn = QtWidgets.QPushButton("✏️ Редагувати")
        self.del_btn = QtWidgets.QPushButton("🗑️ Видалити"); self.refresh_btn = QtWidgets.QPushButton("🔄 Оновити")
        self.btn_row.addWidget(self.add_btn); self.btn_row.addWidget(self.edit_btn); self.btn_row.addWidget(self.del_btn)
        self.btn_row.addStretch(); self.btn_row.addWidget(self.refresh_btn)

        self.add_btn.clicked.connect(self.add_worker)
        self.edit_btn.clicked.connect(self.open_edit_dialog)
        self.del_btn.clicked.connect(self.delete_worker)
        self.refresh_btn.clicked.connect(self.load_data)

        self.table.itemDoubleClicked.connect(self.load_selected_to_form)
        self.load_data()

    def load_data(self):
        try:
            populate_tablewidget(self.table, "SELECT WorkerID, Name, Phone, ExperienceYears, HourlyRate FROM Workers")
        except Exception as e:
            self.show_error(e)

    def add_worker(self):
        n = self.name_edit.text().strip()
        if not n:
            self.show_error("Ім'я обов'язкове")
            return
        
        p = self.phone_edit.text().strip()
        if p and not validate_phone(p):
            self.show_error("Невірний формат телефону")
            return
        
        valid, msg = validate_positive_int(self.exp_edit.text().strip() or "0", "Досвід")
        if not valid:
            self.show_error(msg)
            return
        e = int(self.exp_edit.text().strip() or 0)
        
        valid, msg = validate_positive_number(self.rate_edit.text().strip() or "0", "Ставка")
        if not valid:
            self.show_error(msg)
            return
        r = float(self.rate_edit.text().strip() or 0.0)
        
        try:
            conn = get_connection(); cur = conn.cursor()
            cur.execute("INSERT INTO Workers (Name, Phone, ExperienceYears, HourlyRate) VALUES (?, ?, ?, ?)", (n, p, e, r))
            conn.commit(); conn.close()
            self.main.update_all_lookups()
            self.load_data()
            self.name_edit.clear(); self.phone_edit.clear(); self.exp_edit.clear(); self.rate_edit.clear()
            self.show_info(f"Працівника '{n}' успішно додано")
        except Exception as ex:
            self.show_error(ex)

    def get_selected_id(self):
        r = self.table.currentRow()
        if r < 0: return None
        return int(self.table.item(r,0).text())

    def load_selected_to_form(self, item):
        r = item.row()
        self.name_edit.setText(self.table.item(r,1).text() if self.table.item(r,1) else "")
        self.phone_edit.setText(self.table.item(r,2).text() if self.table.item(r,2) else "")
        self
        
    def open_edit_dialog(self):
        wid = self.get_selected_id()
        if not wid:
            self.show_error("Виберіть запис для редагування")
            return
        try:
            # Зверніть увагу, має викликатися WorkerEditDialog
            dlg = dialogs.WorkerEditDialog(self, wid, conn_func=get_connection)
            result = dlg.exec()
            if result == QtWidgets.QDialog.DialogCode.Accepted:
                self.main.update_all_lookups()
                self.load_data()
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Помилка при відкритті діалогу", str(e))


    def delete_worker(self):
        wid = self.get_selected_id()
        if not wid:
            self.show_error("Виберіть запис для видалення")
            return
        
        # Перевіряємо, чи є призначення у працівника
        assignments_count = get_scalar("SELECT COUNT(*) FROM Assignments WHERE WorkerID=?", (wid,))
        if assignments_count > 0:
            self.show_error(f"Працівник не може бути видалений, оскільки він має {assignments_count} призначень.")
            return

        if not self.confirm("Видалити працівника?"):
            return
        
        try:
            conn = get_connection(); cur = conn.cursor()
            cur.execute("DELETE FROM Workers WHERE WorkerID=?", (wid,))
            conn.commit(); conn.close()
            self.main.update_all_lookups()
            self.load_data()
            self.show_info("Працівника успішно видалено")
        except Exception as e:
            self.show_error(e)
            
# ==================== OrdersTab ====================
class OrdersTab(BaseTab):
    def __init__(self, main):
        super().__init__(main)
        
        self.STATUS_OPTIONS = ["Нове", "В процесі", "Завершено", "Скасовано", "Оплачено"]
        
        self.client_combo = QtWidgets.QComboBox(); self.client_combo.setFixedWidth(250)
        self.date_edit = QtWidgets.QLineEdit(); self.date_edit.setPlaceholderText("YYYY-MM-DD")
        self.date_edit.setText(datetime.now().strftime("%Y-%m-%d"))
        
        # Поле TotalCost тепер тільки для читання
        self.total_edit = QtWidgets.QLineEdit()
        self.total_edit.setPlaceholderText("Авторозрахунок")
        self.total_edit.setReadOnly(True)
        self.total_edit.setStyleSheet("background-color: #f0f0f0;")
        
        self.status_combo = QtWidgets.QComboBox()
        self.status_combo.setFixedWidth(150)
        self.status_combo.addItems(self.STATUS_OPTIONS)

        self.form_row.addWidget(QtWidgets.QLabel("Клієнт:")); self.form_row.addWidget(self.client_combo)
        self.form_row.addWidget(QtWidgets.QLabel("Дата:")); self.form_row.addWidget(self.date_edit)
        self.form_row.addWidget(QtWidgets.QLabel("Сума (авто):")); self.form_row.addWidget(self.total_edit)
        self.form_row.addWidget(QtWidgets.QLabel("Статус:")); self.form_row.addWidget(self.status_combo)

        # Панель сортування
        self.sort_row = QtWidgets.QHBoxLayout()
        self.vbox.insertLayout(1, self.sort_row)
        
        self.sort_row.addWidget(QtWidgets.QLabel("🔽 Сортувати:"))
        self.sort_combo = QtWidgets.QComboBox()
        self.sort_combo.setFixedWidth(200)
        self.sort_combo.addItems([
            "ID (за замовчуванням)",
            "Дата ↓ (нові)",
            "Дата ↑ (старі)",
            "Вартість ↑",
            "Вартість ↓",
            "Статус (А-Я)",
            "Клієнт (А-Я)"
        ])
        self.sort_combo.currentIndexChanged.connect(self.load_data)
        self.sort_row.addWidget(self.sort_combo)
        
        self.sort_row.addWidget(QtWidgets.QLabel("   🔍 Статус:"))
        self.filter_combo = QtWidgets.QComboBox()
        self.filter_combo.setFixedWidth(150)
        self.filter_combo.addItem("Всі")
        self.filter_combo.addItems(self.STATUS_OPTIONS)
        self.filter_combo.currentIndexChanged.connect(self.load_data)
        self.sort_row.addWidget(self.filter_combo)
        self.sort_row.addStretch()

        self.add_btn = QtWidgets.QPushButton("➕ Додати"); self.edit_btn = QtWidgets.QPushButton("✏️ Редагувати")
        self.del_btn = QtWidgets.QPushButton("🗑️ Видалити"); self.view_btn = QtWidgets.QPushButton("🔍 Переглянути")
        self.refresh_btn = QtWidgets.QPushButton("🔄 Оновити")

        self.btn_row.addWidget(self.add_btn); self.btn_row.addWidget(self.edit_btn); self.btn_row.addWidget(self.del_btn)
        self.btn_row.addWidget(self.view_btn); self.btn_row.addStretch(); self.btn_row.addWidget(self.refresh_btn)

        self.add_btn.clicked.connect(self.add_order)
        self.edit_btn.clicked.connect(self.edit_order)
        self.del_btn.clicked.connect(self.delete_order)
        self.view_btn.clicked.connect(self.view_order)
        self.refresh_btn.clicked.connect(self.load_data)

        self.table.itemDoubleClicked.connect(self.load_selected_to_form)
        self.load_clients()
        self.load_data()

    def load_clients(self):
        try:
            desc, rows = fetch_all("SELECT ClientID, Name FROM Clients")
            self.client_combo.clear()
            for r in rows:
                self.client_combo.addItem(f"{r[0]} - {r[1]}", r[0])
        except Exception as e:
            self.show_error(e)

    def load_data(self):
        try:
            sql = """
            SELECT Orders.OrderID, Orders.OrderDate, Clients.Name AS ClientName, Orders.TotalCost, Orders.Status
            FROM Orders LEFT JOIN Clients ON Orders.ClientID = Clients.ClientID
            """
            
            filter_status = self.filter_combo.currentText()
            params = []
            if filter_status != "Всі":
                sql += " WHERE Orders.Status = ?"
                params.append(filter_status)
            
            sort_option = self.sort_combo.currentIndex()
            if sort_option == 0:
                sql += " ORDER BY Orders.OrderID"
            elif sort_option == 1:
                sql += " ORDER BY Orders.OrderDate DESC"
            elif sort_option == 2:
                sql += " ORDER BY Orders.OrderDate ASC"
            elif sort_option == 3:
                sql += " ORDER BY Orders.TotalCost ASC"
            elif sort_option == 4:
                sql += " ORDER BY Orders.TotalCost DESC"
            elif sort_option == 5:
                sql += " ORDER BY Orders.Status ASC"
            elif sort_option == 6:
                sql += " ORDER BY Clients.Name ASC"
            
            populate_tablewidget(self.table, sql, tuple(params))
        except Exception as e:
            self.show_error(e)

    def add_order(self):
        client_id = self.client_combo.currentData()
        if not client_id:
            self.show_error("Виберіть клієнта")
            return
        
        date_text = self.date_edit.text().strip()
        if not date_text:
            self.show_error("Введіть дату")
            return
        
        # Перевірка формату дати
        try:
            datetime.strptime(date_text, "%Y-%m-%d")
        except:
            self.show_error("Невірний формат дати. Використовуйте YYYY-MM-DD")
            return
        
        status = self.status_combo.currentText()
        
        try:
            conn = get_connection(); cur = conn.cursor()
            # Створюємо замовлення з нульовою вартістю (буде перерахована автоматично)
            cur.execute("INSERT INTO Orders (ClientID, OrderDate, TotalCost, Status) VALUES (?, ?, ?, ?)", 
                       (client_id, date_text, 0, status))
            conn.commit()
            
            # Отримуємо ID нового замовлення
            cur.execute("SELECT @@IDENTITY")
            new_order_id = cur.fetchone()[0]
            conn.close()
            
            self.main.update_all_lookups()
            self.load_data()
            self.show_info(f"Замовлення #{new_order_id} створено.\nТепер додайте матеріали та призначте працівників.")
        except Exception as e:
            self.show_error(e)

    def get_selected_order_id(self):
        r = self.table.currentRow()
        if r < 0: return None
        return int(self.table.item(r,0).text())

    def load_selected_to_form(self, item):
        r = item.row()
        client_name = self.table.item(r,2).text() if self.table.item(r,2) else ""
        self.load_clients()
        for i in range(self.client_combo.count()):
            if self.client_combo.itemText(i).endswith(client_name):
                self.client_combo.setCurrentIndex(i)
                break
        self.date_edit.setText(self.table.item(r,1).text() if self.table.item(r,1) else "")
        self.total_edit.setText(self.table.item(r,3).text() if self.table.item(r,3) else "")
        status_text = self.table.item(r,4).text() if self.table.item(r,4) else ""
        idx = self.status_combo.findText(status_text)
        if idx >= 0:
            self.status_combo.setCurrentIndex(idx)

    def edit_order(self):
        oid = self.get_selected_order_id()
        if not oid:
            self.show_error("Виберіть замовлення")
            return
        
        client_id = self.client_combo.currentData()
        date_text = self.date_edit.text().strip()
        
        try:
            datetime.strptime(date_text, "%Y-%m-%d")
        except:
            self.show_error("Невірний формат дати")
            return
        
        status = self.status_combo.currentText()
        
        try:
            # Оновлюємо тільки ClientID, дату та статус (TotalCost розраховується автоматично)
            execute_query("UPDATE Orders SET ClientID=?, OrderDate=?, Status=? WHERE OrderID=?", 
                         (client_id, date_text, status, oid))
            update_order_total(oid)
            self.main.update_all_lookups()
            self.load_data()
            self.show_info("Замовлення оновлено")
        except Exception as e:
            self.show_error(e)

    def delete_order(self):
        oid = self.get_selected_order_id()
        if not oid:
            self.show_error("Виберіть замовлення")
            return
        
        # Показуємо інформацію про те, що буде видалено
        details_count = get_scalar("SELECT COUNT(*) FROM OrderDetails WHERE OrderID=?", (oid,))
        assignments_count = get_scalar("SELECT COUNT(*) FROM Assignments WHERE OrderID=?", (oid,))
        
        confirm_msg = f"Видалити замовлення #{oid}?\n\n"
        if details_count > 0:
            confirm_msg += f"• Деталей замовлення: {details_count}\n"
        if assignments_count > 0:
            confirm_msg += f"• Призначень працівників: {assignments_count}\n"
        confirm_msg += "\nМатеріали будуть повернені на склад."
        
        if not self.confirm(confirm_msg):
            return
        
        try:
            conn = get_connection(); cur = conn.cursor()
            
            # Повертаємо матеріали на склад
            cur.execute("SELECT MaterialID, Quantity FROM OrderDetails WHERE OrderID=?", (oid,))
            for mat_row in cur.fetchall():
                mat_id, qty = mat_row
                update_material_stock(mat_id, qty)
            
            # Видаляємо в правильному порядку
            cur.execute("DELETE FROM OrderDetails WHERE OrderID=?", (oid,))
            cur.execute("DELETE FROM Assignments WHERE OrderID=?", (oid,))
            cur.execute("DELETE FROM Orders WHERE OrderID=?", (oid,))
            conn.commit(); conn.close()
            
            self.main.update_all_lookups()
            self.load_data()
            self.show_info("Замовлення видалено, матеріали повернуті на склад")
        except Exception as e:
            self.show_error(e)

    def view_order(self):
        oid = self.get_selected_order_id()
        if not oid:
            self.show_error("Виберіть замовлення для перегляду")
            return
        dlg = OrderViewDialog(self.main, oid)
        dlg.exec()

# ==================== OrderDetailsTab ====================
class OrderDetailsTab(BaseTab):
    def __init__(self, main):
        super().__init__(main)
        self.order_combo = QtWidgets.QComboBox(); self.material_combo = QtWidgets.QComboBox()
        self.quantity_edit = QtWidgets.QLineEdit(); self.quantity_edit.setPlaceholderText("Кількість")
        self.subtotal_edit = QtWidgets.QLineEdit(); self.subtotal_edit.setPlaceholderText("Авторозрахунок")
        self.subtotal_edit.setReadOnly(True)
        self.subtotal_edit.setStyleSheet("background-color: #f0f0f0;")

        self.form_row.addWidget(QtWidgets.QLabel("Замовлення:")); self.form_row.addWidget(self.order_combo)
        self.form_row.addWidget(QtWidgets.QLabel("Матеріал:")); self.form_row.addWidget(self.material_combo)
        self.form_row.addWidget(QtWidgets.QLabel("Кількість:")); self.form_row.addWidget(self.quantity_edit)
        self.form_row.addWidget(QtWidgets.QLabel("Вартість:")); self.form_row.addWidget(self.subtotal_edit)

        self.add_btn = QtWidgets.QPushButton("➕ Додати"); self.edit_btn = QtWidgets.QPushButton("✏️ Редагувати")
        self.del_btn = QtWidgets.QPushButton("🗑️ Видалити"); self.refresh_btn = QtWidgets.QPushButton("🔄 Оновити")
        self.btn_row.addWidget(self.add_btn); self.btn_row.addWidget(self.edit_btn); self.btn_row.addWidget(self.del_btn)
        self.btn_row.addStretch(); self.btn_row.addWidget(self.refresh_btn)

        self.add_btn.clicked.connect(self.add_detail)
        self.edit_btn.clicked.connect(self.edit_detail)
        self.del_btn.clicked.connect(self.delete_detail)
        self.refresh_btn.clicked.connect(self.load_data)

        self.material_combo.currentIndexChanged.connect(self.compute_subtotal)
        self.quantity_edit.textChanged.connect(self.compute_subtotal)

        self.table.itemDoubleClicked.connect(self.load_selected_to_form)
        self.refresh_lookups()
        self.load_data()

    def refresh_lookups(self):
        try:
            _, orders = fetch_all("SELECT OrderID FROM Orders")
            _, mats = fetch_all("SELECT MaterialID, Name, StockQty FROM Materials")
            self.order_combo.clear(); self.material_combo.clear()
            for o in orders:
                self.order_combo.addItem(str(o[0]), o[0])
            for m in mats:
                stock_info = f" (склад: {m[2]})" if m[2] < 50 else ""
                self.material_combo.addItem(f"{m[0]} - {m[1]}{stock_info}", m[0])
        except Exception as e:
            self.show_error(e)

    def load_data(self):
        try:
            sql = """
            SELECT OrderDetails.DetailID, OrderDetails.OrderID, Materials.Name AS MaterialName, 
                   OrderDetails.Quantity, OrderDetails.Subtotal
            FROM OrderDetails LEFT JOIN Materials ON OrderDetails.MaterialID = Materials.MaterialID
            ORDER BY OrderDetails.DetailID
            """
            populate_tablewidget(self.table, sql)
        except Exception as e:
            self.show_error(e)

    def compute_subtotal(self):
        mid = self.material_combo.currentData()
        if mid is None:
            self.subtotal_edit.setText("")
            return
        
        price = get_scalar("SELECT PricePerUnit FROM Materials WHERE MaterialID=?", (mid,))
        try:
            qty = float(self.quantity_edit.text().strip() or 0)
        except:
            qty = 0
        
        if price is None:
            self.subtotal_edit.setText("")
            return
        
        subtotal = price * qty
        self.subtotal_edit.setText(f"{subtotal:.2f}")

    def add_detail(self):
        order_id = self.order_combo.currentData()
        material_id = self.material_combo.currentData()
        
        if not order_id or not material_id:
            self.show_error("Виберіть замовлення та матеріал")
            return
        
        valid, msg = validate_positive_int(self.quantity_edit.text().strip(), "Кількість")
        if not valid:
            self.show_error(msg)
            return
        qty = int(self.quantity_edit.text().strip())
        
        if qty == 0:
            self.show_error("Кількість має бути більше 0")
            return
        
        # Перевірка наявності на складі
        enough, current_stock = check_material_stock(material_id, qty)
        if not enough:
            self.show_error(f"Недостатньо матеріалу на складі!\n"
                          f"Потрібно: {qty}\n"
                          f"Доступно: {current_stock}")
            return
        
        try:
            subtotal = float(self.subtotal_edit.text().strip() or 0.0)
        except:
            self.show_error("Помилка розрахунку вартості")
            return
        
        try:
            conn = get_connection(); cur = conn.cursor()
            cur.execute("INSERT INTO OrderDetails (OrderID, MaterialID, Quantity, Subtotal) VALUES (?, ?, ?, ?)", 
                       (order_id, material_id, qty, subtotal))
            conn.commit(); conn.close()
            
            # Віднімаємо з складу
            update_material_stock(material_id, -qty)
            
            # Перераховуємо вартість замовлення
            update_order_total(order_id)
            
            self.main.update_all_lookups()
            self.load_data()
            self.quantity_edit.clear(); self.subtotal_edit.clear()
            self.show_info("Матеріал додано до замовлення.\nСклад та вартість оновлені.")
        except Exception as e:
            self.show_error(e)

    def get_selected_id(self):
        r = self.table.currentRow()
        if r < 0: return None
        return int(self.table.item(r,0).text())

    def load_selected_to_form(self, item):
        r = item.row()
        try:
            oid = int(self.table.item(r,1).text())
            mat_name = self.table.item(r,2).text() if self.table.item(r,2) else ""
            for i in range(self.order_combo.count()):
                if str(self.order_combo.itemData(i)) == str(oid):
                    self.order_combo.setCurrentIndex(i); break
            for i in range(self.material_combo.count()):
                if mat_name in self.material_combo.itemText(i):
                    self.material_combo.setCurrentIndex(i); break
            self.quantity_edit.setText(self.table.item(r,3).text() if self.table.item(r,3) else "")
            self.subtotal_edit.setText(self.table.item(r,4).text() if self.table.item(r,4) else "")
        except Exception:
            pass

    def edit_detail(self):
        did = self.get_selected_id()
        if not did:
            self.show_error("Виберіть рядок")
            return
        
        # Отримуємо старі дані
        old_data = fetch_all("SELECT MaterialID, Quantity FROM OrderDetails WHERE DetailID=?", (did,))
        if not old_data[1]:
            self.show_error("Запис не знайдено")
            return
        old_material_id, old_qty = old_data[1][0]
        
        order_id = self.order_combo.currentData()
        material_id = self.material_combo.currentData()
        
        valid, msg = validate_positive_int(self.quantity_edit.text().strip(), "Кількість")
        if not valid:
            self.show_error(msg)
            return
        new_qty = int(self.quantity_edit.text().strip())
        
        # Якщо змінився матеріал або кількість, перевіряємо склад
        if material_id != old_material_id or new_qty != old_qty:
            # Повертаємо старий матеріал
            if material_id != old_material_id:
                update_material_stock(old_material_id, old_qty)
                required_qty = new_qty
            else:
                required_qty = new_qty - old_qty
            
            if required_qty > 0:
                enough, current_stock = check_material_stock(material_id, required_qty)
                if not enough:
                    self.show_error(f"Недостатньо матеріалу на складі!\n"
                                  f"Потрібно додатково: {required_qty}\n"
                                  f"Доступно: {current_stock}")
                    return
        
        try:
            subtotal = float(self.subtotal_edit.text().strip() or 0.0)
        except:
            self.show_error("Помилка розрахунку вартості")
            return
        
        try:
            conn = get_connection(); cur = conn.cursor()
            cur.execute("UPDATE OrderDetails SET OrderID=?, MaterialID=?, Quantity=?, Subtotal=? WHERE DetailID=?", 
                       (order_id, material_id, new_qty, subtotal, did))
            conn.commit(); conn.close()
            
            # Оновлюємо склад
            if material_id != old_material_id:
                update_material_stock(material_id, -new_qty)
            else:
                qty_diff = new_qty - old_qty
                if qty_diff != 0:
                    update_material_stock(material_id, -qty_diff)
            
            update_order_total(order_id)
            self.main.update_all_lookups()
            self.load_data()
            self.show_info("Деталь оновлено")
        except Exception as e:
            self.show_error(e)

    def delete_detail(self):
        did = self.get_selected_id()
        if not did:
            self.show_error("Виберіть запис")
            return
        
        if not self.confirm("Видалити запис?\nМатеріал буде повернуто на склад."):
            return
        
        try:
            # Отримуємо дані перед видаленням
            conn = get_connection(); cur = conn.cursor()
            cur.execute("SELECT OrderID, MaterialID, Quantity FROM OrderDetails WHERE DetailID=?", (did,))
            row = cur.fetchone()
            
            if row:
                order_id, material_id, qty = row
                
                # Видаляємо запис
                cur.execute("DELETE FROM OrderDetails WHERE DetailID=?", (did,))
                conn.commit(); conn.close()
                
                # Повертаємо матеріал на склад
                update_material_stock(material_id, qty)
                
                # Оновлюємо вартість замовлення
                update_order_total(order_id)
                
                self.main.update_all_lookups()
                self.load_data()
                self.show_info("Деталь видалено, матеріал повернуто на склад")
        except Exception as e:
            self.show_error(e)

# ==================== AssignmentsTab ====================
class AssignmentsTab(BaseTab):
    def __init__(self, main):
        super().__init__(main)
        self.order_combo = QtWidgets.QComboBox(); self.worker_combo = QtWidgets.QComboBox()
        self.hours_edit = QtWidgets.QLineEdit(); self.hours_edit.setPlaceholderText("Години")

        self.form_row.addWidget(QtWidgets.QLabel("Замовлення:")); self.form_row.addWidget(self.order_combo)
        self.form_row.addWidget(QtWidgets.QLabel("Працівник:")); self.form_row.addWidget(self.worker_combo)
        self.form_row.addWidget(QtWidgets.QLabel("Години:")); self.form_row.addWidget(self.hours_edit)

        self.add_btn = QtWidgets.QPushButton("➕ Додати"); self.edit_btn = QtWidgets.QPushButton("✏️ Редагувати")
        self.del_btn = QtWidgets.QPushButton("🗑️ Видалити"); self.refresh_btn = QtWidgets.QPushButton("🔄 Оновити")
        self.btn_row.addWidget(self.add_btn); self.btn_row.addWidget(self.edit_btn); self.btn_row.addWidget(self.del_btn)
        self.btn_row.addStretch(); self.btn_row.addWidget(self.refresh_btn)

        self.add_btn.clicked.connect(self.add_assignment)
        self.edit_btn.clicked.connect(self.edit_assignment)
        self.del_btn.clicked.connect(self.delete_assignment)
        self.refresh_btn.clicked.connect(self.load_data)

        self.table.itemDoubleClicked.connect(self.load_selected_to_form)
        self.refresh_lookups()
        self.load_data()

    def refresh_lookups(self):
        try:
            _, orders = fetch_all("SELECT OrderID FROM Orders")
            _, workers = fetch_all("SELECT WorkerID, Name, HourlyRate FROM Workers")
            self.order_combo.clear(); self.worker_combo.clear()
            for o in orders:
                self.order_combo.addItem(str(o[0]), o[0])
            for w in workers:
                self.worker_combo.addItem(f"{w[0]} - {w[1]} ({w[2]} грн/год)", w[0])
        except Exception as e:
            self.show_error(e)

    def load_data(self):
        try:
            sql = """
            SELECT Assignments.AssignmentID, Assignments.OrderID, Workers.Name AS WorkerName, 
                   Assignments.WorkHours, Workers.HourlyRate, 
                   (Assignments.WorkHours * Workers.HourlyRate) AS LaborCost
            FROM Assignments 
            LEFT JOIN Workers ON Assignments.WorkerID = Workers.WorkerID
            ORDER BY Assignments.AssignmentID
            """
            populate_tablewidget(self.table, sql)
        except Exception as e:
            self.show_error(e)

    def add_assignment(self):
        oid = self.order_combo.currentData()
        wid = self.worker_combo.currentData()
        
        if not oid or not wid:
            self.show_error("Виберіть замовлення та працівника")
            return
        
        valid, msg = validate_positive_number(self.hours_edit.text().strip(), "Години")
        if not valid:
            self.show_error(msg)
            return
        hours = float(self.hours_edit.text().strip())
        
        if hours == 0:
            self.show_error("Кількість годин має бути більше 0")
            return
        
        try:
            conn = get_connection(); cur = conn.cursor()
            cur.execute("INSERT INTO Assignments (OrderID, WorkerID, WorkHours) VALUES (?, ?, ?)", 
                       (oid, wid, hours))
            conn.commit(); conn.close()
            
            # Автоматично перераховуємо вартість замовлення
            update_order_total(oid)
            
            self.main.update_all_lookups()
            self.load_data()
            self.hours_edit.clear()
            self.show_info("Працівника призначено.\nВартість замовлення оновлена.")
        except Exception as e:
            self.show_error(e)

    def get_selected_id(self):
        r = self.table.currentRow()
        if r < 0: return None
        return int(self.table.item(r,0).text())

    def load_selected_to_form(self, item):
        r = item.row()
        try:
            oid = int(self.table.item(r,1).text())
            worker_name = self.table.item(r,2).text() if self.table.item(r,2) else ""
            for i in range(self.order_combo.count()):
                if str(self.order_combo.itemData(i)) == str(oid):
                    self.order_combo.setCurrentIndex(i); break
            for i in range(self.worker_combo.count()):
                if worker_name in self.worker_combo.itemText(i):
                    self.worker_combo.setCurrentIndex(i); break
            self.hours_edit.setText(self.table.item(r,3).text() if self.table.item(r,3) else "")
        except Exception:
            pass

    def edit_assignment(self):
        aid = self.get_selected_id()
        if not aid:
            self.show_error("Виберіть запис")
            return
        
        oid = self.order_combo.currentData()
        wid = self.worker_combo.currentData()
        
        valid, msg = validate_positive_number(self.hours_edit.text().strip(), "Години")
        if not valid:
            self.show_error(msg)
            return
        hours = float(self.hours_edit.text().strip())
        
        try:
            conn = get_connection(); cur = conn.cursor()
            cur.execute("UPDATE Assignments SET OrderID=?, WorkerID=?, WorkHours=? WHERE AssignmentID=?", 
                       (oid, wid, hours, aid))
            conn.commit(); conn.close()
            
            # Оновлюємо вартість замовлення
            update_order_total(oid)
            
            self.main.update_all_lookups()
            self.load_data()
            self.show_info("Призначення оновлено")
        except Exception as e:
            self.show_error(e)

    def delete_assignment(self):
        aid = self.get_selected_id()
        if not aid:
            self.show_error("Виберіть запис")
            return
        
        if not self.confirm("Видалити призначення?\nВартість замовлення буде перерахована."):
            return
        
        try:
            # Отримуємо OrderID перед видаленням
            order_id = get_scalar("SELECT OrderID FROM Assignments WHERE AssignmentID=?", (aid,))
            
            execute_query("DELETE FROM Assignments WHERE AssignmentID=?", (aid,))
            
            # Оновлюємо вартість замовлення
            if order_id:
                update_order_total(order_id)
            
            self.main.update_all_lookups()
            self.load_data()
            self.show_info("Призначення видалено")
        except Exception as e:
            self.show_error(e)

# ==================== OrderViewDialog ====================
class OrderViewDialog(QtWidgets.QDialog):
    def __init__(self, main, order_id):
        super().__init__(main)
        self.setWindowTitle(f"Деталі замовлення #{order_id}")
        self.resize(900, 700)
        self.main = main
        self.order_id = order_id

        v = QtWidgets.QVBoxLayout(self)

        # Інформація про замовлення
        group_info = QtWidgets.QGroupBox("📋 Інформація про замовлення")
        gbox = QtWidgets.QVBoxLayout(group_info)
        self.lbl_order = QtWidgets.QLabel()
        self.lbl_client = QtWidgets.QLabel()
        gbox.addWidget(self.lbl_order)
        gbox.addWidget(self.lbl_client)
        v.addWidget(group_info)

        # Матеріали
        group_mat = QtWidgets.QGroupBox("🧱 Матеріали")
        gm_layout = QtWidgets.QVBoxLayout(group_mat)
        self.table_mats = QtWidgets.QTableWidget()
        gm_layout.addWidget(self.table_mats)
        self.lbl_materials_total = QtWidgets.QLabel()
        gm_layout.addWidget(self.lbl_materials_total)
        v.addWidget(group_mat)

        # Працівники
        group_workers = QtWidgets.QGroupBox("👷 Призначені працівники")
        gw_layout = QtWidgets.QVBoxLayout(group_workers)
        self.table_workers = QtWidgets.QTableWidget()
        gw_layout.addWidget(self.table_workers)
        self.lbl_labor_total = QtWidgets.QLabel()
        gw_layout.addWidget(self.lbl_labor_total)
        v.addWidget(group_workers)

        # Фінансовий розрахунок
        group_calc = QtWidgets.QGroupBox("💰 Фінансовий розрахунок")
        gc_layout = QtWidgets.QVBoxLayout(group_calc)
        self.lbl_calculation = QtWidgets.QLabel()
        self.lbl_calculation.setWordWrap(True)
        gc_layout.addWidget(self.lbl_calculation)
        v.addWidget(group_calc)

        # Кнопка закриття
        btn_close = QtWidgets.QPushButton("Закрити")
        btn_close.clicked.connect(self.accept)
        v.addWidget(btn_close, alignment=QtCore.Qt.AlignmentFlag.AlignRight)

        self.load_all()

    def load_all(self):
        # Основна інформація
        try:
            conn = get_connection(); cur = conn.cursor()
            cur.execute("""
                SELECT Orders.OrderID, Orders.OrderDate, Orders.TotalCost, Orders.Status,
                       Clients.ClientID, Clients.Name, Clients.Phone, Clients.Address, Clients.Email
                FROM Orders LEFT JOIN Clients ON Orders.ClientID = Clients.ClientID
                WHERE Orders.OrderID = ?
            """, (self.order_id,))
            row = cur.fetchone()
            conn.close()
            
            if row:
                orderid, orderdate, total, status, cid, cname, cphone, caddr, cemail = row
                self.lbl_order.setText(f"<b>Замовлення #{orderid}</b> — Дата: {orderdate} — Статус: <b>{status}</b>")
                self.lbl_client.setText(f"<b>Клієнт:</b> {cname} — Тел: {cphone} — Email: {cemail} — Адреса: {caddr}")
        except Exception as e:
            self.lbl_order.setText("Не вдалося завантажити інформацію")
            print("OrderView load error:", e)

        # Матеріали
        try:
            sql = """
                SELECT Materials.Name AS MaterialName, Materials.Unit, 
                       OrderDetails.Quantity, Materials.PricePerUnit, OrderDetails.Subtotal
                FROM OrderDetails LEFT JOIN Materials ON OrderDetails.MaterialID = Materials.MaterialID
                WHERE OrderDetails.OrderID = ?
            """
            populate_tablewidget(self.table_mats, sql, (self.order_id,))
        except Exception as e:
            print("Order mats load error:", e)

        # Працівники
        try:
            sqlw = """
                SELECT Workers.Name AS WorkerName, Assignments.WorkHours, 
                       Workers.HourlyRate, (Assignments.WorkHours * Workers.HourlyRate) AS LaborCost
                FROM Assignments LEFT JOIN Workers ON Assignments.WorkerID = Workers.WorkerID
                WHERE Assignments.OrderID = ?
            """
            populate_tablewidget(self.table_workers, sqlw, (self.order_id,))
        except Exception as e:
            print("Order workers load error:", e)

        # Розрахунок вартості
        calc = calculate_order_total(self.order_id)
        
        self.lbl_materials_total.setText(f"<b>Всього матеріалів:</b> {calc['materials_cost']:.2f} грн")
        self.lbl_labor_total.setText(f"<b>Всього за роботу:</b> {calc['labor_cost']:.2f} грн")
        
        calc_text = f"""
<b>Деталі розрахунку:</b><br>
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━<br>
💰 Вартість матеріалів: <b>{calc['materials_cost']:.2f} грн</b><br>
👷 Вартість роботи: <b>{calc['labor_cost']:.2f} грн</b><br>
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━<br>
📊 Базова вартість: {calc['materials_cost'] + calc['labor_cost']:.2f} грн<br>
🏢 Накладні витрати ({OVERHEAD_PERCENT}%): <b>{calc['overhead']:.2f} грн</b><br>
💎 Прибуток ({PROFIT_MARGIN_PERCENT}%): <b>{calc['profit']:.2f} грн</b><br>
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━<br>
<font color='green' size='5'><b>ФІНАЛЬНА ЦІНА: {calc['total_cost']:.2f} грн</b></font>
        """
        self.lbl_calculation.setText(calc_text)

# ==================== RUN APP ====================
# ==================== RUN APP ====================
def main():
    app = QtWidgets.QApplication(sys.argv)
    win = MainWindow()
    win.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
