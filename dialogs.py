# dialogs.py
# Діалоги редагування для Clients і Materials
import pyodbc
from PyQt6 import QtWidgets

# Тепер діалоги НЕ містять власного DB_PATH/CONN_STR.
# Вони очікують, що при створенні їм передадуть функцію `conn_func`, яка повертає з'єднання:
#   dlg = ClientEditDialog(parent, client_id, conn_func=get_connection)

def fetch_one_with_conn(conn_func, query, params=()):
    conn = conn_func()
    cur = conn.cursor()
    cur.execute(query, params)
    row = cur.fetchone()
    conn.close()
    return row

class ClientEditDialog(QtWidgets.QDialog):
    def __init__(self, parent, client_id, conn_func):
        super().__init__(parent)
        self.client_id = client_id
        self.conn_func = conn_func
        self.setWindowTitle(f"Редагувати клієнта #{client_id}")
        self.resize(450, 220)
        layout = QtWidgets.QVBoxLayout(self)

        form = QtWidgets.QFormLayout()
        self.name_edit = QtWidgets.QLineEdit()
        self.phone_edit = QtWidgets.QLineEdit()
        self.email_edit = QtWidgets.QLineEdit()
        self.address_edit = QtWidgets.QLineEdit()
        form.addRow("Ім'я:", self.name_edit)
        form.addRow("Телефон:", self.phone_edit)
        form.addRow("Email:", self.email_edit)
        form.addRow("Адреса:", self.address_edit)
        layout.addLayout(form)

        btn_row = QtWidgets.QHBoxLayout()
        save_btn = QtWidgets.QPushButton("Зберегти")
        cancel_btn = QtWidgets.QPushButton("Скасувати")
        btn_row.addStretch(); btn_row.addWidget(save_btn); btn_row.addWidget(cancel_btn)
        layout.addLayout(btn_row)

        save_btn.clicked.connect(self.save)
        cancel_btn.clicked.connect(self.reject)

        self.load_data()

    def load_data(self):
        try:
            row = fetch_one_with_conn(self.conn_func, "SELECT Name, Phone, Email, Address FROM Clients WHERE ClientID=?", (self.client_id,))
            if row:
                # безпечна установка полів
                self.name_edit.setText(row[0] or "")
                self.phone_edit.setText(row[1] or "")
                self.email_edit.setText(row[2] or "")
                self.address_edit.setText(row[3] or "")
            else:
                # якщо запис не знайдено — попереджуємо, але не крашимо
                QtWidgets.QMessageBox.warning(self, "Увага", "Запис не знайдено. Можливо, він був видалений.")
                self.reject()
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Помилка завантаження", str(e))
            self.reject()

    def save(self):
        name = self.name_edit.text().strip()
        phone = self.phone_edit.text().strip()
        email = self.email_edit.text().strip()
        addr = self.address_edit.text().strip()
        if not name:
            QtWidgets.QMessageBox.warning(self, "Увага", "Ім'я обов'язкове")
            return
        try:
            conn = self.conn_func(); cur = conn.cursor()
            cur.execute("UPDATE Clients SET Name=?, Phone=?, Email=?, Address=? WHERE ClientID=?", (name, phone, email, addr, self.client_id))
            conn.commit(); conn.close()
            self.accept()
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Помилка збереження", str(e))

class MaterialEditDialog(QtWidgets.QDialog):
    def __init__(self, parent, material_id, conn_func):
        super().__init__(parent)
        self.material_id = material_id
        self.conn_func = conn_func
        self.setWindowTitle(f"Редагувати матеріал #{material_id}")
        self.resize(450, 220)
        layout = QtWidgets.QVBoxLayout(self)

        form = QtWidgets.QFormLayout()
        self.name_edit = QtWidgets.QLineEdit()
        self.unit_edit = QtWidgets.QLineEdit()
        self.price_edit = QtWidgets.QLineEdit()
        self.stock_edit = QtWidgets.QLineEdit()
        form.addRow("Назва:", self.name_edit)
        form.addRow("Одиниця:", self.unit_edit)
        form.addRow("Ціна за од.:", self.price_edit)
        form.addRow("Кількість на складі:", self.stock_edit)
        layout.addLayout(form)

        btn_row = QtWidgets.QHBoxLayout()
        save_btn = QtWidgets.QPushButton("Зберегти")
        cancel_btn = QtWidgets.QPushButton("Скасувати")
        btn_row.addStretch(); btn_row.addWidget(save_btn); btn_row.addWidget(cancel_btn)
        layout.addLayout(btn_row)

        save_btn.clicked.connect(self.save)
        cancel_btn.clicked.connect(self.reject)

        self.load_data()

    def load_data(self):
        try:
            row = fetch_one_with_conn(self.conn_func, "SELECT Name, Unit, PricePerUnit, StockQty FROM Materials WHERE MaterialID=?", (self.material_id,))
            if row:
                self.name_edit.setText(row[0] or "")
                self.unit_edit.setText(row[1] or "")
                self.price_edit.setText(str(row[2]) if row[2] is not None else "")
                self.stock_edit.setText(str(row[3]) if row[3] is not None else "")
            else:
                QtWidgets.QMessageBox.warning(self, "Увага", "Матеріал не знайдено.")
                self.reject()
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Помилка", str(e))
            self.reject()

    def save(self):
        name = self.name_edit.text().strip()
        unit = self.unit_edit.text().strip()
        try:
            price = float(self.price_edit.text().strip() or 0)
        except:
            QtWidgets.QMessageBox.warning(self, "Увага", "Невірна ціна")
            return
        try:
            stock = int(self.stock_edit.text().strip() or 0)
        except:
            QtWidgets.QMessageBox.warning(self, "Увага", "Невірний склад")
            return
        if not name:
            QtWidgets.QMessageBox.warning(self, "Увага", "Назва обов'язкова")
            return
        try:
            conn = self.conn_func(); cur = conn.cursor()
            cur.execute("UPDATE Materials SET Name=?, Unit=?, PricePerUnit=?, StockQty=? WHERE MaterialID=?", (name, unit, price, stock, self.material_id))
            conn.commit(); conn.close()
            self.accept()
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Помилка збереження", str(e))
