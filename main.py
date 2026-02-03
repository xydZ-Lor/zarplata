from __future__ import annotations

import shutil
import sys
from dataclasses import asdict
from datetime import date, datetime, timedelta
import requests
from openpyxl import Workbook
from PySide6 import QtCore, QtGui, QtWidgets

from app.db import (
    Database,
    Employee,
    calculate_entry_amount,
    format_overtime,
    parse_overtime,
)

RUS_WEEKDAYS = ["пн", "вт", "ср", "чт", "пт", "сб", "вс"]
RUS_MONTHS = [
    "Январь",
    "Февраль",
    "Март",
    "Апрель",
    "Май",
    "Июнь",
    "Июль",
    "Август",
    "Сентябрь",
    "Октябрь",
    "Ноябрь",
    "Декабрь",
]


def month_range(year: int, month: int) -> list[date]:
    current = date(year, month, 1)
    days = []
    while current.month == month:
        days.append(current)
        current += timedelta(days=1)
    return days


def format_month_label(year: int, month: int) -> str:
    return f"{RUS_MONTHS[month - 1]} {year}"


def format_currency(value: float) -> str:
    return f"{value:,.0f} руб.".replace(",", " ")


class LoginDialog(QtWidgets.QDialog):
    def __init__(self, db: Database) -> None:
        super().__init__()
        self.db = db
        self.setWindowTitle("Вход — Зарплатный проект")
        self.setFixedSize(360, 240)
        layout = QtWidgets.QVBoxLayout(self)
        layout.setContentsMargins(32, 24, 32, 24)
        title = QtWidgets.QLabel("Добро пожаловать")
        title.setObjectName("Title")
        subtitle = QtWidgets.QLabel("Войдите в систему, чтобы продолжить")
        subtitle.setObjectName("Subtitle")
        layout.addWidget(title)
        layout.addWidget(subtitle)

        self.username = QtWidgets.QLineEdit()
        self.username.setPlaceholderText("Логин")
        self.password = QtWidgets.QLineEdit()
        self.password.setPlaceholderText("Пароль")
        self.password.setEchoMode(QtWidgets.QLineEdit.Password)
        layout.addSpacing(8)
        layout.addWidget(self.username)
        layout.addWidget(self.password)
        layout.addStretch()

        self.error_label = QtWidgets.QLabel("")
        self.error_label.setObjectName("Error")
        layout.addWidget(self.error_label)

        button = QtWidgets.QPushButton("Войти")
        button.clicked.connect(self._handle_login)
        layout.addWidget(button)

    def _handle_login(self) -> None:
        username = self.username.text().strip()
        password = self.password.text().strip()
        if self.db.verify_user(username, password):
            self.accept()
            return
        self.error_label.setText("Неверный логин или пароль")


class EmployeeDialog(QtWidgets.QDialog):
    def __init__(self, employee: Employee | None = None) -> None:
        super().__init__()
        self.employee = employee
        self.setWindowTitle("Сотрудник")
        self.setModal(True)
        self.setMinimumWidth(480)
        layout = QtWidgets.QFormLayout(self)
        layout.setLabelAlignment(QtCore.Qt.AlignLeft)
        self.fields: dict[str, QtWidgets.QLineEdit] = {}
        for label, key in [
            ("Фамилия", "last_name"),
            ("Имя", "first_name"),
            ("Отчество", "middle_name"),
            ("Телефон", "phone"),
            ("Telegram ID", "telegram_id"),
            ("Ставка за выход", "rate_per_day"),
            ("Норма часов", "norm_hours"),
            ("Переработка (₽/час)", "overtime_rate"),
            ("Рейс (₽/рейс)", "trip_rate"),
        ]:
            line = QtWidgets.QLineEdit()
            if key in {"rate_per_day", "norm_hours", "overtime_rate", "trip_rate"}:
                line.setValidator(QtGui.QDoubleValidator(0, 999999, 2))
            self.fields[key] = line
            layout.addRow(label, line)
        self.status_box = QtWidgets.QComboBox()
        self.status_box.addItems(["active", "archived"])
        layout.addRow("Статус", self.status_box)

        button_box = QtWidgets.QDialogButtonBox(
            QtWidgets.QDialogButtonBox.Save | QtWidgets.QDialogButtonBox.Cancel
        )
        button_box.accepted.connect(self.accept)
        button_box.rejected.connect(self.reject)
        layout.addRow(button_box)

        if employee:
            self.fields["last_name"].setText(employee.last_name)
            self.fields["first_name"].setText(employee.first_name)
            self.fields["middle_name"].setText(employee.middle_name)
            self.fields["phone"].setText(employee.phone)
            self.fields["telegram_id"].setText(employee.telegram_id)
            self.fields["rate_per_day"].setText(str(employee.rate_per_day))
            self.fields["norm_hours"].setText(str(employee.norm_hours))
            self.fields["overtime_rate"].setText(str(employee.overtime_rate))
            self.fields["trip_rate"].setText(str(employee.trip_rate))
            self.status_box.setCurrentText(employee.status)

    def data(self) -> dict:
        def num(key: str) -> float:
            text = self.fields[key].text().strip()
            return float(text) if text else 0.0

        return {
            "last_name": self.fields["last_name"].text().strip(),
            "first_name": self.fields["first_name"].text().strip(),
            "middle_name": self.fields["middle_name"].text().strip(),
            "phone": self.fields["phone"].text().strip(),
            "telegram_id": self.fields["telegram_id"].text().strip(),
            "rate_per_day": num("rate_per_day"),
            "norm_hours": num("norm_hours"),
            "overtime_rate": num("overtime_rate"),
            "trip_rate": num("trip_rate"),
            "status": self.status_box.currentText(),
        }


class TimesheetTable(QtWidgets.QTableWidget):
    def keyPressEvent(self, event: QtGui.QKeyEvent) -> None:
        if event.key() in (QtCore.Qt.Key_Return, QtCore.Qt.Key_Enter):
            current = self.currentIndex()
            if current.isValid():
                next_row = min(current.row() + 1, self.rowCount() - 1)
                self.setCurrentCell(next_row, current.column())
            return
        if event.key() == QtCore.Qt.Key_Delete:
            for item in self.selectedItems():
                item.setText("")
            return
        super().keyPressEvent(event)


class DashboardTab(QtWidgets.QWidget):
    def __init__(self, db: Database, parent: "MainWindow") -> None:
        super().__init__()
        self.db = db
        self.parent_window = parent
        layout = QtWidgets.QVBoxLayout(self)
        header = QtWidgets.QHBoxLayout()
        self.prev_button = QtWidgets.QPushButton("←")
        self.next_button = QtWidgets.QPushButton("→")
        self.month_label = QtWidgets.QLabel()
        self.month_label.setObjectName("Title")
        self.refresh_button = QtWidgets.QPushButton("Обновить данные")
        header.addWidget(self.prev_button)
        header.addWidget(self.month_label)
        header.addWidget(self.next_button)
        header.addStretch()
        header.addWidget(self.refresh_button)
        layout.addLayout(header)

        cards = QtWidgets.QHBoxLayout()
        self.advance_card = self._build_card("Авансы (1–14)")
        self.salary_card = self._build_card("Зарплата (15–конец)")
        self.trip_card = self._build_card("Рейсы")
        cards.addWidget(self.advance_card)
        cards.addWidget(self.salary_card)
        cards.addWidget(self.trip_card)
        layout.addLayout(cards)

        layout.addSpacing(12)
        self.table = QtWidgets.QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["Сотрудник", "Часы", "Статус"])
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.verticalHeader().setVisible(False)
        self.table.setEditTriggers(QtWidgets.QAbstractItemView.NoEditTriggers)
        layout.addWidget(QtWidgets.QLabel("Часы за месяц"))
        layout.addWidget(self.table)

        self.prev_button.clicked.connect(self.parent_window.prev_month)
        self.next_button.clicked.connect(self.parent_window.next_month)
        self.refresh_button.clicked.connect(self.parent_window.refresh_all)

    def _build_card(self, title: str) -> QtWidgets.QFrame:
        frame = QtWidgets.QFrame()
        frame.setProperty("Card", True)
        layout = QtWidgets.QVBoxLayout(frame)
        label = QtWidgets.QLabel(title)
        label.setObjectName("Subtitle")
        value = QtWidgets.QLabel("0")
        value.setObjectName("CardValue")
        layout.addWidget(label)
        layout.addWidget(value)
        frame.value_label = value
        return frame

    def update_view(self, year: int, month: int) -> None:
        self.month_label.setText(format_month_label(year, month))
        entries = self.db.list_time_entries_for_month(year, month)
        employees = {emp.id: emp for emp in self.db.list_employees(include_archived=True)}
        advance_sum = 0.0
        salary_sum = 0.0
        trip_count = 0
        hours_per_employee: dict[int, float] = {emp.id: 0.0 for emp in employees.values()}

        for entry in entries:
            emp = employees.get(entry["employee_id"])
            if not emp:
                continue
            entry_date = datetime.fromisoformat(entry["entry_date"]).date()
            amount, _, trips, total_hours = calculate_entry_amount(entry, emp.norm_hours)
            if entry_date.day <= 14:
                advance_sum += amount
            else:
                salary_sum += amount
            trip_count += trips
            hours_per_employee[emp.id] += total_hours

        self.advance_card.value_label.setText(format_currency(advance_sum))
        self.salary_card.value_label.setText(format_currency(salary_sum))
        self.trip_card.value_label.setText(str(trip_count))

        rows = []
        for emp in employees.values():
            hours = hours_per_employee.get(emp.id, 0.0)
            rows.append((f"{emp.last_name} {emp.first_name}", hours, emp.status))
        rows.sort(key=lambda item: item[1], reverse=True)

        self.table.setRowCount(len(rows))
        for row_idx, (name, hours, status) in enumerate(rows):
            self.table.setItem(row_idx, 0, QtWidgets.QTableWidgetItem(name))
            self.table.setItem(row_idx, 1, QtWidgets.QTableWidgetItem(f"{hours:.1f}"))
            self.table.setItem(row_idx, 2, QtWidgets.QTableWidgetItem(status))
        self.table.resizeColumnsToContents()
        self.table.setFixedHeight(
            self.table.horizontalHeader().height()
            + sum(self.table.rowHeight(row) for row in range(self.table.rowCount()))
            + 4
        )


class EmployeesTab(QtWidgets.QWidget):
    def __init__(self, db: Database, parent: "MainWindow") -> None:
        super().__init__()
        self.db = db
        self.parent_window = parent
        self.include_archived = False
        layout = QtWidgets.QVBoxLayout(self)
        header = QtWidgets.QHBoxLayout()
        add_button = QtWidgets.QPushButton("Добавить")
        edit_button = QtWidgets.QPushButton("Редактировать")
        archive_button = QtWidgets.QPushButton("Архивировать/Восстановить")
        self.archive_toggle = QtWidgets.QCheckBox("Показать архив")
        header.addWidget(add_button)
        header.addWidget(edit_button)
        header.addWidget(archive_button)
        header.addStretch()
        header.addWidget(self.archive_toggle)
        layout.addLayout(header)

        self.table = QtWidgets.QTableWidget(0, 11)
        self.table.setHorizontalHeaderLabels(
            [
                "ID",
                "Фамилия",
                "Имя",
                "Отчество",
                "Телефон",
                "Telegram ID",
                "Ставка за выход",
                "Норма часов",
                "Переработка",
                "Рейс",
                "Статус",
            ]
        )
        self.table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)
        self.table.verticalHeader().setVisible(False)
        self.table.setSortingEnabled(True)
        self.table.setEditTriggers(
            QtWidgets.QAbstractItemView.DoubleClicked
            | QtWidgets.QAbstractItemView.SelectedClicked
        )
        layout.addWidget(self.table)

        add_button.clicked.connect(self.add_employee)
        edit_button.clicked.connect(self.edit_employee)
        archive_button.clicked.connect(self.toggle_archive)
        self.archive_toggle.stateChanged.connect(self.toggle_archive_view)
        self.table.itemChanged.connect(self.inline_update)

    def toggle_archive_view(self) -> None:
        self.include_archived = self.archive_toggle.isChecked()
        self.refresh()

    def add_employee(self) -> None:
        dialog = EmployeeDialog()
        if dialog.exec() == QtWidgets.QDialog.Accepted:
            data = dialog.data()
            if not data["last_name"] or not data["first_name"]:
                return
            self.db.upsert_employee(None, data)
            self.refresh()
            self.parent_window.refresh_all()

    def edit_employee(self) -> None:
        row = self.table.currentRow()
        if row < 0:
            return
        employee = self.table.item(row, 0).data(QtCore.Qt.UserRole)
        dialog = EmployeeDialog(employee)
        if dialog.exec() == QtWidgets.QDialog.Accepted:
            self.db.upsert_employee(employee, dialog.data())
            self.refresh()
            self.parent_window.refresh_all()

    def toggle_archive(self) -> None:
        row = self.table.currentRow()
        if row < 0:
            return
        employee: Employee = self.table.item(row, 0).data(QtCore.Qt.UserRole)
        new_status = "archived" if employee.status == "active" else "active"
        self.db.set_employee_status(employee.id, new_status)
        self.refresh()
        self.parent_window.refresh_all()

    def refresh(self) -> None:
        employees = self.db.list_employees(include_archived=self.include_archived)
        self.table.setRowCount(len(employees))
        self.table.blockSignals(True)
        for row_idx, emp in enumerate(employees):
            values = [
                emp.id,
                emp.last_name,
                emp.first_name,
                emp.middle_name,
                emp.phone,
                emp.telegram_id,
                f"{emp.rate_per_day:.0f}",
                f"{emp.norm_hours:.1f}",
                f"{emp.overtime_rate:.0f}",
                f"{emp.trip_rate:.0f}",
                emp.status,
            ]
            for col_idx, value in enumerate(values):
                item = QtWidgets.QTableWidgetItem(str(value))
                if col_idx == 0:
                    item.setData(QtCore.Qt.UserRole, emp)
                if col_idx >= 6 and col_idx <= 9:
                    item.setTextAlignment(QtCore.Qt.AlignRight | QtCore.Qt.AlignVCenter)
                self.table.setItem(row_idx, col_idx, item)
        self.table.resizeRowsToContents()
        self.table.blockSignals(False)

    def inline_update(self, item: QtWidgets.QTableWidgetItem) -> None:
        row = item.row()
        employee: Employee = self.table.item(row, 0).data(QtCore.Qt.UserRole)
        if not employee:
            return
        col = item.column()
        if col not in {6, 7, 8, 9}:
            return
        field_map = {
            6: "rate_per_day",
            7: "norm_hours",
            8: "overtime_rate",
            9: "trip_rate",
        }
        try:
            value = float(item.text().replace(",", "."))
        except ValueError:
            return
        data = asdict(employee)
        data[field_map[col]] = value
        self.db.upsert_employee(employee, data)
        self.parent_window.refresh_all()


class SalaryTab(QtWidgets.QWidget):
    def __init__(self, db: Database, parent: "MainWindow") -> None:
        super().__init__()
        self.db = db
        self.parent_window = parent
        layout = QtWidgets.QHBoxLayout(self)
        left_panel = QtWidgets.QVBoxLayout()
        right_panel = QtWidgets.QVBoxLayout()

        self.employee_table = QtWidgets.QTableWidget(0, 5)
        self.employee_table.setHorizontalHeaderLabels(
            ["ID", "Фамилия", "Имя", "Аванс", "Зарплата"]
        )
        self.employee_table.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)
        self.employee_table.verticalHeader().setVisible(False)
        self.employee_table.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectRows)
        self.employee_table.setSortingEnabled(True)
        left_panel.addWidget(QtWidgets.QLabel("Сотрудники"))
        left_panel.addWidget(self.employee_table)

        header = QtWidgets.QHBoxLayout()
        self.sheet_title = QtWidgets.QLabel("Табель")
        self.sheet_title.setObjectName("Title")
        header.addWidget(self.sheet_title)
        header.addStretch()
        self.update_prices_button = QtWidgets.QPushButton("Обновить цены")
        self.delete_month_button = QtWidgets.QPushButton("Удалить данные за месяц")
        self.export_button = QtWidgets.QPushButton("Экспорт в Excel")
        header.addWidget(self.update_prices_button)
        header.addWidget(self.delete_month_button)
        header.addWidget(self.export_button)
        right_panel.addLayout(header)

        self.timesheet = TimesheetTable(0, 4)
        self.timesheet.setHorizontalHeaderLabels(["Дата", "Выход", "Переработка", "Рейсы"])
        self.timesheet.horizontalHeader().setSectionResizeMode(QtWidgets.QHeaderView.Stretch)
        self.timesheet.verticalHeader().setVisible(False)
        right_panel.addWidget(self.timesheet)

        layout.addLayout(left_panel, 1)
        layout.addLayout(right_panel, 2)

        self.employee_table.itemSelectionChanged.connect(self.load_timesheet)
        self.timesheet.itemChanged.connect(self.save_timesheet)
        self.timesheet.cellClicked.connect(self.toggle_worked)
        self.update_prices_button.clicked.connect(self.update_prices)
        self.delete_month_button.clicked.connect(self.delete_month)
        self.export_button.clicked.connect(self.export_excel)

        self._updating_table = False

    def refresh(self, year: int, month: int) -> None:
        employees = self.db.list_employees(include_archived=False)
        entries = self.db.list_time_entries_for_month(year, month)
        by_employee: dict[int, list] = {}
        for entry in entries:
            by_employee.setdefault(entry["employee_id"], []).append(entry)

        self.employee_table.setRowCount(len(employees))
        for row_idx, emp in enumerate(employees):
            advance = 0.0
            salary = 0.0
            for entry in by_employee.get(emp.id, []):
                entry_date = datetime.fromisoformat(entry["entry_date"]).date()
                amount, _, _, _ = calculate_entry_amount(entry, emp.norm_hours)
                if entry_date.day <= 14:
                    advance += amount
                else:
                    salary += amount
            row = [
                str(emp.id),
                emp.last_name,
                emp.first_name,
                format_currency(advance),
                format_currency(salary),
            ]
            for col_idx, value in enumerate(row):
                item = QtWidgets.QTableWidgetItem(value)
                if col_idx == 0:
                    item.setData(QtCore.Qt.UserRole, emp)
                self.employee_table.setItem(row_idx, col_idx, item)
        if employees:
            self.employee_table.selectRow(0)

    def load_timesheet(self) -> None:
        items = self.employee_table.selectedItems()
        if not items:
            return
        employee: Employee = items[0].data(QtCore.Qt.UserRole)
        year, month = self.parent_window.year, self.parent_window.month
        dates = month_range(year, month)
        entries = self.db.list_time_entries(employee.id, dates[0], dates[-1])
        entry_map = {row["entry_date"]: row for row in entries}
        self.sheet_title.setText(
            f"Табель: {employee.last_name} {employee.first_name} — {format_month_label(year, month)}"
        )
        self.timesheet.setColumnHidden(3, employee.trip_rate == 0)
        self._updating_table = True
        self.timesheet.setRowCount(len(dates))
        for row_idx, day in enumerate(dates):
            weekday = RUS_WEEKDAYS[day.weekday()]
            date_label = f"{day.day:02d} {weekday}."
            entry = entry_map.get(day.isoformat())
            worked = bool(entry["worked"]) if entry else False
            overtime_minutes = entry["overtime_minutes"] if entry else 0
            trips = entry["trips"] if entry else 0

            date_item = QtWidgets.QTableWidgetItem(date_label)
            date_item.setFlags(QtCore.Qt.ItemIsSelectable | QtCore.Qt.ItemIsEnabled)
            worked_item = QtWidgets.QTableWidgetItem("Да" if worked else "")
            overtime_item = QtWidgets.QTableWidgetItem(format_overtime(overtime_minutes))
            trips_item = QtWidgets.QTableWidgetItem("" if not trips else str(trips))

            for item in [worked_item, overtime_item, trips_item]:
                item.setTextAlignment(QtCore.Qt.AlignCenter)
            if worked:
                worked_item.setBackground(QtGui.QColor("#2e7d32"))
            self.timesheet.setItem(row_idx, 0, date_item)
            self.timesheet.setItem(row_idx, 1, worked_item)
            self.timesheet.setItem(row_idx, 2, overtime_item)
            self.timesheet.setItem(row_idx, 3, trips_item)
        self._updating_table = False

    def toggle_worked(self, row: int, column: int) -> None:
        if column != 1:
            return
        item = self.timesheet.item(row, column)
        if not item:
            return
        worked = item.text().strip() == ""
        item.setText("Да" if worked else "")
        if worked:
            item.setBackground(QtGui.QColor("#2e7d32"))
        else:
            item.setBackground(QtGui.QBrush())
        self.save_timesheet(item)

    def save_timesheet(self, item: QtWidgets.QTableWidgetItem) -> None:
        if self._updating_table:
            return
        items = self.employee_table.selectedItems()
        if not items:
            return
        employee: Employee = items[0].data(QtCore.Qt.UserRole)
        row = item.row()
        year, month = self.parent_window.year, self.parent_window.month
        day = date(year, month, row + 1)
        worked = 1 if self.timesheet.item(row, 1).text().strip() else 0
        overtime_text = self.timesheet.item(row, 2).text().strip()
        trips_text = "" if self.timesheet.isColumnHidden(3) else self.timesheet.item(row, 3).text().strip()
        overtime_minutes = parse_overtime(overtime_text) if overtime_text else 0
        trips = int(trips_text) if trips_text.isdigit() else 0

        if worked == 0 and overtime_minutes == 0 and trips == 0:
            self.db.delete_time_entry(employee.id, day)
            self.parent_window.refresh_all()
            return

        self.db.upsert_time_entry(
            employee.id,
            day,
            worked,
            overtime_minutes,
            trips,
            employee.rate_per_day,
            employee.overtime_rate,
            employee.trip_rate,
        )
        self.parent_window.refresh_all()

    def update_prices(self) -> None:
        self.db.update_snapshots_for_month(self.parent_window.year, self.parent_window.month)
        self.parent_window.refresh_all()

    def delete_month(self) -> None:
        self.db.delete_time_entries_for_month(self.parent_window.year, self.parent_window.month)
        self.parent_window.refresh_all()

    def export_excel(self) -> None:
        year, month = self.parent_window.year, self.parent_window.month
        employees = self.db.list_employees(include_archived=True)
        entries = self.db.list_time_entries_for_month(year, month)
        by_employee: dict[int, list] = {}
        for entry in entries:
            by_employee.setdefault(entry["employee_id"], []).append(entry)

        wb = Workbook()
        ws = wb.active
        ws.title = "Зарплата"
        ws.append(["ID", "Фамилия", "Имя", "Аванс", "Зарплата", "Итого"])
        for emp in employees:
            advance = 0.0
            salary = 0.0
            for entry in by_employee.get(emp.id, []):
                entry_date = datetime.fromisoformat(entry["entry_date"]).date()
                amount, _, _, _ = calculate_entry_amount(entry, emp.norm_hours)
                if entry_date.day <= 14:
                    advance += amount
                else:
                    salary += amount
            total = advance + salary
            ws.append(
                [
                    emp.id,
                    emp.last_name,
                    emp.first_name,
                    format_currency(advance),
                    format_currency(salary),
                    format_currency(total),
                ]
            )
        file_path, _ = QtWidgets.QFileDialog.getSaveFileName(
            self, "Экспорт", f"salary_{year}_{month}.xlsx", "Excel (*.xlsx)"
        )
        if file_path:
            wb.save(file_path)


class SettingsTab(QtWidgets.QWidget):
    def __init__(self, db: Database, parent: "MainWindow") -> None:
        super().__init__()
        self.db = db
        self.parent_window = parent
        layout = QtWidgets.QVBoxLayout(self)

        credentials_group = QtWidgets.QGroupBox("Администратор")
        credentials_layout = QtWidgets.QFormLayout(credentials_group)
        self.login_input = QtWidgets.QLineEdit()
        self.password_input = QtWidgets.QLineEdit()
        self.password_input.setEchoMode(QtWidgets.QLineEdit.Password)
        credentials_layout.addRow("Логин", self.login_input)
        credentials_layout.addRow("Пароль", self.password_input)
        self.save_credentials_button = QtWidgets.QPushButton("Сохранить логин и пароль")
        credentials_layout.addRow(self.save_credentials_button)

        telegram_group = QtWidgets.QGroupBox("Telegram")
        telegram_layout = QtWidgets.QFormLayout(telegram_group)
        self.telegram_token = QtWidgets.QLineEdit()
        self.telegram_template_advance = QtWidgets.QTextEdit()
        self.telegram_template_salary = QtWidgets.QTextEdit()
        self.telegram_enabled = QtWidgets.QCheckBox("Уведомления включены")
        self.telegram_send_advance = QtWidgets.QPushButton("Отправить всем аванс")
        self.telegram_send_salary = QtWidgets.QPushButton("Отправить всем зарплату")
        telegram_layout.addRow("Token", self.telegram_token)
        telegram_layout.addRow("Шаблон аванса", self.telegram_template_advance)
        telegram_layout.addRow("Шаблон зарплаты", self.telegram_template_salary)
        telegram_layout.addRow(self.telegram_enabled)
        telegram_layout.addRow(self.telegram_send_advance)
        telegram_layout.addRow(self.telegram_send_salary)

        backup_group = QtWidgets.QGroupBox("Резервное копирование")
        backup_layout = QtWidgets.QVBoxLayout(backup_group)
        self.backup_button = QtWidgets.QPushButton("Сделать копию базы")
        backup_layout.addWidget(self.backup_button)

        layout.addWidget(credentials_group)
        layout.addWidget(telegram_group)
        layout.addWidget(backup_group)
        layout.addStretch()

        self.save_credentials_button.clicked.connect(self.save_credentials)
        self.backup_button.clicked.connect(self.backup_database)
        self.telegram_send_advance.clicked.connect(lambda: self.send_notifications("advance"))
        self.telegram_send_salary.clicked.connect(lambda: self.send_notifications("salary"))

        self.load_settings()

    def load_settings(self) -> None:
        user = self.db.get_primary_user()
        if user:
            self.login_input.setText(user["username"])
        self.telegram_token.setText(self.db.get_setting("telegram_token"))
        self.telegram_template_advance.setPlainText(
            self.db.get_setting("telegram_template_advance", "Ваш аванс: {amount}")
        )
        self.telegram_template_salary.setPlainText(
            self.db.get_setting("telegram_template_salary", "Ваша зарплата: {amount}")
        )
        self.telegram_enabled.setChecked(
            self.db.get_setting("telegram_enabled", "0") == "1"
        )

    def save_credentials(self) -> None:
        username = self.login_input.text().strip()
        password = self.password_input.text().strip()
        if not username or not password:
            QtWidgets.QMessageBox.warning(self, "Ошибка", "Введите логин и пароль")
            return
        self.db.update_user_credentials(username, password)
        self.db.set_setting("telegram_token", self.telegram_token.text().strip())
        self.db.set_setting(
            "telegram_template_advance", self.telegram_template_advance.toPlainText()
        )
        self.db.set_setting(
            "telegram_template_salary", self.telegram_template_salary.toPlainText()
        )
        self.db.set_setting(
            "telegram_enabled", "1" if self.telegram_enabled.isChecked() else "0"
        )
        QtWidgets.QMessageBox.information(self, "Готово", "Настройки сохранены")

    def backup_database(self) -> None:
        file_path, _ = QtWidgets.QFileDialog.getSaveFileName(
            self, "Резервная копия", "zarplata_backup.db", "Database (*.db)"
        )
        if not file_path:
            return
        shutil.copy(self.db.db_path, file_path)
        QtWidgets.QMessageBox.information(self, "Готово", "Копия сохранена")

    def send_notifications(self, kind: str) -> None:
        if self.db.get_setting("telegram_enabled", "0") != "1":
            QtWidgets.QMessageBox.warning(self, "Ошибка", "Уведомления выключены")
            return
        token = self.db.get_setting("telegram_token")
        if not token:
            QtWidgets.QMessageBox.warning(self, "Ошибка", "Укажите токен Telegram")
            return
        year, month = self.parent_window.year, self.parent_window.month
        entries = self.db.list_time_entries_for_month(year, month)
        employees = self.db.list_employees(include_archived=False)
        by_employee: dict[int, list] = {}
        for entry in entries:
            by_employee.setdefault(entry["employee_id"], []).append(entry)

        template_key = (
            "telegram_template_advance" if kind == "advance" else "telegram_template_salary"
        )
        template = self.db.get_setting(template_key)
        sent = 0
        for emp in employees:
            if not emp.telegram_id:
                continue
            amount = 0.0
            for entry in by_employee.get(emp.id, []):
                entry_date = datetime.fromisoformat(entry["entry_date"]).date()
                value, _, _, _ = calculate_entry_amount(entry, emp.norm_hours)
                if kind == "advance" and entry_date.day <= 14:
                    amount += value
                if kind == "salary" and entry_date.day > 14:
                    amount += value
            message = template.format(
                amount=format_currency(amount),
                employee=f"{emp.last_name} {emp.first_name}",
            )
            response = requests.post(
                f"https://api.telegram.org/bot{token}/sendMessage",
                json={"chat_id": emp.telegram_id, "text": message},
                timeout=10,
            )
            if response.ok:
                sent += 1
        QtWidgets.QMessageBox.information(
            self, "Готово", f"Отправлено сообщений: {sent}"
        )


class MainWindow(QtWidgets.QMainWindow):
    def __init__(self, db: Database) -> None:
        super().__init__()
        self.db = db
        self.year = date.today().year
        self.month = date.today().month
        self.setWindowTitle("Зарплатный проект")
        self.resize(1200, 720)
        self.tabs = QtWidgets.QTabWidget()
        self.dashboard_tab = DashboardTab(db, self)
        self.salary_tab = SalaryTab(db, self)
        self.employees_tab = EmployeesTab(db, self)
        self.settings_tab = SettingsTab(db, self)
        self.tabs.addTab(self.dashboard_tab, "Дашборд")
        self.tabs.addTab(self.salary_tab, "Зарплата")
        self.tabs.addTab(self.employees_tab, "Сотрудники")
        self.tabs.addTab(self.settings_tab, "Настройки")
        self.setCentralWidget(self.tabs)
        self.refresh_all()

    def refresh_all(self) -> None:
        self.dashboard_tab.update_view(self.year, self.month)
        self.employees_tab.refresh()
        self.salary_tab.refresh(self.year, self.month)

    def prev_month(self) -> None:
        if self.month == 1:
            self.month = 12
            self.year -= 1
        else:
            self.month -= 1
        self.refresh_all()

    def next_month(self) -> None:
        if self.month == 12:
            self.month = 1
            self.year += 1
        else:
            self.month += 1
        self.refresh_all()


def apply_theme(app: QtWidgets.QApplication) -> None:
    app.setStyle("Fusion")
    palette = QtGui.QPalette()
    palette.setColor(QtGui.QPalette.Window, QtGui.QColor("#0f1115"))
    palette.setColor(QtGui.QPalette.WindowText, QtGui.QColor("#e6e6e6"))
    palette.setColor(QtGui.QPalette.Base, QtGui.QColor("#1b1f24"))
    palette.setColor(QtGui.QPalette.AlternateBase, QtGui.QColor("#15181d"))
    palette.setColor(QtGui.QPalette.Text, QtGui.QColor("#f5f5f5"))
    palette.setColor(QtGui.QPalette.Button, QtGui.QColor("#1f2630"))
    palette.setColor(QtGui.QPalette.ButtonText, QtGui.QColor("#ffffff"))
    palette.setColor(QtGui.QPalette.Highlight, QtGui.QColor("#2563eb"))
    palette.setColor(QtGui.QPalette.HighlightedText, QtGui.QColor("#ffffff"))
    app.setPalette(palette)
    app.setStyleSheet(
        """
        QWidget { font-family: 'Segoe UI'; font-size: 12px; }
        QPushButton { padding: 6px 12px; border-radius: 8px; background: #1f2630; }
        QPushButton:hover { background: #2b3440; }
        QLineEdit, QTextEdit, QTableWidget { background: #1b1f24; border: 1px solid #2a2f36; border-radius: 6px; }
        QHeaderView::section { background: #1f2630; padding: 6px; border: none; }
        QTabWidget::pane { border: none; }
        QTabBar::tab { padding: 10px 16px; background: #15181d; border-radius: 8px; margin-right: 6px; }
        QTabBar::tab:selected { background: #1f2630; }
        QLabel#Title { font-size: 18px; font-weight: 600; }
        QLabel#Subtitle { font-size: 12px; color: #a0a6b2; }
        QLabel#CardValue { font-size: 20px; font-weight: 600; }
        QLabel#Error { color: #ef4444; }
        QFrame[Card="true"] { background: #15181d; border-radius: 12px; padding: 12px; }
        """
    )


def main() -> None:
    app = QtWidgets.QApplication(sys.argv)
    apply_theme(app)
    db = Database()
    login = LoginDialog(db)
    if login.exec() != QtWidgets.QDialog.Accepted:
        sys.exit(0)
    window = MainWindow(db)
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
