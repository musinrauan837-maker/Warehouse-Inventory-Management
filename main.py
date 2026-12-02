
import customtkinter as ctk
from tkinter import ttk, messagebox, filedialog
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from datetime import datetime
import database as db


# ==================================================
# SETTINGS
# ==================================================

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

BG = "#0B1120"
SIDEBAR = "#111827"
CARD = "#172235"
ACCENT = "#3B82F6"
TEXT = "#F8FAFC"
MUTED = "#94A3B8"
GREEN = "#22C55E"
RED = "#EF4444"


# ==================================================
# TRANSLATIONS
# ==================================================

T = {
    "ru": {
        "brand": "СКЛАД",
        "subtitle": "Система управления складом",
        "language": "ЯЗЫК / ТІЛ",
        "Dashboard": "Главная панель",
        "Inventory": "Оборудование",
        "Add Equipment": "Добавить оборудование",
        "Stock Movement": "Складские операции",
        "History": "История операций",
        "Logout": "Выйти",
        "Overview": "Обзор деятельности склада",
        "Equipment Types": "Виды оборудования",
        "Total Quantity": "Общее количество",
        "Low Stock Alerts": "Малый запас",
        "Total Movements": "Всего операций",
        "Recent Equipment": "Последнее оборудование",
        "Equipment": "Оборудование",
        "Inventory ID": "Инвентарный номер",
        "Category": "Категория",
        "Quantity": "Количество",
        "Location": "Местоположение",
        "Minimum": "Минимум",
        "Search": "Поиск",
        "Search equipment...": "Поиск оборудования...",
        "Edit": "Редактировать",
        "Delete": "Удалить",
        "Export Excel": "Экспорт в Excel",
        "Save": "Сохранить",
        "Cancel": "Отмена",
        "Equipment Name": "Название оборудования",
        "Inventory Number": "Инвентарный номер",
        "Minimum Quantity": "Минимальное количество",
        "Register new equipment": "Регистрация нового оборудования",
        "Edit equipment": "Редактирование оборудования",
        "Select Equipment": "Выберите оборудование",
        "Movement Type": "Тип операции",
        "Stock IN": "Поступление",
        "Stock OUT": "Выдача",
        "Note": "Примечание",
        "Optional note": "Необязательное примечание",
        "Save Movement": "Сохранить операцию",
        "Movement History": "История операций",
        "Date": "Дата",
        "Type": "Тип",
        "Username": "Логин",
        "Password": "Пароль",
        "Sign In": "Войти",
        "Demo account": "Демо-доступ: admin / admin123",
        "Analytics": "Аналитика склада",
        "Equipment by Category": "Оборудование по категориям",
        "Stock Levels": "Уровень запасов",
        "Low stock": "Малый запас",
        "In stock": "В наличии",
        "Success": "Успешно",
        "Error": "Ошибка",
        "Warning": "Предупреждение",
        "Confirm": "Подтверждение",
        "Login error": "Ошибка входа",
        "Wrong login": "Неверный логин или пароль",
        "Fill fields": "Заполните все поля",
        "Invalid number": "Введите корректное количество",
        "Negative": "Количество не может быть отрицательным",
        "Added": "Оборудование успешно добавлено",
        "Updated": "Оборудование успешно обновлено",
        "Deleted": "Оборудование удалено",
        "Delete question": "Удалить выбранное оборудование?",
        "Select row": "Сначала выберите оборудование",
        "Movement saved": "Операция успешно сохранена",
        "Not enough": "На складе недостаточно оборудования",
        "Duplicate": "Такой инвентарный номер уже существует",
        "Export success": "Excel-файл успешно сохранён",
        "No data": "Нет данных для экспорта",
        "Excel title": "Отчёт по оборудованию",
        "Incoming": "Поступление",
        "Outgoing": "Выдача",
        "No equipment": "Нет оборудования",
        "Total": "Всего",
        "Warehouse": "Склад",
    },

    "kk": {
        "brand": "ҚОЙМА",
        "subtitle": "Қойманы басқару жүйесі",
        "language": "ТІЛ / ЯЗЫК",
        "Dashboard": "Басты бет",
        "Inventory": "Жабдықтар",
        "Add Equipment": "Жабдық қосу",
        "Stock Movement": "Қойма операциялары",
        "History": "Операциялар тарихы",
        "Logout": "Шығу",
        "Overview": "Қойма қызметінің жалпы көрінісі",
        "Equipment Types": "Жабдық түрлері",
        "Total Quantity": "Жалпы саны",
        "Low Stock Alerts": "Қоры аз жабдық",
        "Total Movements": "Операциялар саны",
        "Recent Equipment": "Соңғы жабдықтар",
        "Equipment": "Жабдық",
        "Inventory ID": "Түгендеу нөмірі",
        "Category": "Санат",
        "Quantity": "Саны",
        "Location": "Орналасқан жері",
        "Minimum": "Ең аз саны",
        "Search": "Іздеу",
        "Search equipment...": "Жабдықты іздеу...",
        "Edit": "Өңдеу",
        "Delete": "Жою",
        "Export Excel": "Excel-ге экспорттау",
        "Save": "Сақтау",
        "Cancel": "Болдырмау",
        "Equipment Name": "Жабдық атауы",
        "Inventory Number": "Түгендеу нөмірі",
        "Minimum Quantity": "Ең аз саны",
        "Register new equipment": "Жаңа жабдықты тіркеу",
        "Edit equipment": "Жабдықты өңдеу",
        "Select Equipment": "Жабдықты таңдаңыз",
        "Movement Type": "Операция түрі",
        "Stock IN": "Қабылдау",
        "Stock OUT": "Беру",
        "Note": "Ескертпе",
        "Optional note": "Міндетті емес ескертпе",
        "Save Movement": "Операцияны сақтау",
        "Movement History": "Операциялар тарихы",
        "Date": "Күні",
        "Type": "Түрі",
        "Username": "Логин",
        "Password": "Құпиясөз",
        "Sign In": "Кіру",
        "Demo account": "Демо-кіру: admin / admin123",
        "Analytics": "Қойма аналитикасы",
        "Equipment by Category": "Санаттар бойынша жабдық",
        "Stock Levels": "Қоймадағы қор деңгейі",
        "Low stock": "Қоры аз",
        "In stock": "Қоймада бар",
        "Success": "Сәтті",
        "Error": "Қате",
        "Warning": "Ескерту",
        "Confirm": "Растау",
        "Login error": "Жүйеге кіру қатесі",
        "Wrong login": "Логин немесе құпиясөз қате",
        "Fill fields": "Барлық өрістерді толтырыңыз",
        "Invalid number": "Жабдық санын дұрыс енгізіңіз",
        "Negative": "Саны теріс болмауы керек",
        "Added": "Жабдық сәтті қосылды",
        "Updated": "Жабдық сәтті жаңартылды",
        "Deleted": "Жабдық жойылды",
        "Delete question": "Таңдалған жабдықты жоясыз ба?",
        "Select row": "Алдымен жабдықты таңдаңыз",
        "Movement saved": "Операция сәтті сақталды",
        "Not enough": "Қоймада жабдық жеткіліксіз",
        "Duplicate": "Мұндай түгендеу нөмірі бар",
        "Export success": "Excel файлы сәтті сақталды",
        "No data": "Экспорттау үшін деректер жоқ",
        "Excel title": "Жабдықтар туралы есеп",
        "Incoming": "Қабылдау",
        "Outgoing": "Беру",
        "No equipment": "Жабдық жоқ",
        "Total": "Барлығы",
        "Warehouse": "Қойма",
    }
}


# ==================================================
# APPLICATION
# ==================================================

class WarehouseApp(ctk.CTk):

    def __init__(self):
        super().__init__()

        self.title("Warehouse Inventory Management System")
        self.geometry("1350x850")
        self.minsize(1100, 700)
        self.configure(fg_color=BG)

        db.initialize_database()

        self.lang = "ru"
        self.logged_in = False
        self.current_page = "Dashboard"
        self.role = None

        self.show_login()

    def tr(self, key):
        return T[self.lang].get(key, key)

    def clear_window(self):
        for widget in self.winfo_children():
            widget.destroy()

    def notify(self, key, message):
        messagebox.showinfo(self.tr(key), self.tr(message))

    def show_error(self, message):
        messagebox.showerror(self.tr("Error"), self.tr(message))

    # ==================================================
    # LOGIN
    # ==================================================

    def show_login(self):
        self.clear_window()

        container = ctk.CTkFrame(
            self,
            fg_color=BG,
            corner_radius=0
        )
        container.pack(fill="both", expand=True)

        card = ctk.CTkFrame(
            container,
            width=430,
            height=540,
            fg_color=CARD,
            corner_radius=22
        )
        card.place(relx=0.5, rely=0.5, anchor="center")
        card.pack_propagate(False)

        ctk.CTkLabel(
            card,
            text="📦 " + self.tr("brand"),
            font=("Arial", 32, "bold"),
            text_color=TEXT
        ).pack(pady=(45, 5))

        ctk.CTkLabel(
            card,
            text=self.tr("subtitle"),
            text_color=MUTED,
            font=("Arial", 13)
        ).pack(pady=(0, 30))

        ctk.CTkLabel(
            card,
            text=self.tr("language"),
            text_color=MUTED
        ).pack(pady=(5, 5))

        language = ctk.CTkSegmentedButton(
            card,
            values=["Русский", "Қазақша"],
            command=self.login_language
        )
        language.pack(pady=5)
        language.set("Русский" if self.lang == "ru" else "Қазақша")

        self.username_entry = ctk.CTkEntry(
            card,
            width=320,
            height=45,
            placeholder_text=self.tr("Username")
        )
        self.username_entry.pack(pady=(25, 10))

        self.password_entry = ctk.CTkEntry(
            card,
            width=320,
            height=45,
            placeholder_text=self.tr("Password"),
            show="*"
        )
        self.password_entry.pack(pady=10)

        ctk.CTkButton(
            card,
            text=self.tr("Sign In"),
            width=320,
            height=45,
            fg_color=ACCENT,
            hover_color="#2563EB",
            command=self.login
        ).pack(pady=25)

        ctk.CTkLabel(
            card,
            text=self.tr("Demo account"),
            text_color=MUTED,
            font=("Arial", 12)
        ).pack(pady=5)

    def login_language(self, selected):
        self.lang = "kk" if selected == "Қазақша" else "ru"
        self.show_login()

    def login(self):
        username = self.username_entry.get().strip()
        password = self.password_entry.get()

        role = db.verify_login(username, password)

        if role:
            self.role = role
            self.logged_in = True
            self.show_main()
        else:
            messagebox.showerror(
                self.tr("Login error"),
                self.tr("Wrong login")
            )

    # ==================================================
    # MAIN LAYOUT
    # ==================================================

    def show_main(self):
        self.clear_window()

        self.sidebar = ctk.CTkFrame(
            self,
            width=245,
            fg_color=SIDEBAR,
            corner_radius=0
        )
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        ctk.CTkLabel(
            self.sidebar,
            text="📦 " + self.tr("brand"),
            font=("Arial", 25, "bold"),
            text_color=TEXT
        ).pack(pady=(35, 5))

        ctk.CTkLabel(
            self.sidebar,
            text=self.tr("subtitle"),
            font=("Arial", 11),
            text_color=MUTED
        ).pack(pady=(0, 25))

        ctk.CTkLabel(
            self.sidebar,
            text=self.tr("language"),
            font=("Arial", 11, "bold"),
            text_color=MUTED
        ).pack(pady=(0, 8))

        language = ctk.CTkSegmentedButton(
            self.sidebar,
            values=["Русский", "Қазақша"],
            command=self.change_language
        )
        language.pack(padx=15, pady=(0, 25), fill="x")
        language.set("Русский" if self.lang == "ru" else "Қазақша")

        menu = [
            ("▦", "Dashboard"),
            ("▤", "Inventory"),
            ("＋", "Add Equipment"),
            ("⇄", "Stock Movement"),
            ("◷", "History")
        ]

        for icon, page in menu:
            ctk.CTkButton(
                self.sidebar,
                text=f"{icon}    {self.tr(page)}",
                anchor="w",
                height=46,
                corner_radius=10,
                fg_color="transparent",
                hover_color="#263449",
                text_color=TEXT,
                font=("Arial", 13),
                command=lambda p=page: self.navigate(p)
            ).pack(fill="x", padx=14, pady=4)

        ctk.CTkLabel(
            self.sidebar,
            text=self.tr("SYSTEM"),
            text_color=MUTED,
            font=("Arial", 10, "bold")
        ).pack(anchor="w", padx=25, pady=(35, 10))

        ctk.CTkButton(
            self.sidebar,
            text="↪    " + self.tr("Logout"),
            anchor="w",
            height=45,
            fg_color="transparent",
            hover_color="#263449",
            text_color="#F87171",
            command=self.show_login
        ).pack(fill="x", padx=14, pady=15, side="bottom")

        self.content = ctk.CTkFrame(
            self,
            fg_color=BG,
            corner_radius=0
        )
        self.content.pack(
            side="right",
            fill="both",
            expand=True
        )

        self.navigate(self.current_page)

    def change_language(self, selected):
        self.lang = "kk" if selected == "Қазақша" else "ru"
        self.show_main()

    def navigate(self, page):
        self.current_page = page

        for widget in self.content.winfo_children():
            widget.destroy()

        if page == "Dashboard":
            self.show_dashboard()
        elif page == "Inventory":
            self.show_inventory()
        elif page == "Add Equipment":
            self.show_add_equipment()
        elif page == "Stock Movement":
            self.show_stock_movement()
        elif page == "History":
            self.show_history()

    # ==================================================
    # HEADER
    # ==================================================

    def header(self, title, subtitle):
        frame = ctk.CTkFrame(
            self.content,
            fg_color="transparent"
        )
        frame.pack(fill="x", padx=35, pady=(30, 15))

        ctk.CTkLabel(
            frame,
            text=title,
            font=("Arial", 28, "bold"),
            text_color=TEXT
        ).pack(anchor="w")

        ctk.CTkLabel(
            frame,
            text=subtitle,
            font=("Arial", 12),
            text_color=MUTED
        ).pack(anchor="w", pady=5)

    # ==================================================
    # STATISTICS CARDS
    # ==================================================

    def statistics_cards(self, parent):
        stats = db.get_statistics()

        data = [
            ("Equipment Types", stats["items"], "▤", ACCENT),
            ("Total Quantity", stats["quantity"], "📦", GREEN),
            ("Low Stock Alerts", stats["low_stock"], "⚠", RED),
            ("Total Movements", stats["movements"], "⇄", "#A78BFA")
        ]

        container = ctk.CTkFrame(
            parent,
            fg_color="transparent"
        )
        container.pack(fill="x", padx=25, pady=10)

        for title, value, icon, color in data:
            card = ctk.CTkFrame(
                container,
                fg_color=CARD,
                corner_radius=15,
                height=130
            )
            card.pack(
                side="left",
                fill="both",
                expand=True,
                padx=8
            )
            card.pack_propagate(False)

            ctk.CTkLabel(
                card,
                text=icon,
                font=("Arial", 23),
                text_color=color
            ).pack(anchor="w", padx=18, pady=(15, 0))

            ctk.CTkLabel(
                card,
                text=str(value),
                font=("Arial", 26, "bold"),
                text_color=TEXT
            ).pack(anchor="w", padx=18)

            ctk.CTkLabel(
                card,
                text=self.tr(title),
                font=("Arial", 11),
                text_color=MUTED
            ).pack(anchor="w", padx=18)

    # ==================================================
    # TABLE CREATION
    # ==================================================

    def create_table(self, parent, columns, rows, height=12):
        style = ttk.Style()
        style.theme_use("clam")

        style.configure(
            "Treeview",
            background=CARD,
            foreground=TEXT,
            fieldbackground=CARD,
            rowheight=36,
            borderwidth=0,
            font=("Arial", 10)
        )

        style.configure(
            "Treeview.Heading",
            background="#263449",
            foreground="#FFFFFF",
            font=("Arial", 10, "bold"),
            relief="flat"
        )

        style.map(
            "Treeview",
            background=[("selected", "#2563EB")],
            foreground=[("selected", "#FFFFFF")]
        )

        wrapper = ctk.CTkFrame(
            parent,
            fg_color="transparent"
        )
        wrapper.pack(
            fill="both",
            expand=True,
            padx=15,
            pady=10
        )

        tree = ttk.Treeview(
            wrapper,
            columns=[column[0] for column in columns],
            show="headings",
            height=height
        )

        for key, label, width in columns:
            tree.heading(key, text=label)
            tree.column(
                key,
                width=width,
                minwidth=55,
                anchor="center"
            )

        scrollbar = ttk.Scrollbar(
            wrapper,
            orient="vertical",
            command=tree.yview
        )

        tree.configure(yscrollcommand=scrollbar.set)

        tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        for row in rows:
            tree.insert(
                "",
                "end",
                values=[row[key] for key, _, _ in columns]
            )

        return tree

    # ==================================================
    # DASHBOARD
    # ==================================================

    def show_dashboard(self):
        self.header(
            self.tr("Dashboard"),
            self.tr("Overview")
        )

        self.statistics_cards(self.content)

        table_card = ctk.CTkFrame(
            self.content,
            fg_color=CARD,
            corner_radius=15
        )
        table_card.pack(
            fill="both",
            expand=True,
            padx=33,
            pady=(15, 10)
        )

        ctk.CTkLabel(
            table_card,
            text=self.tr("Recent Equipment"),
            font=("Arial", 18, "bold"),
            text_color=TEXT
        ).pack(anchor="w", padx=20, pady=15)

        columns = [
            ("name", self.tr("Equipment"), 210),
            ("inventory_number", self.tr("Inventory ID"), 140),
            ("category", self.tr("Category"), 140),
            ("quantity", self.tr("Quantity"), 100),
            ("location", self.tr("Location"), 160)
        ]

        self.create_table(
            table_card,
            columns,
            db.get_all_equipment()[:7],
            height=6
        )

        chart_card = ctk.CTkFrame(
            self.content,
            fg_color=CARD,
            corner_radius=15
        )
        chart_card.pack(
            fill="both",
            expand=True,
            padx=33,
            pady=(5, 25)
        )

        ctk.CTkLabel(
            chart_card,
            text=self.tr("Analytics"),
            font=("Arial", 18, "bold"),
            text_color=TEXT
        ).pack(anchor="w", padx=20, pady=12)

        self.create_chart(chart_card)

    def create_chart(self, parent):
        items = db.get_all_equipment()

        categories = {}

        for item in items:
            category = item["category"]
            categories[category] = (
                categories.get(category, 0) + item["quantity"]
            )

        figure = Figure(
            figsize=(7, 2.3),
            dpi=90,
            facecolor=CARD
        )

        ax = figure.add_subplot(111)
        ax.set_facecolor(CARD)

        if categories:
            ax.bar(
                list(categories.keys()),
                list(categories.values()),
                color="#3B82F6",
                width=0.6
            )
        else:
            ax.text(
                0.5, 0.5,
                self.tr("No equipment"),
                ha="center",
                va="center",
                color="white",
                transform=ax.transAxes
            )

        ax.set_title(
            self.tr("Equipment by Category"),
            color="white",
            fontsize=11
        )

        ax.tick_params(
            axis="x",
            colors="white",
            rotation=15,
            labelsize=8
        )

        ax.tick_params(axis="y", colors="white")
        ax.spines["bottom"].set_color("#475569")
        ax.spines["left"].set_color("#475569")
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)

        figure.tight_layout()

        canvas = FigureCanvasTkAgg(
            figure,
            master=parent
        )
        canvas.draw()
        canvas.get_tk_widget().pack(
            fill="both",
            expand=True,
            padx=15,
            pady=5
        )

    # ==================================================
    # INVENTORY
    # ==================================================

    def show_inventory(self):
        self.header(
            self.tr("Inventory"),
            self.tr("Overview")
        )

        toolbar = ctk.CTkFrame(
            self.content,
            fg_color="transparent"
        )
        toolbar.pack(fill="x", padx=35, pady=10)

        search = ctk.CTkEntry(
            toolbar,
            width=300,
            height=40,
            placeholder_text=self.tr("Search equipment...")
        )
        search.pack(side="left", padx=(0, 10))

        card = ctk.CTkFrame(
            self.content,
            fg_color=CARD,
            corner_radius=15
        )
        card.pack(
            fill="both",
            expand=True,
            padx=33,
            pady=15
        )

        columns = [
            ("id", "ID", 50),
            ("name", self.tr("Equipment"), 190),
            ("inventory_number", self.tr("Inventory ID"), 130),
            ("category", self.tr("Category"), 120),
            ("location", self.tr("Location"), 130),
            ("quantity", self.tr("Quantity"), 80),
            ("min_quantity", self.tr("Minimum"), 80)
        ]

        self.inventory_table = self.create_table(
            card,
            columns,
            db.get_all_equipment(),
            height=15
        )

        def refresh():
            for row in self.inventory_table.get_children():
                self.inventory_table.delete(row)

            for item in db.get_all_equipment(search.get()):
                self.inventory_table.insert(
                    "",
                    "end",
                    values=[item[key] for key, _, _ in columns]
                )

        ctk.CTkButton(
            toolbar,
            text=self.tr("Search"),
            width=100,
            command=refresh
        ).pack(side="left")

        ctk.CTkButton(
            toolbar,
            text=self.tr("Export Excel"),
            width=140,
            fg_color=GREEN,
            hover_color="#16A34A",
            command=self.export_excel
        ).pack(side="right", padx=5)

        ctk.CTkButton(
            toolbar,
            text=self.tr("Delete"),
            width=100,
            fg_color=RED,
            hover_color="#B91C1C",
            command=self.delete_selected
        ).pack(side="right", padx=5)

        ctk.CTkButton(
            toolbar,
            text=self.tr("Edit"),
            width=110,
            command=self.edit_selected
        ).pack(side="right", padx=5)

    def get_selected_id(self):
        selected = self.inventory_table.selection()

        if not selected:
            messagebox.showwarning(
                self.tr("Warning"),
                self.tr("Select row")
            )
            return None

        values = self.inventory_table.item(
            selected[0]
        )["values"]

        return values[0]

    def delete_selected(self):
        equipment_id = self.get_selected_id()

        if equipment_id is None:
            return

        if messagebox.askyesno(
            self.tr("Confirm"),
            self.tr("Delete question")
        ):
            db.delete_equipment(equipment_id)
            self.navigate("Inventory")

    # ==================================================
    # ADD / EDIT EQUIPMENT
    # ==================================================

    def show_add_equipment(self):
        self.equipment_form(edit_id=None)

    def edit_selected(self):
        equipment_id = self.get_selected_id()

        if equipment_id is not None:
            self.equipment_form(edit_id=equipment_id)

    def equipment_form(self, edit_id=None):
        editing = edit_id is not None

        item = (
            db.get_equipment_by_id(edit_id)
            if editing else None
        )

        if editing and item is None:
            self.show_error("No equipment")
            return

        self.header(
            self.tr("Edit equipment") if editing
            else self.tr("Add Equipment"),
            self.tr("Register new equipment")
        )

        form = ctk.CTkFrame(
            self.content,
            fg_color=CARD,
            corner_radius=15
        )
        form.pack(
            padx=35,
            pady=15,
            anchor="nw",
            fill="x"
        )

        fields = {}

        field_data = [
            ("Equipment Name", "name"),
            ("Inventory Number", "inventory_number"),
            ("Category", "category"),
            ("Location", "location"),
            ("Quantity", "quantity"),
            ("Minimum Quantity", "min_quantity")
        ]

        for label, key in field_data:
            ctk.CTkLabel(
                form,
                text=self.tr(label),
                text_color=MUTED
            ).pack(
                anchor="w",
                padx=25,
                pady=(12, 3)
            )

            entry = ctk.CTkEntry(
                form,
                width=420,
                height=40
            )
            entry.pack(anchor="w", padx=25)

            if item is not None:
                entry.insert(0, str(item[key]))

            fields[key] = entry

        def save():
            try:
                name = fields["name"].get().strip()
                number = fields["inventory_number"].get().strip()
                category = fields["category"].get().strip()
                location = fields["location"].get().strip()

                if not all([name, number, category, location]):
                    self.show_error("Fill fields")
                    return

                quantity = int(fields["quantity"].get())
                minimum = int(fields["min_quantity"].get())

                if quantity < 0 or minimum < 0:
                    self.show_error("Negative")
                    return

                if editing:
                    db.update_equipment(
                        edit_id,
                        name,
                        number,
                        category,
                        location,
                        quantity,
                        minimum
                    )
                    self.notify("Success", "Updated")
                else:
                    db.add_equipment(
                        name,
                        number,
                        category,
                        location,
                        quantity,
                        minimum
                    )
                    self.notify("Success", "Added")

                self.navigate("Inventory")

            except ValueError as error:
                if "unique" in str(error).lower():
                    self.show_error("Duplicate")
                else:
                    self.show_error("Invalid number")

            except Exception:
                self.show_error("Duplicate")

        ctk.CTkButton(
            form,
            text=self.tr("Save"),
            width=200,
            height=43,
            command=save
        ).pack(anchor="w", padx=25, pady=25)

    # ==================================================
    # STOCK MOVEMENT
    # ==================================================

    def show_stock_movement(self):
        self.header(
            self.tr("Stock Movement"),
            self.tr("Overview")
        )

        form = ctk.CTkFrame(
            self.content,
            fg_color=CARD,
            corner_radius=15
        )
        form.pack(
            padx=35,
            pady=15,
            anchor="nw",
            fill="x"
        )

        items = db.get_all_equipment()

        item_map = {
            f'{item["inventory_number"]} — {item["name"]}': item["id"]
            for item in items
        }

        ctk.CTkLabel(
            form,
            text=self.tr("Select Equipment"),
            text_color=MUTED
        ).pack(anchor="w", padx=25, pady=(20, 5))

        item_select = ctk.CTkOptionMenu(
            form,
            values=list(item_map.keys()) or [self.tr("No equipment")],
            width=420
        )
        item_select.pack(anchor="w", padx=25)

        ctk.CTkLabel(
            form,
            text=self.tr("Movement Type"),
            text_color=MUTED
        ).pack(anchor="w", padx=25, pady=(18, 5))

        type_options = [
            self.tr("Stock IN"),
            self.tr("Stock OUT")
        ]

        movement_select = ctk.CTkOptionMenu(
            form,
            values=type_options,
            width=250
        )
        movement_select.pack(anchor="w", padx=25)

        ctk.CTkLabel(
            form,
            text=self.tr("Quantity"),
            text_color=MUTED
        ).pack(anchor="w", padx=25, pady=(18, 5))

        quantity_entry = ctk.CTkEntry(
            form,
            width=300,
            height=40,
            placeholder_text=self.tr("Quantity")
        )
        quantity_entry.pack(anchor="w", padx=25)

        ctk.CTkLabel(
            form,
            text=self.tr("Note"),
            text_color=MUTED
        ).pack(anchor="w", padx=25, pady=(18, 5))

        note_entry = ctk.CTkEntry(
            form,
            width=420,
            height=40,
            placeholder_text=self.tr("Optional note")
        )
        note_entry.pack(anchor="w", padx=25)

        def save_movement():
            try:
                selected = item_select.get()

                if selected not in item_map:
                    self.show_error("No equipment")
                    return

                quantity = int(quantity_entry.get())

                movement_type = (
                    "IN"
                    if movement_select.get() == self.tr("Stock IN")
                    else "OUT"
                )

                db.make_movement(
                    item_map[selected],
                    movement_type,
                    quantity,
                    note_entry.get().strip()
                )

                self.notify("Success", "Movement saved")
                self.navigate("Dashboard")

            except ValueError as error:
                if "enough" in str(error).lower():
                    self.show_error("Not enough")
                else:
                    self.show_error("Invalid number")

        ctk.CTkButton(
            form,
            text=self.tr("Save Movement"),
            width=220,
            height=43,
            command=save_movement
        ).pack(anchor="w", padx=25, pady=25)

    # ==================================================
    # HISTORY
    # ==================================================

    def show_history(self):
        self.header(
            self.tr("Movement History"),
            self.tr("Overview")
        )

        card = ctk.CTkFrame(
            self.content,
            fg_color=CARD,
            corner_radius=15
        )
        card.pack(
            fill="both",
            expand=True,
            padx=33,
            pady=15
        )

        movements = db.get_movements()

        columns = [
            ("id", "ID", 50),
            ("equipment_name", self.tr("Equipment"), 180),
            ("inventory_number", self.tr("Inventory ID"), 130),
            ("movement_type", self.tr("Type"), 100),
            ("quantity", self.tr("Quantity"), 90),
            ("note", self.tr("Note"), 180),
            ("created_at", self.tr("Date"), 160)
        ]

        translated_movements = []

        for movement in movements:
            row = dict(movement)
            row["movement_type"] = (
                self.tr("Incoming")
                if row["movement_type"] == "IN"
                else self.tr("Outgoing")
            )
            translated_movements.append(row)

        self.create_table(
            card,
            columns,
            translated_movements,
            height=18
        )

    # ==================================================
    # EXCEL EXPORT
    # ==================================================

    def export_excel(self):
        items = db.get_all_equipment()

        if not items:
            self.show_error("No data")
            return

        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile="warehouse_report.xlsx"
        )

        if not path:
            return

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Warehouse"

        sheet.merge_cells("A1:G1")
        sheet["A1"] = self.tr("Excel title")
        sheet["A1"].font = Font(
            bold=True,
            size=16,
            color="FFFFFF"
        )
        sheet["A1"].fill = PatternFill(
            "solid",
            fgColor="172235"
        )
        sheet["A1"].alignment = Alignment(
            horizontal="center"
        )

        headers = [
            "ID",
            self.tr("Equipment"),
            self.tr("Inventory ID"),
            self.tr("Category"),
            self.tr("Location"),
            self.tr("Quantity"),
            self.tr("Minimum")
        ]

        for column, header in enumerate(headers, 1):
            cell = sheet.cell(
                row=3,
                column=column,
                value=header
            )
            cell.font = Font(
                bold=True,
                color="FFFFFF"
            )
            cell.fill = PatternFill(
                "solid",
                fgColor="2563EB"
            )
            cell.alignment = Alignment(
                horizontal="center"
            )

        for row_index, item in enumerate(items, 4):
            values = [
                item["id"],
                item["name"],
                item["inventory_number"],
                item["category"],
                item["location"],
                item["quantity"],
                item["min_quantity"]
            ]

            for column, value in enumerate(values, 1):
                sheet.cell(
                    row=row_index,
                    column=column,
                    value=value
                )

        widths = [10, 25, 20, 20, 22, 15, 15]

        for index, width in enumerate(widths, 1):
            sheet.column_dimensions[
                chr(64 + index)
            ].width = width

        sheet.freeze_panes = "A4"
        sheet.auto_filter.ref = f"A3:G{len(items) + 3}"

        workbook.save(path)

        self.notify("Success", "Export success")


# ==================================================
# RUN APPLICATION
# ==================================================

if __name__ == "__main__":
    app = WarehouseApp()
    app.mainloop()
