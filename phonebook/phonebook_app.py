import os  # работа с путями и файлами
import re  # регулярные выражения для телефонов, ФИО и обращений
from datetime import date, datetime  # работа с датами и расчёт возраста
import tkinter as tk  # графический интерфейс Tkinter
from tkinter import ttk, filedialog, messagebox  # виджеты и диалоговые окна
import pandas as pd  # чтение Excel и выгрузка CSV
from PIL import Image, ImageTk  # загрузка иконки из файла


def locate_icon(filename="phone_icon.png"):  # поиск файла иконки рядом со скриптом или в phonebook
    base_dir = os.path.dirname(os.path.abspath(__file__)) if "__file__" in globals() else os.getcwd()
    paths = [
        filename,
        os.path.join(base_dir, filename),
        os.path.join("phonebook", filename),
        os.path.join(base_dir, "phonebook", filename),
    ]
    for p in paths:
        if os.path.exists(p):
            return p
    return None


def extract_phone_11(raw_val):  # нормализация номера к 11 цифрам (начинающимся с 7)
    if raw_val is None or pd.isna(raw_val):
        return ""
    s = str(raw_val).strip()
    if not s:
        return ""
    if s.endswith(".0"):
        s = s[:-2]
    digits = re.sub(r"\D", "", s)
    if len(digits) == 11 and digits[0] in ("7", "8"):
        return "7" + digits[1:]
    if len(digits) == 10 and digits[0] == "9":
        return "7" + digits
    return ""


def format_rus_phone(d11):  # вывод номера в формате +7 XXX XXX-XX-XX
    return f"+7 {d11[1:4]} {d11[4:7]}-{d11[7:9]}-{d11[9:11]}"


def parse_phone_entry(raw_val):  # проверка телефона по правилу 2
    if pd.isna(raw_val) or str(raw_val).strip() == "":
        return "", ""
    raw_txt = str(raw_val).strip()
    if raw_txt.endswith(".0"):
        raw_txt = raw_txt[:-2]
    d11 = extract_phone_11(raw_txt)
    if d11:
        return format_rus_phone(d11), ""
    return raw_txt, f"номер «{raw_txt}» нельзя привести к формату +7"


def is_family_record(fio_text, phones_count):  # правило 6: несколько номеров или два человека в ФИО
    if phones_count > 1:
        return True
    if not fio_text:
        return False
    low = fio_text.lower()
    if re.search(r"\s+и\s+", low):
        return True
    tokens = re.findall(r"[а-яёa-z]+", low)
    return len(tokens) >= 6


def detect_gender_from_fio(fio_text):  # правило 4: пол по отчеству, затем по фамилии и имени
    if not fio_text:
        return ""
    parts = re.findall(r"[А-ЯЁA-Za-z-]+", fio_text)
    if len(parts) >= 3:
        patr = parts[2].lower()
        if patr.endswith(("вна", "чна", "шна", "овна", "евна", "ична", "инична", "кызы", "ова")):
            return "Ж"
        if patr.endswith(("вич", "тич", "мич", "ович", "евич", "ич", "оглы", "уулу", "улы", "ов")):
            return "М"
    surname = parts[0].lower() if parts else ""
    if surname.endswith(("ова", "ева", "ёва", "ина", "ына", "ая", "яя", "ская", "цкая")):
        return "Ж"
    if surname.endswith(("ов", "ев", "ёв", "ин", "ын", "ий", "ой", "ый", "ский", "цкий")):
        return "М"
    if len(parts) >= 2:
        given_name = parts[1].lower()
        male_a = {"никита", "илья", "фома", "кузьма", "лука", "савва"}
        males = {
            "александр", "алексей", "андрей", "анатолий", "антон", "антоний",
            "артём", "артем", "борис", "вадим", "валентин", "валерий", "василий",
            "виктор", "владимир", "владислав", "вячеслав", "геннадий", "георгий",
            "григорий", "дмитрий", "евгений", "егор", "иван", "игорь", "илья",
            "казбек", "кирилл", "константин", "лев", "леонид", "максим", "михаил",
            "никита", "николай", "олег", "павел", "пётр", "петр", "роман",
            "руслан", "сергей", "станислав", "степан", "тимофей", "фёдор", "федор",
            "юрий", "ярослав"
        } | male_a
        females = {
            "александра", "алёна", "алена", "алина", "алла", "альмира", "анастасия",
            "ангелина", "анна", "антонина", "валентина", "валерия", "вера", "вероника",
            "виктория", "галина", "дарья", "диляра", "екатерина", "елена", "елизавета",
            "жанна", "зоя", "инна", "ирина", "карина", "кристина", "ксения", "лариса",
            "любовь", "людмила", "маргарита", "марина", "мария", "марианна", "марзият",
            "надежда", "наталья", "нина", "оксана", "олеся", "ольга", "полина",
            "раиса", "регина", "светлана", "софья", "софия", "тамара", "татьяна",
            "ульяна", "фаина", "юлия", "яна"
        }
        if given_name in males:
            return "М"
        if given_name in females:
            return "Ж"
        if given_name.endswith(("а", "я")) and given_name not in male_a:
            return "Ж"
    return ""


def get_decade_label(years):  # правило 7: группировка возраста по десятилетиям
    start_decade = (years // 10) * 10
    return f"{start_decade}-{start_decade + 9}"


def parse_birthday_value(raw_birth):  # правило 3: чтение даты в разных форматах и проверка года 1900..текущий
    if raw_birth is None or pd.isna(raw_birth):
        return None
    if isinstance(raw_birth, datetime):
        parsed = raw_birth.date()
    elif isinstance(raw_birth, date):
        parsed = raw_birth
    else:
        txt = str(raw_birth).strip()
        if not txt:
            return None
        fmts = ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y", "%d.%m.%y", "%Y-%m-%d %H:%M:%S")
        parsed = None
        for fmt in fmts:
            try:
                parsed = datetime.strptime(txt, fmt).date()
                break
            except ValueError:
                continue
        if parsed is None:
            try:
                parsed = pd.to_datetime(txt, errors="raise").date()
            except Exception:
                return None
    if 1900 <= parsed.year <= date.today().year:
        return parsed
    return None


def eval_age_and_decade(raw_birth):  # вычисление возраста, десятилетия и замечаний по дате
    if raw_birth is None or pd.isna(raw_birth) or str(raw_birth).strip() == "":
        return None, "нет данных", [("Дата рождения", "дата не указана")]
    bday = parse_birthday_value(raw_birth)
    if bday is None:
        return None, "нет данных", [("Дата рождения", f"ошибка в дате «{str(raw_birth).strip()[:20]}»")]
    today = date.today()
    years = today.year - bday.year - ((today.month, today.day) < (bday.month, bday.day))
    if years < 0 or years > 120:
        return None, "нет данных", [("Дата рождения", f"некорректный возраст ({years})")]
    return years, get_decade_label(years), []


def link_support_messages(client_id, fio_text, phones_list, msg_pool):  # правило 5: привязка по номеру, иначе по фамилии
    matched_msgs = []
    id_token = str(client_id).strip()
    surname = (fio_text or "").strip().split()[0].lower() if (fio_text or "").strip() else ""
    valid_phones = {extract_phone_11(p) for p in phones_list if extract_phone_11(p)}

    for msg in msg_pool:
        msg_low = msg.lower()
        by_phone = False
        for chunk in re.findall(r"\d[\d\s()\-]{8,}\d", msg):
            if extract_phone_11(chunk) in valid_phones:
                by_phone = True
                break
        if not by_phone and valid_phones:
            only_digits = re.sub(r"\D", "", msg)
            if any(num in only_digits for num in valid_phones):
                by_phone = True

        by_surname = bool(
            surname and len(surname) >= 2 and re.search(rf"(?<![а-яё]){re.escape(surname)}(?![а-яё])", msg_low)
        )
        by_id = bool(id_token and re.search(rf"\b{re.escape(id_token)}\b", msg))

        if (by_phone or by_surname or by_id) and msg not in matched_msgs:
            matched_msgs.append(msg)
    return " | ".join(matched_msgs)


class SubscriberWorkspaceApp:  # интерфейс с левым боковым меню и тёплой светлой темой
    PALETTE = {
        "sidebar_bg": "#182635",
        "sidebar_hover": "#24374B",
        "sidebar_active": "#C86D3B",
        "sidebar_text": "#F1F5F9",
        "sidebar_muted": "#94A3B8",
        "main_bg": "#F6F3EE",
        "surface": "#FFFFFF",
        "surface_alt": "#FBF9F5",
        "ink": "#1E242B",
        "muted": "#5E6975",
        "accent": "#C86D3B",
        "accent_hover": "#A85527",
        "border": "#DDD6CC",
        "warn_bg": "#FDF3E7",
        "warn_fg": "#8A3E0E",
        "bar_age": "#2B6CB0",
        "bar_cat": "#C86D3B",
    }

    def __init__(self, root):
        self.root = root
        self.root.title("Абоненты и обращения — рабочее место")
        self.root.geometry("1300x760")
        self.root.minsize(1000, 620)
        self.root.configure(bg=self.PALETTE["main_bg"])

        self.records = []
        self.nav_buttons = {}
        self.screens = {}
        self.icon_window_ref = None
        self.icon_sidebar_ref = None
        self._age_chart_data = {}
        self._cat_chart_data = {}

        self._init_icon()
        self._init_styles()
        self._build_layout()
        self._switch_screen("directory")
        self._autoload_sources()

    def _init_icon(self):
        icon_path = locate_icon("phone_icon.png")
        if not icon_path:
            return
        try:
            img = Image.open(icon_path).convert("RGBA")
            self.icon_window_ref = ImageTk.PhotoImage(img.resize((32, 32), Image.Resampling.LANCZOS))
            self.root.iconphoto(False, self.icon_window_ref)
            self.icon_sidebar_ref = ImageTk.PhotoImage(img.resize((34, 34), Image.Resampling.LANCZOS))
        except Exception:
            self.icon_window_ref = None
            self.icon_sidebar_ref = None

    def _init_styles(self):
        p = self.PALETTE
        st = ttk.Style()
        try:
            st.theme_use("clam")
        except Exception:
            pass

        st.configure(".", background=p["main_bg"], foreground=p["ink"], font=("Segoe UI", 10))
        st.configure("Panel.TFrame", background=p["surface"], relief="solid", borderwidth=1)
        st.configure("Plain.TFrame", background=p["main_bg"])
        st.configure("Inner.TFrame", background=p["surface"])
        st.configure("TLabel", background=p["surface"], foreground=p["ink"], font=("Segoe UI", 10))
        st.configure("ScreenTitle.TLabel", background=p["main_bg"], foreground=p["ink"], font=("Segoe UI", 16, "bold"))
        st.configure("ScreenSub.TLabel", background=p["main_bg"], foreground=p["muted"], font=("Segoe UI", 9))
        st.configure("CardTitle.TLabel", background=p["surface"], foreground=p["ink"], font=("Segoe UI", 11, "bold"))
        st.configure("Muted.TLabel", background=p["surface"], foreground=p["muted"], font=("Segoe UI", 9))

        st.configure(
            "Action.TButton",
            background=p["accent"],
            foreground="#FFFFFF",
            font=("Segoe UI", 10, "bold"),
            padding=(12, 6),
            borderwidth=0
        )
        st.map("Action.TButton", background=[("active", p["accent_hover"])])

        st.configure(
            "Ghost.TButton",
            background="#EAE4DA",
            foreground=p["ink"],
            font=("Segoe UI", 10),
            padding=(10, 6),
            borderwidth=0
        )
        st.map("Ghost.TButton", background=[("active", "#DDD4C6")])

        st.configure(
            "Treeview",
            background=p["surface"],
            foreground=p["ink"],
            fieldbackground=p["surface"],
            rowheight=28,
            font=("Segoe UI", 9),
            bordercolor=p["border"]
        )
        st.configure(
            "Treeview.Heading",
            background="#EFEAE2",
            foreground=p["ink"],
            font=("Segoe UI", 9, "bold"),
            relief="flat",
            padding=(6, 6)
        )
        st.map("Treeview", background=[("selected", "#FDE6D8")], foreground=[("selected", p["ink"])])

    def _build_layout(self):
        p = self.PALETTE

        # Левое боковое меню
        sidebar = tk.Frame(self.root, bg=p["sidebar_bg"], width=230)
        sidebar.pack(side=tk.LEFT, fill=tk.Y)
        sidebar.pack_propagate(False)

        brand_box = tk.Frame(sidebar, bg=p["sidebar_bg"], padx=14, pady=16)
        brand_box.pack(fill=tk.X)

        if self.icon_sidebar_ref is not None:
            tk.Label(brand_box, image=self.icon_sidebar_ref, bg=p["sidebar_bg"]).pack(side=tk.LEFT, padx=(0, 10))

        brand_text = tk.Frame(brand_box, bg=p["sidebar_bg"])
        brand_text.pack(side=tk.LEFT, fill=tk.X)
        tk.Label(
            brand_text,
            text="СПРАВОЧНИК",
            bg=p["sidebar_bg"],
            fg=p["sidebar_text"],
            font=("Segoe UI", 12, "bold"),
            anchor="w"
        ).pack(fill=tk.X)
        tk.Label(
            brand_text,
            text="База клиентов",
            bg=p["sidebar_bg"],
            fg=p["sidebar_muted"],
            font=("Segoe UI", 9),
            anchor="w"
        ).pack(fill=tk.X)

        tk.Frame(sidebar, bg="#2B3E52", height=1).pack(fill=tk.X, padx=12, pady=(0, 10))

        nav_items = [
            ("directory", "Список абонентов"),
            ("analytics", "Аналитика и графики"),
            ("errors", "Журнал ошибок"),
        ]
        for key, caption in nav_items:
            btn = tk.Button(
                sidebar,
                text=f"  {caption}",
                bg=p["sidebar_bg"],
                fg=p["sidebar_text"],
                activebackground=p["sidebar_hover"],
                activeforeground="#FFFFFF",
                relief="flat",
                bd=0,
                anchor="w",
                font=("Segoe UI", 10, "bold"),
                padx=14,
                pady=11,
                cursor="hand2",
                command=lambda k=key: self._switch_screen(k)
            )
            btn.pack(fill=tk.X, padx=8, pady=3)
            self.nav_buttons[key] = btn

        tk.Frame(sidebar, bg="#2B3E52", height=1).pack(fill=tk.X, padx=12, pady=(16, 12))

        side_actions = tk.Frame(sidebar, bg=p["sidebar_bg"], padx=12)
        side_actions.pack(fill=tk.X)

        tk.Button(
            side_actions,
            text="Открыть 3 таблицы",
            bg=p["accent"],
            fg="#FFFFFF",
            activebackground=p["accent_hover"],
            activeforeground="#FFFFFF",
            relief="flat",
            bd=0,
            font=("Segoe UI", 10, "bold"),
            pady=8,
            cursor="hand2",
            command=self.choose_files
        ).pack(fill=tk.X, pady=(0, 8))

        tk.Button(
            side_actions,
            text="Выгрузить в CSV",
            bg="#2B3E52",
            fg=p["sidebar_text"],
            activebackground=p["sidebar_hover"],
            activeforeground="#FFFFFF",
            relief="flat",
            bd=0,
            font=("Segoe UI", 10),
            pady=7,
            cursor="hand2",
            command=self.export_csv
        ).pack(fill=tk.X)

        self.side_summary_lbl = tk.Label(
            sidebar,
            text="Файлы не загружены",
            bg=p["sidebar_bg"],
            fg=p["sidebar_muted"],
            font=("Segoe UI", 9),
            justify="left",
            anchor="w",
            wraplength=200
        )
        self.side_summary_lbl.pack(side=tk.BOTTOM, fill=tk.X, padx=14, pady=14)

        # Правая рабочая область
        self.workspace = ttk.Frame(self.root, style="Plain.TFrame")
        self.workspace.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=14, pady=12)

        self._build_directory_screen()
        self._build_analytics_screen()
        self._build_errors_screen()

    def _switch_screen(self, active_key):
        p = self.PALETTE
        for key, btn in self.nav_buttons.items():
            if key == active_key:
                btn.configure(bg=p["sidebar_active"], fg="#FFFFFF")
            else:
                btn.configure(bg=p["sidebar_bg"], fg=p["sidebar_text"])

        for key, frame in self.screens.items():
            if key == active_key:
                frame.pack(fill=tk.BOTH, expand=True)
            else:
                frame.pack_forget()

        if active_key == "analytics":
            self.root.after(40, self._redraw_charts)

    def _build_directory_screen(self):
        p = self.PALETTE
        screen = ttk.Frame(self.workspace, style="Plain.TFrame")
        self.screens["directory"] = screen

        ttk.Label(screen, text="Список абонентов", style="ScreenTitle.TLabel").pack(anchor=tk.W)
        ttk.Label(
            screen,
            text="Поиск по ФИО, номеру или обращению; фильтрация по категории, десятилетию и замечаниям",
            style="ScreenSub.TLabel"
        ).pack(anchor=tk.W, pady=(0, 8))

        flt_panel = ttk.Frame(screen, style="Panel.TFrame", padding=(12, 8))
        flt_panel.pack(fill=tk.X, pady=(0, 8))

        ttk.Label(flt_panel, text="Поиск:").pack(side=tk.LEFT)
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *args: self.refresh_directory())
        ttk.Entry(flt_panel, textvariable=self.search_var, width=26).pack(side=tk.LEFT, padx=(6, 12))

        ttk.Label(flt_panel, text="Категория:").pack(side=tk.LEFT)
        self.cat_filter_var = tk.StringVar(value="Все")
        cat_combo = ttk.Combobox(
            flt_panel,
            textvariable=self.cat_filter_var,
            values=["Все", "Мужчины", "Женщины", "Семейные аккаунты", "Не указан"],
            state="readonly",
            width=18
        )
        cat_combo.pack(side=tk.LEFT, padx=(6, 12))
        cat_combo.bind("<<ComboboxSelected>>", lambda _e: self.refresh_directory())

        ttk.Label(flt_panel, text="Возраст:").pack(side=tk.LEFT)
        self.age_filter_var = tk.StringVar(value="Все")
        self.age_filter_combo = ttk.Combobox(
            flt_panel,
            textvariable=self.age_filter_var,
            values=["Все", "нет данных"],
            state="readonly",
            width=13
        )
        self.age_filter_combo.pack(side=tk.LEFT, padx=(6, 12))
        self.age_filter_combo.bind("<<ComboboxSelected>>", lambda _e: self.refresh_directory())

        self.only_issues_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            flt_panel,
            text="Только с ошибками/правками",
            variable=self.only_issues_var,
            command=self.refresh_directory
        ).pack(side=tk.LEFT, padx=(0, 10))

        ttk.Button(flt_panel, text="Сброс", style="Ghost.TButton", command=self.reset_filters).pack(side=tk.RIGHT)

        body = ttk.Frame(screen, style="Plain.TFrame")
        body.pack(fill=tk.BOTH, expand=True)

        tbl_panel = ttk.Frame(body, style="Panel.TFrame", padding=8)
        tbl_panel.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))

        cols = ("id", "fio", "gender", "age", "age_group", "category", "phone", "comment", "status")
        self.tree = ttk.Treeview(tbl_panel, columns=cols, show="headings", height=20)
        self.tree.tag_configure("even", background=p["surface"])
        self.tree.tag_configure("odd", background=p["surface_alt"])
        self.tree.tag_configure("issue", background=p["warn_bg"], foreground=p["warn_fg"])

        headers = {
            "id": "ID",
            "fio": "ФИО",
            "gender": "Пол",
            "age": "Возраст",
            "age_group": "Десятилетие",
            "category": "Категория",
            "phone": "Телефон",
            "comment": "Обращения",
            "status": "Статус проверки"
        }
        widths = {
            "id": 60, "fio": 215, "gender": 55, "age": 65,
            "age_group": 115, "category": 145, "phone": 150,
            "comment": 235, "status": 220
        }
        for c in cols:
            self.tree.heading(c, text=headers[c], command=lambda col=c: self.sort_by_column(col))
            self.tree.column(c, width=widths[c], anchor=tk.W)

        ysb = ttk.Scrollbar(tbl_panel, orient=tk.VERTICAL, command=self.tree.yview)
        xsb = ttk.Scrollbar(tbl_panel, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")
        tbl_panel.rowconfigure(0, weight=1)
        tbl_panel.columnconfigure(0, weight=1)
        self.tree.bind("<<TreeviewSelect>>", self.on_select_subscriber)

        # Правая инспектор-панель выбранного абонента
        inspector = ttk.Frame(body, style="Panel.TFrame", padding=12, width=310)
        inspector.pack(side=tk.RIGHT, fill=tk.Y)
        inspector.pack_propagate(False)

        ttk.Label(inspector, text="Карточка абонента", style="CardTitle.TLabel").pack(anchor=tk.W, pady=(0, 8))

        self.detail_box = tk.Text(
            inspector,
            height=13,
            wrap=tk.WORD,
            state=tk.DISABLED,
            bg=p["surface_alt"],
            fg=p["ink"],
            relief="flat",
            font=("Segoe UI", 9),
            padx=8,
            pady=8
        )
        self.detail_box.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(inspector, text="Коррекция пол / категория", style="CardTitle.TLabel").pack(anchor=tk.W, pady=(2, 6))
        form = ttk.Frame(inspector, style="Inner.TFrame")
        form.pack(fill=tk.X)

        ttk.Label(form, text="Пол:").grid(row=0, column=0, sticky=tk.W, pady=4)
        self.fix_gender_var = tk.StringVar()
        ttk.Combobox(form, textvariable=self.fix_gender_var, values=["М", "Ж", ""], width=12).grid(
            row=0, column=1, sticky=tk.W, pady=4, padx=(8, 0)
        )

        ttk.Label(form, text="Категория:").grid(row=1, column=0, sticky=tk.W, pady=4)
        self.fix_cat_var = tk.StringVar()
        ttk.Combobox(
            form,
            textvariable=self.fix_cat_var,
            values=["Мужчины", "Женщины", "Семейные аккаунты", "Не указан"],
            width=18
        ).grid(row=1, column=1, sticky=tk.W, pady=4, padx=(8, 0))

        ttk.Button(form, text="Сохранить изменение", style="Action.TButton", command=self.save_subscriber_fix).grid(
            row=2, column=0, columnspan=2, sticky="ew", pady=(10, 0)
        )

        self.shown_lbl = ttk.Label(inspector, text="Показано записей: 0", style="Muted.TLabel")
        self.shown_lbl.pack(anchor=tk.W, pady=(12, 0))

    def _build_analytics_screen(self):
        p = self.PALETTE
        screen = ttk.Frame(self.workspace, style="Plain.TFrame")
        self.screens["analytics"] = screen

        ttk.Label(screen, text="Аналитика и графики", style="ScreenTitle.TLabel").pack(anchor=tk.W)
        ttk.Label(
            screen,
            text="Сводные показатели по базе, возрастным десятилетиям и категориям абонентов",
            style="ScreenSub.TLabel"
        ).pack(anchor=tk.W, pady=(0, 8))

        cards_wrap = ttk.Frame(screen, style="Plain.TFrame")
        cards_wrap.pack(fill=tk.X, pady=(0, 10))

        self.metric_vars = {}
        metrics = [
            ("total", "Всего абонентов"),
            ("gender_fixes", "Правок пола"),
            ("bad_phones", "Битых номеров"),
            ("no_phones", "Без телефона"),
            ("bad_dates", "Ошибок даты"),
            ("with_msgs", "С обращениями"),
        ]
        for idx, (m_key, m_title) in enumerate(metrics):
            box = tk.Frame(
                cards_wrap,
                bg=p["surface"],
                highlightbackground=p["border"],
                highlightthickness=1,
                padx=12,
                pady=8
            )
            box.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0 if idx == 0 else 6, 0))
            v = tk.StringVar(value="0")
            self.metric_vars[m_key] = v
            tk.Label(box, textvariable=v, bg=p["surface"], fg=p["accent"], font=("Segoe UI", 16, "bold")).pack(anchor=tk.W)
            tk.Label(box, text=m_title, bg=p["surface"], fg=p["muted"], font=("Segoe UI", 9)).pack(anchor=tk.W)

        charts_wrap = ttk.Frame(screen, style="Plain.TFrame")
        charts_wrap.pack(fill=tk.BOTH, expand=True)

        age_card = ttk.Frame(charts_wrap, style="Panel.TFrame", padding=12)
        age_card.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 6))
        ttk.Label(age_card, text="Распределение по десятилетиям возраста", style="CardTitle.TLabel").pack(anchor=tk.W, pady=(0, 6))
        self.age_canvas = tk.Canvas(age_card, bg=p["surface"], highlightthickness=0, height=280)
        self.age_canvas.pack(fill=tk.BOTH, expand=True)
        self.age_canvas.bind("<Configure>", lambda _e: self._draw_bars(self.age_canvas, self._age_chart_data, p["bar_age"]))

        cat_card = ttk.Frame(charts_wrap, style="Panel.TFrame", padding=12)
        cat_card.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(6, 0))
        ttk.Label(cat_card, text="Распределение по категориям", style="CardTitle.TLabel").pack(anchor=tk.W, pady=(0, 6))
        self.cat_canvas = tk.Canvas(cat_card, bg=p["surface"], highlightthickness=0, height=280)
        self.cat_canvas.pack(fill=tk.BOTH, expand=True)
        self.cat_canvas.bind("<Configure>", lambda _e: self._draw_bars(self.cat_canvas, self._cat_chart_data, p["bar_cat"]))

    def _build_errors_screen(self):
        p = self.PALETTE
        screen = ttk.Frame(self.workspace, style="Plain.TFrame")
        self.screens["errors"] = screen

        ttk.Label(screen, text="Журнал ошибок", style="ScreenTitle.TLabel").pack(anchor=tk.W)
        ttk.Label(
            screen,
            text="Все расхождения в поле «Пол», ошибки дат рождения, проблемные номера и пустые контакты",
            style="ScreenSub.TLabel"
        ).pack(anchor=tk.W, pady=(0, 8))

        panel = ttk.Frame(screen, style="Panel.TFrame", padding=8)
        panel.pack(fill=tk.BOTH, expand=True)

        cols = ("subscriber", "field", "description")
        self.err_tree = ttk.Treeview(panel, columns=cols, show="headings", height=22)
        self.err_tree.heading("subscriber", text="Абонент")
        self.err_tree.heading("field", text="Поле")
        self.err_tree.heading("description", text="Описание")
        self.err_tree.column("subscriber", width=320, anchor=tk.W)
        self.err_tree.column("field", width=160, anchor=tk.W)
        self.err_tree.column("description", width=660, anchor=tk.W)

        sb = ttk.Scrollbar(panel, orient=tk.VERTICAL, command=self.err_tree.yview)
        self.err_tree.configure(yscrollcommand=sb.set)
        self.err_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

    def _draw_bars(self, canvas, data, fill_col):
        p = self.PALETTE
        canvas.delete("all")
        if not data:
            canvas.create_text(20, 24, text="Загрузите таблицы для построения графика", fill=p["muted"], font=("Segoe UI", 10), anchor="w")
            return

        canvas.update_idletasks()
        w = max(canvas.winfo_width(), 320)
        h = max(canvas.winfo_height(), 200)
        left_margin = 145
        right_margin = 55
        spacing = 14
        count = max(len(data), 1)
        bar_height = min(40, max(18, (h - 24 - spacing * (count - 1)) / count))
        peak = max(data.values()) if max(data.values()) > 0 else 1

        for i, (label, val) in enumerate(data.items()):
            top_y = 16 + i * (bar_height + spacing)
            bot_y = top_y + bar_height
            max_bar_w = max(w - left_margin - right_margin, 40)
            end_x = left_margin + int((val / peak) * max_bar_w)

            canvas.create_text(left_margin - 10, (top_y + bot_y) / 2, text=str(label), fill=p["ink"], font=("Segoe UI", 10), anchor="e")
            canvas.create_rectangle(left_margin, top_y, max(end_x, left_margin + 2), bot_y, fill=fill_col, outline="")
            canvas.create_text(
                max(end_x, left_margin + 2) + 8,
                (top_y + bot_y) / 2,
                text=str(val),
                fill=p["ink"],
                font=("Segoe UI", 10, "bold"),
                anchor="w"
            )

    def _redraw_charts(self):
        p = self.PALETTE
        self._draw_bars(self.age_canvas, self._age_chart_data, p["bar_age"])
        self._draw_bars(self.cat_canvas, self._cat_chart_data, p["bar_cat"])

    def _find_source(self, filename):
        candidates = [filename, os.path.join("phonebook", filename)]
        for cand in candidates:
            if os.path.exists(cand):
                return cand
        return None

    def _autoload_sources(self):
        msg_path = self._find_source("messages.xlsx") or self._find_source("Текстовые сообщения (1)(1).xlsx")
        phone_path = self._find_source("phone.xlsx") or self._find_source("Данные (ID, phone)(1).xlsx")
        fio_path = self._find_source("fio.xlsx") or self._find_source("Данные (ФИО)(1).xlsx")
        if msg_path and phone_path and fio_path:
            self.load_and_process(msg_path, phone_path, fio_path)

    def choose_files(self):
        msg_path = filedialog.askopenfilename(title="Выберите файл обращений (messages.xlsx)", filetypes=[("Excel", "*.xlsx *.xls")])
        if not msg_path:
            return
        phone_path = filedialog.askopenfilename(title="Выберите файл телефонов (phone.xlsx)", filetypes=[("Excel", "*.xlsx *.xls")])
        if not phone_path:
            return
        fio_path = filedialog.askopenfilename(title="Выберите файл ФИО (fio.xlsx)", filetypes=[("Excel", "*.xlsx *.xls")])
        if not fio_path:
            return
        self.load_and_process(msg_path, phone_path, fio_path)

    def load_and_process(self, msg_path, phone_path, fio_path):
        try:
            df_msg = pd.read_excel(msg_path, header=None)
            msg_pool = []
            for _, r in df_msg.iterrows():
                parts = [str(item).strip() for item in r.tolist() if pd.notna(item) and str(item).strip() != ""]
                if parts:
                    msg_pool.append(" ".join(parts))

            df_phone = pd.read_excel(phone_path)
            df_fio = pd.read_excel(fio_path)
        except Exception as err:
            messagebox.showerror("Ошибка чтения", f"Не удалось прочитать таблицы:\n{err}")
            return

        # Правило 1: удаляем пустые строки по ФИО и повторы ID в fio.xlsx
        if "ФИО" in df_fio.columns:
            df_fio = df_fio.dropna(subset=["ФИО"]).copy()
            df_fio = df_fio[df_fio["ФИО"].astype(str).str.strip() != ""].copy()
        if "ID" in df_fio.columns:
            df_fio = df_fio.dropna(subset=["ID"]).copy()
            df_fio["ID_num"] = df_fio["ID"].astype(int)
            df_fio = df_fio.drop_duplicates(subset=["ID_num"], keep="first")

        # Правило 2: собираем номера по ID из phone.xlsx
        phones_by_id = {}
        if "ID" in df_phone.columns and "Номер телефона" in df_phone.columns:
            df_ph = df_phone.dropna(subset=["ID", "Номер телефона"]).copy()
            for _, row in df_ph.iterrows():
                raw_ph = row["Номер телефона"]
                if str(raw_ph).strip() == "":
                    continue
                sid = int(row["ID"])
                phones_by_id.setdefault(sid, []).append(raw_ph)

        parsed_rows = []
        for _, f_row in df_fio.iterrows():
            sid = int(f_row["ID_num"])
            fio_val = str(f_row["ФИО"]).strip()
            raw_phones = phones_by_id.get(sid, [])
            issues = []

            formatted_phones = []
            bad_phone_count = 0
            for rp in raw_phones:
                pretty_ph, ph_err = parse_phone_entry(rp)
                if pretty_ph:
                    formatted_phones.append(pretty_ph)
                if ph_err:
                    bad_phone_count += 1
                    issues.append(("Телефон", ph_err))

            if not raw_phones:
                phone_display = "—"
                issues.append(("Телефон", "номер отсутствует"))
            else:
                phone_display = ", ".join(dict.fromkeys(formatted_phones)) if formatted_phones else "—"

            # Правило 3: дата рождения и десятилетие возраста
            raw_bday = f_row["Дата рождения"] if "Дата рождения" in f_row.index else None
            age_val, decade_val, date_issues = eval_age_and_decade(raw_bday)
            issues.extend(date_issues)

            # Правило 4: определение пола по ФИО и сверка с колонкой «Пол»
            raw_sex = f_row["Пол"] if "Пол" in f_row.index else None
            src_sex = "" if pd.isna(raw_sex) else str(raw_sex).strip().upper()
            if src_sex not in ("М", "Ж"):
                src_sex = ""

            inferred_sex = detect_gender_from_fio(fio_val)
            resolved_sex = inferred_sex or src_sex
            sex_was_fixed = False
            if inferred_sex and src_sex and src_sex != inferred_sex:
                sex_was_fixed = True
                issues.append(("Пол", f"указан «{src_sex}», по ФИО «{inferred_sex}»"))
            elif inferred_sex and not src_sex:
                sex_was_fixed = True
                issues.append(("Пол", f"не указан, определён по ФИО «{inferred_sex}»"))
            elif not resolved_sex:
                issues.append(("Пол", "пол не определён"))

            # Правило 6: семейный аккаунт — несколько номеров или два человека в ФИО
            if is_family_record(fio_val, len(raw_phones)):
                category_val = "Семейные аккаунты"
            elif resolved_sex == "М":
                category_val = "Мужчины"
            elif resolved_sex == "Ж":
                category_val = "Женщины"
            else:
                category_val = "Не указан"

            # Правило 5: привязка обращения по номеру, иначе по фамилии
            msg_text = link_support_messages(sid, fio_val, raw_phones, msg_pool)
            status_text = "OK" if not issues else "; ".join(f"{fld}: {desc}" for fld, desc in issues)

            parsed_rows.append({
                "id": sid,
                "fio": fio_val,
                "gender": resolved_sex if resolved_sex else "—",
                "age": str(age_val) if age_val is not None else "—",
                "age_group": decade_val,
                "category": category_val,
                "phone": phone_display,
                "comment": msg_text if msg_text else "—",
                "status": status_text,
                "issues": issues,
                "sex_fixed": sex_was_fixed,
                "bad_phone_count": bad_phone_count,
                "no_phone": len(raw_phones) == 0,
                "bad_date": len(date_issues) > 0,
                "has_msg": bool(msg_text),
            })

        parsed_rows.sort(key=lambda item: item["fio"].lower())
        self.records = parsed_rows

        decades = sorted({r["age_group"] for r in self.records if r["age_group"] != "нет данных"})
        self.age_filter_combo["values"] = ["Все"] + decades + ["нет данных"]
        self.side_summary_lbl.config(text=f"Загружено абонентов: {len(self.records)}")

        self.refresh_directory()
        self.refresh_analytics()
        self.refresh_errors()

    def reset_filters(self):
        self.search_var.set("")
        self.cat_filter_var.set("Все")
        self.age_filter_var.set("Все")
        self.only_issues_var.set(False)
        self.refresh_directory()

    def sort_by_column(self, col):
        reverse = False
        if col == "id":
            self.records.sort(key=lambda r: r["id"], reverse=reverse)
        elif col == "age":
            self.records.sort(key=lambda r: int(r["age"]) if r["age"].isdigit() else -1, reverse=reverse)
        else:
            self.records.sort(key=lambda r: str(r.get(col, "")).lower(), reverse=reverse)
        self.refresh_directory()

    def refresh_directory(self):
        for iid in self.tree.get_children():
            self.tree.delete(iid)

        q = self.search_var.get().strip().lower()
        cat_sel = self.cat_filter_var.get()
        age_sel = self.age_filter_var.get()
        only_bad = self.only_issues_var.get()

        shown = 0
        for idx, rec in enumerate(self.records):
            if cat_sel != "Все" and rec["category"] != cat_sel:
                continue
            if age_sel != "Все" and rec["age_group"] != age_sel:
                continue
            if only_bad and rec["status"] == "OK":
                continue
            blob = f"{rec['id']} {rec['fio']} {rec['phone']} {rec['comment']} {rec['status']}".lower()
            if q and q not in blob:
                continue

            row_tag = "issue" if rec["status"] != "OK" else ("even" if shown % 2 == 0 else "odd")
            shown += 1

            self.tree.insert(
                "",
                tk.END,
                iid=str(idx),
                tags=(row_tag,),
                values=(
                    rec["id"], rec["fio"], rec["gender"], rec["age"],
                    rec["age_group"], rec["category"], rec["phone"],
                    rec["comment"], rec["status"]
                )
            )

        self.shown_lbl.config(text=f"Показано записей: {shown} из {len(self.records)}")

    def refresh_analytics(self):
        total = len(self.records)
        self.metric_vars["total"].set(str(total))
        self.metric_vars["gender_fixes"].set(str(sum(1 for r in self.records if r["sex_fixed"])))
        self.metric_vars["bad_phones"].set(str(sum(r["bad_phone_count"] for r in self.records)))
        self.metric_vars["no_phones"].set(str(sum(1 for r in self.records if r["no_phone"])))
        self.metric_vars["bad_dates"].set(str(sum(1 for r in self.records if r["bad_date"])))
        self.metric_vars["with_msgs"].set(str(sum(1 for r in self.records if r["has_msg"])))

        age_map = {}
        missing_age = 0
        cat_map = {"Женщины": 0, "Мужчины": 0, "Семейные аккаунты": 0, "Не указан": 0}

        for r in self.records:
            ag = r["age_group"]
            if ag == "нет данных":
                missing_age += 1
            else:
                age_map[ag] = age_map.get(ag, 0) + 1
            cat_map[r["category"]] = cat_map.get(r["category"], 0) + 1

        ordered_age = {k: age_map[k] for k in sorted(age_map.keys())}
        if missing_age:
            ordered_age["нет данных"] = missing_age

        ordered_cat = {k: v for k, v in cat_map.items() if v > 0 or k in ("Женщины", "Мужчины", "Семейные аккаунты")}

        self._age_chart_data = ordered_age
        self._cat_chart_data = ordered_cat
        self._redraw_charts()

    def refresh_errors(self):
        for iid in self.err_tree.get_children():
            self.err_tree.delete(iid)
        for rec in self.records:
            for field_name, desc_text in rec.get("issues", []):
                self.err_tree.insert("", tk.END, values=(rec["fio"], field_name, desc_text))

    def on_select_subscriber(self, _event):
        sel = self.tree.selection()
        if not sel:
            return
        rec = self.records[int(sel[0])]
        self.fix_gender_var.set("" if rec["gender"] == "—" else rec["gender"])
        self.fix_cat_var.set(rec["category"])

        lines = [
            f"ФИО: {rec['fio']}",
            f"ID: {rec['id']}",
            f"Пол: {rec['gender']}",
            f"Возраст: {rec['age']} ({rec['age_group']})",
            f"Категория: {rec['category']}",
            f"Телефон: {rec['phone']}",
            f"Статус: {rec['status']}",
            f"Обращения: {rec['comment']}",
        ]
        self.detail_box.configure(state=tk.NORMAL)
        self.detail_box.delete("1.0", tk.END)
        self.detail_box.insert(tk.END, "\n".join(lines))
        self.detail_box.configure(state=tk.DISABLED)

    def save_subscriber_fix(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Внимание", "Выберите абонента в таблице.")
            return
        rec = self.records[int(sel[0])]
        new_sex = self.fix_gender_var.get().strip().upper()
        new_cat = self.fix_cat_var.get().strip()

        if new_sex in ("М", "Ж"):
            rec["gender"] = new_sex
        if new_cat:
            rec["category"] = new_cat
        if "Ручная правка" not in rec["status"]:
            rec["status"] = "Ручная правка" if rec["status"] == "OK" else rec["status"] + "; Ручная правка"

        self.refresh_directory()
        self.refresh_analytics()
        self.on_select_subscriber(None)

    def export_csv(self):
        if not self.records:
            messagebox.showwarning("Нет данных", "Справочник пуст.")
            return
        out_file = filedialog.asksaveasfilename(
            defaultextension=".csv",
            initialfile="subscribers_export.csv",
            filetypes=[("CSV files", "*.csv")]
        )
        if not out_file:
            return
        cols = ["id", "fio", "gender", "age", "age_group", "category", "phone", "comment", "status"]
        rows = [{c: r[c] for c in cols} for r in self.records]
        pd.DataFrame(rows).to_csv(out_file, index=False, encoding="utf-8-sig")
        messagebox.showinfo("Готово", f"Файл сохранён:\n{out_file}")


if __name__ == "__main__":
    root = tk.Tk()
    app = SubscriberWorkspaceApp(root)
    root.mainloop()