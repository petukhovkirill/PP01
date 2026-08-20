import psycopg2.extras
import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, filedialog
import os
from datetime import datetime
from database import get_connection, log_action
from documents import (
    export_docx as _export_docx_func,
    export_pdf  as _export_pdf_func,
    DOCX_AVAILABLE,
    PDF_AVAILABLE,
)

ROLE_MAP = {
    1: ("Администратор",                 "admin"),
    2: ("Менеджер по закупкам",          "purchase_manager"),
    3: ("Менеджер по продажам",          "sales_manager"),
    4: ("Специалист договорного отдела", "contract_specialist"),
}
ROLE_PERMISSIONS = {
    "nav_contracts":           ["purchase_manager", "sales_manager", "contract_specialist"],
    "nav_new_contract":        ["purchase_manager", "sales_manager"],
    "nav_review":              ["contract_specialist"],
    "nav_references":          ["purchase_manager", "sales_manager", "contract_specialist"],
    "nav_users":               ["admin"],
    "nav_audit":               ["admin"],
    "nav_backup":              ["admin"],
    "contract_create":         ["admin", "purchase_manager", "sales_manager"],
    "contract_edit":           ["admin", "purchase_manager", "sales_manager"],
    "contract_delete":         ["admin", "purchase_manager", "sales_manager"],
    "contract_send_review":    ["admin", "purchase_manager", "sales_manager"],
    "contract_approve":        ["admin", "contract_specialist"],
    "contract_return":         ["admin", "contract_specialist"],
    "contract_export":         ["admin", "contract_specialist", "purchase_manager", "sales_manager"],
    "contract_type_purchase":  ["admin", "purchase_manager"],
    "contract_type_sale":      ["admin", "sales_manager"],
    "ref_counterparties_edit": ["admin", "purchase_manager", "sales_manager"],
    "ref_products_edit":       ["admin", "purchase_manager", "sales_manager"],
    "users_manage":            ["admin"],
    "audit_view":              ["admin"],
    "backup_run":              ["admin"],
}

COLORS = {
    "primary":        "#3a7bd5",
    "primary_dark":   "#2c5aa0",
    "secondary":      "#6c757d",
    "success":        "#28a745",
    "success_dark":   "#1e7e34",
    "danger":         "#dc3545",
    "danger_dark":    "#c82333",
    "warning":        "#ffc107",
    "warning_dark":   "#e0a800",
    "info":           "#17a2b8",
    "info_dark":      "#138496",
    "light":          "#f8f9fa",
    "dark":           "#343a40",
    "bg":             "#f4f6f9",
    "sidebar":        "#ffffff",
    "sidebar_hover":  "#e8f0fe",
    "sidebar_active": "#d2e3fc",
    "sidebar_text":   "#333333",
    "sidebar_accent": "#3a7bd5",
    "white":          "#ffffff",
    "border":         "#dee2e6",
    "border_light":   "#e9ecef",
    "draft_bg":       "#e9ecef",
    "review_bg":      "#fff3cd",
    "approved_bg":    "#d4edda",
    "card_bg":        "#ffffff",
    "login_bg":       "#f0f4f8",
    "login_card":     "#ffffff",
    "login_header":   "#3a7bd5",
    "login_accent":   "#2c5aa0",
    "login_text":     "#333333",
    "login_label":    "#555e6d",
    "login_border":   "#ced4da",
    "login_btn":      "#3a7bd5",
    "login_btn_fg":   "#ffffff",
}


def can(user, permission):
    return user.get("role_key", "") in ROLE_PERMISSIONS.get(permission, [])


def to_float(value):
    if isinstance(value, (int, float)):
        return float(value)
    cleaned = str(value).replace("\xa0", "").replace(" ", "").replace("₽", "").replace(",", "")
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


def darken(hex_color):
    try:
        hc = hex_color.lstrip("#")
        r = max(0, int(int(hc[0:2], 16) * 0.85))
        g = max(0, int(int(hc[2:4], 16) * 0.85))
        b = max(0, int(int(hc[4:6], 16) * 0.85))
        return f"#{r:02x}{g:02x}{b:02x}"
    except Exception:
        return hex_color


def make_btn(parent, text, command, color, fg="white", **kw):
    hover = darken(color)
    btn = tk.Button(
        parent, text=text, command=command,
        bg=color, fg=fg, font=("Segoe UI", 9, "bold"),
        relief="flat", cursor="hand2", padx=12, pady=6,
        activebackground=hover, activeforeground=fg,
        bd=0, **kw,
    )
    btn.bind("<Enter>", lambda e: btn.config(bg=hover))
    btn.bind("<Leave>", lambda e: btn.config(bg=color))
    return btn


def sortable_tree(parent, columns, headings, widths, anchors=None):
    frame = tk.Frame(parent, bg=COLORS["white"])
    sb_y  = ttk.Scrollbar(frame)
    sb_y.pack(side="right", fill="y")
    sb_x  = ttk.Scrollbar(frame, orient="horizontal")
    sb_x.pack(side="bottom", fill="x")
    tree = ttk.Treeview(
        frame, columns=columns, show="headings",
        yscrollcommand=sb_y.set, xscrollcommand=sb_x.set,
    )
    sb_y.config(command=tree.yview)
    sb_x.config(command=tree.xview)
    for col, head, w in zip(columns, headings, widths):
        anc = anchors.get(col, "w") if anchors else "w"
        tree.heading(col, text=head, command=lambda c=col: _sort_tree(tree, c, False))
        tree.column(col, width=w, anchor=anc)
    tree.tag_configure("draft",    background="#e9ecef", foreground="#495057")
    tree.tag_configure("review",   background="#fff3cd", foreground="#856404")
    tree.tag_configure("approved", background="#d4edda", foreground="#155724")
    tree.tag_configure("even",     background="#f8f9fa")
    tree.tag_configure("odd",      background=COLORS["white"])
    tree.pack(fill="both", expand=True)
    return frame, tree


def _sort_tree(tree, col, reverse):
    data = [(tree.set(k, col), k) for k in tree.get_children("")]
    try:
        data.sort(
            key=lambda t: float(t[0].replace(",", "").replace(" ₽", "").replace(" ", "")),
            reverse=reverse,
        )
    except ValueError:
        data.sort(key=lambda t: t[0].lower(), reverse=reverse)
    for idx, (_, k) in enumerate(data):
        tree.move(k, "", idx)
    tree.heading(col, command=lambda: _sort_tree(tree, col, not reverse))


def labeled_entry(parent, label_text, row, required=False, bg="white"):
    lbl = label_text
    tk.Label(
        parent, text=lbl, bg=bg, font=("Segoe UI", 10),
        fg=COLORS["dark"],
    ).grid(row=row, column=0, sticky="w", padx=(0, 10), pady=4)
    e = tk.Entry(
        parent, font=("Segoe UI", 10), relief="solid", bd=1,
        highlightthickness=1, highlightbackground=COLORS["border"],
        highlightcolor=COLORS["primary"],
    )
    e.grid(row=row, column=1, sticky="ew", pady=4, ipady=4)
    return e


class ContractApp:


    def __init__(self):
        self.root = tk.Tk()
        self.root.title("Система управления договорами")
        self.root.geometry("1550x870")
        self.root.minsize(1200, 700)
        self.root.configure(bg=COLORS["bg"])
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.user            = None
        self.current_frame   = None
        self.nav_frame       = None
        self._active_nav_btn = None
        self._setup_styles()
        self.show_login()


    def _on_close(self):
        try:
            self.root.quit()
            self.root.destroy()
        except Exception:
            pass


    def _setup_styles(self):
        s = ttk.Style()
        s.theme_use("clam")
        s.configure("TFrame",        background=COLORS["bg"])
        s.configure("TLabel",        background=COLORS["bg"], font=("Segoe UI", 10))
        s.configure("TEntry",        fieldbackground=COLORS["white"], font=("Segoe UI", 10))
        s.configure("TCombobox",     fieldbackground=COLORS["white"], font=("Segoe UI", 10))
        s.configure(
            "Treeview",
            font=("Segoe UI", 10), rowheight=28,
            background=COLORS["white"], fieldbackground=COLORS["white"],
            foreground=COLORS["dark"],
        )
        s.configure(
            "Treeview.Heading",
            font=("Segoe UI", 10, "bold"),
            background=COLORS["primary"],
            foreground="white",
            relief="flat",
            padding=6,
        )
        s.map("Treeview.Heading", background=[("active", COLORS["primary_dark"])])
        s.map("Treeview",         background=[("selected", COLORS["primary"])])
        s.configure("TNotebook",     background=COLORS["bg"])
        s.configure("TNotebook.Tab", font=("Segoe UI", 10, "bold"), padding=[14, 7])
        s.map(
            "TNotebook.Tab",
            background=[("selected", COLORS["white"])],
            foreground=[("selected", COLORS["primary"])],
        )
        s.configure("TScrollbar", background=COLORS["border_light"])


    def run(self):
        try:
            self.root.mainloop()
        except KeyboardInterrupt:
            self._on_close()


    def show_login(self):
        self._clear_all()
        self.root.title("Вход в систему — Управление договорами")
        bg = tk.Frame(self.root, bg=COLORS["login_bg"])
        bg.place(relx=0, rely=0, relwidth=1, relheight=1)
        shadow = tk.Frame(bg, bg="#c8d3df")
        shadow.place(relx=0.5, rely=0.5, anchor="center", width=448, height=478)
        card = tk.Frame(bg, bg=COLORS["login_card"], relief="flat", bd=0)
        card.place(relx=0.5, rely=0.5, anchor="center", width=444, height=474)
        ch = tk.Frame(card, bg=COLORS["login_header"], pady=28)
        ch.pack(fill="x")
        tk.Label(ch, text="📋", font=("Segoe UI", 36),
                 bg=COLORS["login_header"], fg="white").pack()
        tk.Label(ch, text="Добро пожаловать!",
                 font=("Segoe UI", 17, "bold"),
                 bg=COLORS["login_header"], fg="white").pack(pady=(8, 0))
        tk.Label(ch, text="Система управления договорами",
                 font=("Segoe UI", 10),
                 bg=COLORS["login_header"], fg="#cfe2ff").pack(pady=(2, 0))
        body = tk.Frame(card, bg=COLORS["login_card"], padx=42, pady=28)
        body.pack(fill="both", expand=True)
        tk.Label(body, text="Логин", bg=COLORS["login_card"],
                 font=("Segoe UI", 10, "bold"), fg=COLORS["login_label"]).pack(anchor="w")
        self._login_e = tk.Entry(
            body, font=("Segoe UI", 12), relief="solid", bd=1,
            highlightthickness=1, highlightbackground=COLORS["login_border"],
            highlightcolor=COLORS["login_header"],
        )
        self._login_e.pack(fill="x", ipady=8, pady=(4, 14))
        tk.Label(body, text="Пароль", bg=COLORS["login_card"],
                 font=("Segoe UI", 10, "bold"), fg=COLORS["login_label"]).pack(anchor="w")
        self._pass_e = tk.Entry(
            body, font=("Segoe UI", 12), show="●", relief="solid", bd=1,
            highlightthickness=1, highlightbackground=COLORS["login_border"],
            highlightcolor=COLORS["login_header"],
        )
        self._pass_e.pack(fill="x", ipady=8, pady=(4, 22))
        login_btn = tk.Button(
            body, text="→  Войти в систему",
            font=("Segoe UI", 12, "bold"),
            bg=COLORS["login_btn"], fg=COLORS["login_btn_fg"],
            relief="flat", cursor="hand2",
            activebackground=COLORS["login_accent"], activeforeground="white",
            command=self._do_login,
        )
        login_btn.pack(fill="x", ipady=10)
        login_btn.bind("<Enter>", lambda e: login_btn.config(bg=COLORS["login_accent"]))
        login_btn.bind("<Leave>", lambda e: login_btn.config(bg=COLORS["login_btn"]))
        self._login_err = tk.Label(
            body, text="", bg=COLORS["login_card"],
            font=("Segoe UI", 9), fg=COLORS["danger"],
        )
        self._login_err.pack(pady=(10, 0))
        self._pass_e.bind("<Return>",  lambda e: self._do_login())
        self._login_e.bind("<Return>", lambda e: self._pass_e.focus())


    def _do_login(self):
        self._login_err.config(text="")
        u = self._login_e.get().strip()
        p = self._pass_e.get()
        if not u or not p:
            self._login_err.config(text="⚠  Заполните все поля")
            messagebox.showwarning("Внимание", "Пожалуйста, заполните логин и пароль.")
            return
        conn = get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cur:
                cur.execute(
                    "SELECT id,username,password,role_id FROM users WHERE username=%s", (u,)
                )
                row = cur.fetchone()
                if row and row["password"] == p:
                    self.user = {
                        "id": row["id"],
                        "username": row["username"],
                        "role_id": row["role_id"],
                        "role_name": ROLE_MAP[row["role_id"]][0],
                        "role_key": ROLE_MAP[row["role_id"]][1],
                    }
                    log_action(conn, self.user["id"], "Вход в систему", "auth")
                    conn.commit()
                    self._show_main()
                else:
                    self._login_err.config(text="✗  Неверный логин или пароль")
                    messagebox.showerror("Ошибка авторизации",
                                         "Неверный логин или пароль.")
                    self._pass_e.delete(0, 'end')
                    self._pass_e.focus()
        except Exception as e:
            self._login_err.config(text=f"Ошибка БД: {e}")
            messagebox.showerror("Ошибка базы данных", f"Не удалось проверить данные:\n{e}")
        finally:
            conn.close()


    def _show_main(self):
        self._clear_all()
        self.root.title(f"Управление договорами  —  {self.user['role_name']}")
        self._build_sidebar()
        self.content_container = tk.Frame(self.root, bg=COLORS["bg"])
        self.content_container.place(x=240, y=0, relwidth=1, width=-240, relheight=1)
        if self.user["role_key"] == "admin":
            self.show_users()
        elif self.user["role_key"] == "contract_specialist":
            self.show_review_list()
        else:
            self.show_contracts_list()


    def _build_sidebar(self):
        sb = tk.Frame(
            self.root, bg=COLORS["sidebar"], relief="flat", bd=0,
            highlightthickness=1, highlightbackground=COLORS["border"],
        )
        sb.place(x=0, y=0, width=240, relheight=1)
        self.nav_frame = sb
        pf = tk.Frame(sb, bg=COLORS["primary"], pady=18)
        pf.pack(fill="x")
        tk.Label(pf, text="📋", font=("Segoe UI", 28),
                 bg=COLORS["primary"], fg="white").pack()
        tk.Label(pf, text=self.user["username"],
                 font=("Segoe UI", 12, "bold"),
                 bg=COLORS["primary"], fg="white").pack(pady=(6, 2))
        tk.Label(pf, text=self.user["role_name"],
                 font=("Segoe UI", 8),
                 bg=COLORS["primary"], fg="#cfe2ff",
                 wraplength=220, justify="center").pack()
        tk.Frame(sb, bg=COLORS["border_light"], height=1).pack(fill="x", pady=6)
        role = self.user["role_key"]
        nav_items = []
        if role == "admin":
            nav_items = [
                ("👥", "Пользователи", self.show_users),
                ("📊", "Журнал действий", self.show_audit_log),
                ("💾", "Резервная копия", self.show_backup),
            ]
        else:
            if can(self.user, "nav_contracts") and role != "contract_specialist":
                nav_items.append(("📋", "Мои договоры", self.show_contracts_list))
            if can(self.user, "nav_new_contract"):
                nav_items.append(("➕", "Новый договор", self.show_new_contract))
            if can(self.user, "nav_review") and role == "contract_specialist":
                nav_items.append(("✓", "На согласовании", self.show_review_list))
            if can(self.user, "nav_references"):
                nav_items.append(("📚", "Справочники", self.show_references))
        self._nav_btns = {}
        for icon, text, cmd in nav_items:
            full_text = f"  {icon}  {text}"
            btn = tk.Button(
                sb, text=full_text,
                font=("Segoe UI", 10),
                bg=COLORS["sidebar"], fg=COLORS["sidebar_text"],
                relief="flat", anchor="w", padx=12, pady=10,
                bd=0, cursor="hand2",
                command=lambda c=cmd, t=full_text: self._nav_click(c, t),
            )
            btn.normal_bg = COLORS["sidebar"]
            btn.active_bg = COLORS["sidebar_active"]
            btn.hover_bg = COLORS["sidebar_hover"]
            btn.pack(fill="x", pady=1, padx=6)


            def on_enter(e, b=btn):
                if b != self._active_nav_btn:
                    b.config(bg=b.hover_bg, fg=COLORS["primary"])


            def on_leave(e, b=btn):
                if b != self._active_nav_btn:
                    b.config(bg=b.normal_bg, fg=COLORS["sidebar_text"])
            btn.bind("<Enter>", on_enter)
            btn.bind("<Leave>", on_leave)
            self._nav_btns[full_text] = btn
        tk.Frame(sb, bg=COLORS["border_light"], height=1).pack(fill="x", side="bottom", pady=4)
        logout_btn = tk.Button(
            sb, text="🚪  Выйти из системы",
            font=("Segoe UI", 10, "bold"),
            bg=COLORS["light"], fg=COLORS["danger"],
            relief="flat", cursor="hand2", pady=10,
            activebackground=COLORS["danger"], activeforeground="white",
            command=self.show_login,
        )
        logout_btn.pack(side="bottom", fill="x", padx=8, pady=8)
        logout_btn.normal_bg = COLORS["light"]
        logout_btn.hover_bg = COLORS["danger"]


        def out_enter(e):
            logout_btn.config(bg=logout_btn.hover_bg, fg="white")


        def out_leave(e):
            logout_btn.config(bg=logout_btn.normal_bg, fg=COLORS["danger"])
        logout_btn.bind("<Enter>", out_enter)
        logout_btn.bind("<Leave>", out_leave)


    def _nav_click(self, cmd, btn_text):
        if self._active_nav_btn:
            old_btn = self._active_nav_btn
            old_btn.config(
                bg=old_btn.normal_bg,
                fg=COLORS["sidebar_text"],
                font=("Segoe UI", 10),
            )
        new_btn = self._nav_btns.get(btn_text)
        if new_btn:
            new_btn.config(
                bg=new_btn.active_bg,
                fg=COLORS["primary"],
                font=("Segoe UI", 10, "bold"),
            )
            self._active_nav_btn = new_btn
        cmd()


    def _clear_all(self):
        for w in self.root.winfo_children():
            w.destroy()
        self.current_frame   = None
        self.nav_frame       = None
        self._active_nav_btn = None


    def _switch_content(self, frame):
        if self.current_frame:
            self.current_frame.destroy()
        self.current_frame = frame
        frame.pack(fill="both", expand=True, padx=18, pady=14)


    def _page_header(self, parent, title, subtitle=None):
        h = tk.Frame(parent, bg=COLORS["bg"])
        h.pack(fill="x", pady=(0, 12))
        left = tk.Frame(h, bg=COLORS["bg"])
        left.pack(side="left", fill="y")
        tk.Label(left, text=title, font=("Segoe UI", 16, "bold"),
                 bg=COLORS["bg"], fg=COLORS["primary"]).pack(side="left", anchor="s")
        if subtitle:
            tk.Label(left, text=f"  {subtitle}", font=("Segoe UI", 9),
                     bg=COLORS["bg"], fg=COLORS["secondary"]).pack(
                side="left", anchor="s", pady=(0, 2))
        return h


    def show_contracts_list(self):
        f   = tk.Frame(self.content_container, bg=COLORS["bg"])
        hdr = self._page_header(f, "Список договоров")
        toolbar = tk.Frame(hdr, bg=COLORS["bg"])
        toolbar.pack(side="right")
        make_btn(toolbar, "🔄 Обновить",
                 lambda: self._load_contracts(tree), COLORS["info"]).pack(side="left", padx=3)
        if can(self.user, "contract_create"):
            make_btn(toolbar, "➕ Новый договор",
                     self.show_new_contract, COLORS["success"]).pack(side="left", padx=3)
        ff = tk.Frame(f, bg=COLORS["card_bg"], relief="solid", bd=1, padx=12, pady=8)
        ff.pack(fill="x", pady=(0, 8))
        tk.Label(ff, text="🔍  Поиск:", bg=COLORS["card_bg"],
                 font=("Segoe UI", 10)).pack(side="left")
        search_var = tk.StringVar()
        se = tk.Entry(
            ff, textvariable=search_var, font=("Segoe UI", 10),
            relief="solid", bd=1, width=30,
            highlightthickness=1, highlightbackground=COLORS["border"],
            highlightcolor=COLORS["primary"],
        )
        se.pack(side="left", padx=8, ipady=4)
        tk.Label(ff, text="Статус:", bg=COLORS["card_bg"],
                 font=("Segoe UI", 10)).pack(side="left", padx=(12, 4))
        status_var = tk.StringVar(value="Все")
        ttk.Combobox(
            ff, textvariable=status_var,
            values=["Все", "Черновик", "На согласовании", "Утвержден"],
            state="readonly", width=18, font=("Segoe UI", 10),
        ).pack(side="left")
        tf, tree = sortable_tree(
            f,
            columns=("id", "number", "type", "counter", "status", "total", "date"),
            headings=("ID", "Номер договора", "Тип", "Контрагент", "Статус", "Сумма с НДС", "Дата"),
            widths=[45, 160, 100, 280, 150, 150, 110],
            anchors={"id": "center", "type": "center", "status": "center",
                     "total": "e", "date": "center"},
        )
        tree.column("id", width=0, stretch=False)
        tf.pack(fill="both", expand=True)
        search_var.trace_add("write", lambda *_: self._load_contracts(
            tree, search_var.get(), status_var.get()))
        status_var.trace_add("write", lambda *_: self._load_contracts(
            tree, search_var.get(), status_var.get()))
        self._load_contracts(tree)


        def on_double(event):
            sel = tree.selection()
            if sel:
                self.show_contract_detail(tree.item(sel[0])["values"][0])


        def on_right(event):
            row_id = tree.identify_row(event.y)
            if not row_id:
                return
            tree.selection_set(row_id)
            vals   = tree.item(row_id)["values"]
            cid    = vals[0]
            status = vals[4]
            menu = tk.Menu(
                self.root, tearoff=0, bg=COLORS["white"],
                fg=COLORS["dark"], font=("Segoe UI", 10),
                relief="solid", bd=1,
            )
            menu.add_command(label="📄  Просмотр",
                             command=lambda: self.show_contract_detail(cid))
            if status == "Черновик" and can(self.user, "contract_edit"):
                menu.add_command(label="✏️  Редактировать",
                                 command=lambda: self.show_contract_editor(cid))
            if status == "Черновик" and can(self.user, "contract_send_review"):
                menu.add_command(label="📤  На согласование",
                                 command=lambda: self._send_to_review(cid, tree))
            if status == "На согласовании" and can(self.user, "contract_approve"):
                menu.add_command(label="✅  Утвердить",
                                 command=lambda: self._approve_dialog(cid))
            if status == "На согласовании" and can(self.user, "contract_return"):
                menu.add_command(label="↩️  Вернуть на доработку",
                                 command=lambda: self._return_dialog(cid))
            if status == "Утвержден" and can(self.user, "contract_export"):
                menu.add_separator()
                menu.add_command(label="📄  Экспорт DOCX",
                                 command=lambda: self.export_contract(cid, "docx"))
                menu.add_command(label="📄  Экспорт PDF",
                                 command=lambda: self.export_contract(cid, "pdf"))
            menu.add_separator()
            if can(self.user, "contract_delete") and (
                    self.user["role_key"] == "admin" or status == "Черновик"):
                menu.add_command(label="🗑  Удалить",
                                 command=lambda: self._delete_contract(cid, tree))
            menu.post(event.x_root, event.y_root)
        tree.bind("<Double-1>", on_double)
        tree.bind("<Button-3>", on_right)
        self._switch_content(f)


    def _load_contracts(self, tree, search="", status_filter="Все"):
        tree.delete(*tree.get_children())
        conn = get_connection()
        try:
            role = self.user["role_key"]
            where_parts = []
            if role == "purchase_manager":
                where_parts += [f"c.created_by={self.user['id']}", "c.contract_type='purchase'"]
            elif role == "sales_manager":
                where_parts += [f"c.created_by={self.user['id']}", "c.contract_type='sale'"]
            elif role == "contract_specialist":
                where_parts.append("c.status='review'")
            if status_filter and status_filter != "Все":
                sm = {"Черновик": "draft", "На согласовании": "review", "Утвержден": "approved"}
                where_parts.append(f"c.status='{sm[status_filter]}'")
            if search:
                s = search.replace("'", "''")
                where_parts.append(
                    f"(c.contract_number ILIKE '%{s}%' OR ct.name ILIKE '%{s}%')")
            where = ("WHERE " + " AND ".join(where_parts)) if where_parts else ""
            with conn.cursor() as cur:
                cur.execute(f"""
                SELECT c.id, c.contract_number,
                CASE WHEN c.contract_type='purchase' THEN 'Закупка' ELSE 'Продажа' END,
                COALESCE(ct.name,'Не указан'),
                CASE c.status
                WHEN 'draft'    THEN 'Черновик'
                WHEN 'review'   THEN 'На согласовании'
                WHEN 'approved' THEN 'Утвержден'
                END,
                ROUND(c.total_with_vat,2),
                TO_CHAR(c.created_at,'DD.MM.YYYY')
                FROM contracts c
                LEFT JOIN counterparties ct ON c.counterparty_id=ct.id
                {where}
                ORDER BY c.created_at DESC
                """)
                for i, row in enumerate(cur.fetchall()):
                    v = list(row)
                    try:
                        v[5] = f"{float(v[5]):,.2f} ₽"
                    except Exception:
                        v[5] = "0.00 ₽"
                    tag = {"Черновик": "draft", "На согласовании": "review",
                           "Утвержден": "approved"}.get(v[4], "odd")
                    tree.insert("", "end", values=v, tags=(tag,))
        finally:
            conn.close()


    def show_new_contract(self):
        if not can(self.user, "contract_create"):
            messagebox.showwarning("Доступ запрещён",
                                   "У вас нет прав для создания договоров")
            return
        self.show_contract_editor(None)


    def show_contract_editor(self, contract_id=None):
        if not can(self.user, "contract_create"):
            messagebox.showwarning("Доступ запрещён",
                                   "У вас нет прав для редактирования договоров")
            return
        if contract_id:
            conn = get_connection()
            try:
                with conn.cursor() as cur:
                    cur.execute("SELECT status FROM contracts WHERE id=%s", (contract_id,))
                    row = cur.fetchone()
                    if row and row[0] == "approved":
                        messagebox.showwarning("Блокировка",
                                               "Утверждённый договор редактировать нельзя.")
                        return
            finally:
                conn.close()
        f = tk.Frame(self.content_container, bg=COLORS["bg"])
        title = "Новый договор" if contract_id is None else "Редактирование договора"
        self._page_header(f, title)
        role = self.user["role_key"]
        if role == "purchase_manager":
            self._fixed_type = "purchase"
        elif role == "sales_manager":
            self._fixed_type = "sale"
        else:
            self._fixed_type = None
        info = tk.LabelFrame(
            f, text="  Основная информация  ",
            bg=COLORS["card_bg"], font=("Segoe UI", 10, "bold"),
            fg=COLORS["primary"], relief="solid", bd=1, padx=14, pady=10,
        )
        info.pack(fill="x", pady=(0, 8))
        info.columnconfigure(1, weight=1)
        info.columnconfigure(3, weight=1)
        tk.Label(info, text="Тип договора:", bg=COLORS["card_bg"],
                 font=("Segoe UI", 10, "bold")).grid(
            row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        if self._fixed_type:
            type_text = "Закупка" if self._fixed_type == "purchase" else "Продажа"
            self._var_type = tk.StringVar(value=type_text)
            tk.Label(info, textvariable=self._var_type,
                     bg=COLORS["card_bg"], font=("Segoe UI", 10, "bold"),
                     fg=COLORS["primary"]).grid(row=0, column=1, sticky="w", pady=4)
        else:
            self._var_type = tk.StringVar(value="Продажа")
            ttk.Combobox(
                info, textvariable=self._var_type,
                values=["Продажа", "Закупка"],
                state="readonly", width=14, font=("Segoe UI", 10),
            ).grid(row=0, column=1, sticky="w", pady=4)
        tk.Label(info, text="Контрагент:", bg=COLORS["card_bg"],
                 font=("Segoe UI", 10)).grid(
            row=0, column=2, sticky="w", padx=(20, 8), pady=4)
        self._combo_counter = ttk.Combobox(info, state="readonly", width=38,
                                           font=("Segoe UI", 10))
        self._combo_counter.grid(row=0, column=3, sticky="ew", pady=4)
        self._load_counterparties_combo()
        tk.Label(info, text="Условия оплаты:", bg=COLORS["card_bg"],
                 font=("Segoe UI", 10)).grid(row=1, column=0, sticky="w",
                                              padx=(0, 8), pady=4)
        self._var_payment = tk.StringVar(value="100% предоплата")
        ttk.Combobox(
            info, textvariable=self._var_payment,
            values=["100% предоплата", "50% предоплата, 50% по факту",
                    "Оплата по факту поставки", "Рассрочка 30 дней"],
            state="readonly", width=30, font=("Segoe UI", 10),
        ).grid(row=1, column=1, sticky="w", pady=4)
        tk.Label(info, text="Срок поставки:", bg=COLORS["card_bg"],
                 font=("Segoe UI", 10)).grid(row=1, column=2, sticky="w",
                                              padx=(20, 8), pady=4)
        self._var_delivery = tk.StringVar(value="14 дней")
        ttk.Combobox(
            info, textvariable=self._var_delivery,
            values=["7 дней", "14 дней", "30 дней", "45 дней", "60 дней", "По согласованию"],
            state="readonly", width=20, font=("Segoe UI", 10),
        ).grid(row=1, column=3, sticky="w", pady=4)
        items_lf = tk.LabelFrame(
            f, text="  Позиции договора  ",
            bg=COLORS["card_bg"], font=("Segoe UI", 10, "bold"),
            fg=COLORS["primary"], relief="solid", bd=1, padx=10, pady=8,
        )
        items_lf.pack(fill="both", expand=True, pady=(0, 8))
        btn_row = tk.Frame(items_lf, bg=COLORS["card_bg"])
        btn_row.pack(fill="x", pady=(0, 6))
        make_btn(btn_row, "➕ Добавить позицию",
                 self._add_item, COLORS["success"]).pack(side="left", padx=(0, 4))
        make_btn(btn_row, "➖ Удалить позицию",
                 self._del_item, COLORS["danger"]).pack(side="left")
        tk.Label(
            btn_row, text="   Дважды кликните по Кол-ву или Цене для редактирования",
            bg=COLORS["card_bg"], font=("Segoe UI", 8), fg=COLORS["secondary"],
        ).pack(side="left", padx=10)
        tc = tk.Frame(items_lf, bg=COLORS["card_bg"], relief="solid", bd=1)
        tc.pack(fill="both", expand=True)
        self._tree_items = ttk.Treeview(
            tc, columns=("pid", "name", "qty", "price", "amount"),
            show="headings", height=8,
        )
        sb_items = ttk.Scrollbar(tc, command=self._tree_items.yview)
        sb_items.pack(side="right", fill="y")
        self._tree_items.config(yscrollcommand=sb_items.set)
        for col, hd, w, anc in [
            ("pid",    "ID",                   0,   "center"),
            ("name",   "Наименование товара",  400, "w"),
            ("qty",    "Количество",           110, "center"),
            ("price",  "Цена",                 130, "e"),
            ("amount", "Сумма",                150, "e"),
        ]:
            self._tree_items.heading(col, text=hd)
            self._tree_items.column(
                col, width=w, anchor=anc,
                stretch=(col not in ("pid", "qty", "price", "amount")),
            )
        self._tree_items.column("pid", minwidth=0, width=0, stretch=False)
        self._tree_items.pack(fill="both", expand=True)
        self._tree_items.bind("<Double-1>", self._edit_item_cell)
        totals = tk.Frame(f, bg=COLORS["card_bg"], relief="solid", bd=1, padx=16, pady=10)
        totals.pack(fill="x", pady=(0, 8))
        totals.columnconfigure(1, weight=1)
        self._var_total   = tk.StringVar(value="0,00 ₽")
        self._var_vat     = tk.StringVar(value="0,00 ₽")
        self._var_sum_vat = tk.StringVar(value="0,00 ₽")
        self._var_words   = tk.StringVar(value="")
        for r, (lbl, var, fg, sz, wt) in enumerate([
            ("Итого без НДС:", self._var_total,   COLORS["info"],      11, "bold"),
            ("НДС (20%):",     self._var_vat,     COLORS["secondary"], 10, "normal"),
            ("ВСЕГО с НДС:",   self._var_sum_vat, COLORS["success"],   12, "bold"),
        ]):
            tk.Label(totals, text=lbl, bg=COLORS["card_bg"],
                     font=("Segoe UI", 10, "bold")).grid(row=r, column=0, sticky="w", pady=2)
            tk.Label(totals, textvariable=var, bg=COLORS["card_bg"],
                     font=("Segoe UI", sz, wt), fg=fg).grid(
                row=r, column=1, sticky="e", padx=16, pady=2)
        tk.Label(totals, textvariable=self._var_words, bg=COLORS["card_bg"],
                 font=("Segoe UI", 8, "italic"), fg=COLORS["secondary"],
                 wraplength=700, justify="left").grid(row=4, column=1, sticky="w", padx=16)
        act = tk.Frame(f, bg=COLORS["bg"], pady=6)
        act.pack(fill="x", side="bottom")
        make_btn(act, "💾 Сохранить черновик",
                 self._save_draft, COLORS["info"]).pack(side="left", padx=(0, 4))
        make_btn(act, "📤 На согласование",
                 self._save_and_send, COLORS["success"]).pack(side="left", padx=4)
        make_btn(act, "✕ Отмена",
                 self.show_contracts_list,
                 COLORS["light"], fg=COLORS["dark"]).pack(side="left", padx=4)
        self._current_contract_id = contract_id
        if contract_id:
            self._load_contract_data(contract_id)
        self._switch_content(f)


    def _load_counterparties_combo(self):
        conn = get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT id, name FROM counterparties ORDER BY name")
                self._counterparties = {r[0]: r[1] for r in cur.fetchall()}
                self._combo_counter["values"] = list(self._counterparties.values())
                if self._counterparties:
                    self._combo_counter.current(0)
        finally:
            conn.close()


    def _add_item(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("Выбор товара")
        dlg.geometry("800x530")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(True, True)
        dlg.configure(bg=COLORS["bg"])
        hdr = tk.Frame(dlg, bg=COLORS["primary"], pady=12)
        hdr.pack(fill="x")
        tk.Label(hdr, text="Выберите товар из справочника",
                 font=("Segoe UI", 13, "bold"),
                 bg=COLORS["primary"], fg="white").pack()
        body = tk.Frame(dlg, bg=COLORS["bg"], padx=12, pady=8)
        body.pack(fill="both", expand=True)
        sf = tk.Frame(body, bg=COLORS["bg"])
        sf.pack(fill="x", pady=(0, 8))
        tk.Label(sf, text="🔍", bg=COLORS["bg"], font=("Segoe UI", 12)).pack(side="left")
        sv = tk.StringVar()
        tk.Entry(
            sf, textvariable=sv, font=("Segoe UI", 10),
            relief="solid", bd=1,
            highlightthickness=1, highlightbackground=COLORS["border"],
            highlightcolor=COLORS["primary"],
        ).pack(side="left", fill="x", expand=True, padx=6, ipady=5)
        tf2, tree2 = sortable_tree(
            body,
            columns=("id", "name", "unit", "price"),
            headings=("ID", "Наименование", "Ед. изм.", "Цена"),
            widths=[50, 370, 110, 130],
            anchors={"price": "e"},
        )
        tree2.column("id", width=0, stretch=False)
        tf2.pack(fill="both", expand=True, pady=4)
        all_products = []
        conn = get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT id,name,unit,price FROM products ORDER BY name")
                all_products = cur.fetchall()
        finally:
            conn.close()


        def fill(q=""):
            tree2.delete(*tree2.get_children())
            for r in all_products:
                if q.lower() in r[1].lower():
                    tree2.insert("", "end", values=(r[0], r[1], r[2], float(r[3])))
        fill()
        sv.trace_add("write", lambda *_: fill(sv.get()))


        def confirm():
            sel = tree2.selection()
            if not sel:
                messagebox.showwarning("Внимание", "Выберите товар", parent=dlg)
                return
            v = tree2.item(sel[0])["values"]
            pid, pname, unit, price = v[0], v[1], v[2], float(v[3])
            self._tree_items.insert(
                "", "end",
                values=(pid, f"{pname} ({unit})", 1, f"{price:.2f}", f"{price:.2f}"),
            )
            self._recalc()
            dlg.destroy()
        bf = tk.Frame(body, bg=COLORS["bg"], pady=6)
        bf.pack()
        make_btn(bf, "✅ Добавить выбранный",
                 confirm, COLORS["success"]).pack(side="left", padx=6)
        make_btn(bf, "✕ Отмена",
                 dlg.destroy, COLORS["light"], fg=COLORS["dark"]).pack(side="left", padx=6)
        tree2.bind("<Double-1>", lambda e: confirm())


    def _del_item(self):
        sel = self._tree_items.selection()
        if not sel:
            messagebox.showwarning("Внимание", "Выберите позицию для удаления")
            return
        self._tree_items.delete(sel[0])
        self._recalc()


    def _edit_item_cell(self, event):
        sel = self._tree_items.selection()
        if not sel:
            return
        item = sel[0]
        col  = self._tree_items.identify_column(event.x)
        if col not in ("#3", "#4"):
            return
        bbox = self._tree_items.bbox(item, col)
        if not bbox:
            return
        x, y, w, h = bbox
        idx     = int(col[1]) - 1
        cur_val = self._tree_items.item(item, "values")[idx]
        ent = tk.Entry(
            self._tree_items, font=("Segoe UI", 10), justify="right",
            relief="solid", bd=1,
            highlightthickness=1, highlightcolor=COLORS["primary"],
        )
        ent.place(x=x, y=y, width=w, height=h)
        ent.insert(0, cur_val)
        ent.select_range(0, "end")
        ent.focus()


        def save(e=None):
            nv = ent.get().strip()
            try:
                v = float(nv)
                if v < 0:
                    raise ValueError
                vals      = list(self._tree_items.item(item, "values"))
                vals[idx] = f"{v:.2f}" if idx == 3 else nv
                self._tree_items.item(item, values=vals)
                self._recalc()
            except ValueError:
                messagebox.showerror("Ошибка", "Введите корректное положительное число")
            ent.destroy()
        ent.bind("<Return>",   save)
        ent.bind("<Escape>",   lambda e: ent.destroy())
        ent.bind("<FocusOut>", save)


    def _recalc(self):
        total = 0.0
        for iid in self._tree_items.get_children():
            v     = self._tree_items.item(iid, "values")
            amt   = round(to_float(v[2]) * to_float(v[3]), 2)
            nv    = list(v)
            nv[4] = f"{amt:.2f}"
            self._tree_items.item(iid, values=nv)
            total += amt
        vat       = round(total * 0.2, 2)
        total_vat = round(total + vat, 2)
        self._var_total.set(f"{total:,.2f} ₽")
        self._var_vat.set(f"{vat:,.2f} ₽")
        self._var_sum_vat.set(f"{total_vat:,.2f} ₽")


    def _validate_editor(self):
        if not self._combo_counter.get():
            messagebox.showwarning("Внимание", "Выберите контрагента")
            return False
        if not self._tree_items.get_children():
            messagebox.showwarning("Внимание", "Добавьте хотя бы одну позицию в договор")
            return False
        return True


    def _save_draft(self, send_review=False):
        if not self._validate_editor():
            return False
        conn = get_connection()
        try:
            cname     = self._combo_counter.get()
            cid       = next(k for k, v in self._counterparties.items() if v == cname)
            total     = to_float(self._var_total.get())
            vat       = to_float(self._var_vat.get())
            total_vat = to_float(self._var_sum_vat.get())
            ctype     = "sale" if self._var_type.get() == "Продажа" else "purchase"
            payment   = self._var_payment.get()
            delivery  = self._var_delivery.get()
            with conn.cursor() as cur:
                if self._current_contract_id:
                    cur.execute("""
                        UPDATE contracts
                        SET contract_type=%s, counterparty_id=%s,
                            total_amount=%s, vat_amount=%s, total_with_vat=%s,
                            payment_terms=%s, delivery_days=%s
                        WHERE id=%s
                    """, (ctype, cid, total, vat, total_vat,
                          payment, delivery, self._current_contract_id))
                    cur.execute("DELETE FROM contract_items WHERE contract_id=%s",
                                (self._current_contract_id,))
                    contract_id = self._current_contract_id
                    action      = "Обновление черновика"
                else:
                    num = f"DOGOVOR-{datetime.now().strftime('%Y%m%d-%H%M%S')}"
                    cur.execute("""
                        INSERT INTO contracts
                        (contract_number,contract_type,counterparty_id,created_by,status,
                         total_amount,vat_amount,total_with_vat,payment_terms,delivery_days)
                        VALUES(%s,%s,%s,%s,'draft',%s,%s,%s,%s,%s) RETURNING id
                    """, (num, ctype, cid, self.user["id"],
                          total, vat, total_vat, payment, delivery))
                    contract_id = cur.fetchone()[0]
                    action      = "Создание черновика"
                for iid in self._tree_items.get_children():
                    v = self._tree_items.item(iid, "values")
                    cur.execute("""
                        INSERT INTO contract_items(contract_id,product_id,quantity,price,amount)
                        VALUES(%s,%s,%s,%s,%s)
                    """, (contract_id, int(v[0]), to_float(v[2]),
                          to_float(v[3]), to_float(v[4])))
                if send_review:
                    cur.execute("UPDATE contracts SET status='review' WHERE id=%s",
                                (contract_id,))
                    log_action(conn, self.user["id"], "Отправка на согласование",
                               "contract", contract_id)
                else:
                    log_action(conn, self.user["id"], action, "contract", contract_id)
            conn.commit()
            self._current_contract_id = contract_id
            if send_review:
                messagebox.showinfo("Успех", "Договор отправлен на согласование")
                self.show_contracts_list()
            else:
                messagebox.showinfo("Успех", "Черновик сохранён")
            return True
        except Exception as e:
            conn.rollback()
            messagebox.showerror("Ошибка", f"Не удалось сохранить договор:\n{e}")
            return False
        finally:
            conn.close()


    def _save_and_send(self):
        self._save_draft(send_review=True)


    def _load_contract_data(self, contract_id):
        conn = get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cur:
                cur.execute("SELECT * FROM contracts WHERE id=%s", (contract_id,))
                c = cur.fetchone()
                if not c:
                    return
                self._var_type.set("Продажа" if c["contract_type"] == "sale" else "Закупка")
                if c.get("payment_terms"):
                    self._var_payment.set(c["payment_terms"])
                if c.get("delivery_days"):
                    self._var_delivery.set(c["delivery_days"])
                cur.execute("SELECT name FROM counterparties WHERE id=%s",
                            (c["counterparty_id"],))
                r = cur.fetchone()
                if r:
                    self._combo_counter.set(r[0])
                cur.execute("""
                    SELECT ci.product_id, p.name||' ('||p.unit||')',
                           ci.quantity, ci.price, ci.amount
                    FROM contract_items ci
                    JOIN products p ON ci.product_id=p.id
                    WHERE ci.contract_id=%s
                """, (contract_id,))
                for row in cur.fetchall():
                    self._tree_items.insert("", "end", values=(
                        row[0], row[1],
                        f"{float(row[2]):.3f}",
                        f"{float(row[3]):.2f}",
                        f"{float(row[4]):.2f}",
                    ))
                self._recalc()
        finally:
            conn.close()


    def show_contract_detail(self, contract_id):
        f    = tk.Frame(self.content_container, bg=COLORS["bg"])
        conn = get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cur:
                cur.execute("""
                    SELECT c.*, cp.name as cp_name, cp.inn, cp.kpp, cp.address,
                           u.username as creator
                    FROM contracts c
                    LEFT JOIN counterparties cp ON c.counterparty_id=cp.id
                    LEFT JOIN users u ON c.created_by=u.id
                    WHERE c.id=%s
                """, (contract_id,))
                c = cur.fetchone()
                if not c:
                    messagebox.showerror("Ошибка", "Договор не найден")
                    self.show_contracts_list()
                    return
                hdr      = tk.Frame(f, bg=COLORS["bg"])
                hdr.pack(fill="x", pady=(0, 10))
                left_hdr = tk.Frame(hdr, bg=COLORS["bg"])
                left_hdr.pack(side="left", fill="y")
                tk.Label(
                    left_hdr, text=f"Договор № {c['contract_number']}",
                    font=("Segoe UI", 15, "bold"),
                    bg=COLORS["bg"], fg=COLORS["primary"],
                ).pack(side="left", anchor="s")
                st_clr = {"draft": COLORS["secondary"],
                          "review": "#856404", "approved": COLORS["success"]}
                st_txt = {"draft": "● Черновик",
                          "review": "● На согласовании", "approved": "✓ Утверждён"}
                tk.Label(
                    left_hdr,
                    text=f"  {st_txt.get(c['status'], c['status'])}",
                    font=("Segoe UI", 10, "bold"),
                    bg=COLORS["bg"],
                    fg=st_clr.get(c["status"], COLORS["secondary"]),
                ).pack(side="left", anchor="s", padx=8, pady=(0, 2))
                act = tk.Frame(hdr, bg=COLORS["bg"])
                act.pack(side="right")
                if (c["status"] == "draft"
                        and c["created_by"] == self.user["id"]
                        and can(self.user, "contract_edit")):
                    make_btn(act, "✏️ Редактировать",
                             lambda: self.show_contract_editor(contract_id),
                             COLORS["info"]).pack(side="left", padx=3)
                    make_btn(act, "📤 На согласование",
                             lambda: self._send_to_review(contract_id),
                             COLORS["success"]).pack(side="left", padx=3)
                if c["status"] == "review" and can(self.user, "contract_approve"):
                    make_btn(act, "✅ Утвердить",
                             lambda: self._approve_dialog(contract_id),
                             COLORS["success"]).pack(side="left", padx=3)
                    make_btn(act, "↩️ Вернуть",
                             lambda: self._return_dialog(contract_id),
                             COLORS["warning"], fg=COLORS["dark"]).pack(side="left", padx=3)
                if c["status"] == "approved" and can(self.user, "contract_export"):
                    make_btn(act, "📄 DOCX",
                             lambda: self.export_contract(contract_id, "docx"),
                             COLORS["info"]).pack(side="left", padx=3)
                    make_btn(act, "📄 PDF",
                             lambda: self.export_contract(contract_id, "pdf"),
                             COLORS["secondary"]).pack(side="left", padx=3)
                make_btn(act, "← Назад",
                         self.show_contracts_list,
                         COLORS["light"], fg=COLORS["dark"]).pack(side="left", padx=3)
                canvas = tk.Canvas(f, bg=COLORS["bg"], highlightthickness=0)
                sbar   = ttk.Scrollbar(f, orient="vertical", command=canvas.yview)
                canvas.configure(yscrollcommand=sbar.set)
                sbar.pack(side="right", fill="y")
                canvas.pack(side="left", fill="both", expand=True)
                inner  = tk.Frame(canvas, bg=COLORS["bg"])
                win_id = canvas.create_window((0, 0), window=inner, anchor="nw")
                inner.bind("<Configure>",
                           lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
                canvas.bind("<Configure>",
                            lambda e: canvas.itemconfig(win_id, width=e.width))


                def sec(title):
                    lf = tk.LabelFrame(
                        inner, text=f"  {title}  ",
                        bg=COLORS["card_bg"], font=("Segoe UI", 10, "bold"),
                        fg=COLORS["primary"], relief="solid", bd=1, padx=14, pady=8,
                    )
                    lf.pack(fill="x", pady=(0, 8), padx=2)
                    return lf


                def kv(parent, label, value, row):
                    tk.Label(parent, text=label, bg=COLORS["card_bg"],
                             font=("Segoe UI", 10, "bold"),
                             width=24, anchor="w").grid(
                        row=row, column=0, sticky="w", pady=3)
                    tk.Label(parent, text=str(value),
                             bg=COLORS["card_bg"], font=("Segoe UI", 10),
                             fg=COLORS["dark"]).grid(row=row, column=1, sticky="w", pady=3)
                s1 = sec("Основная информация")
                kv(s1, "Номер договора:", c["contract_number"], 0)
                kv(s1, "Тип:", "Продажа" if c["contract_type"] == "sale" else "Закупка", 1)
                kv(s1, "Условия оплаты:", c.get("payment_terms") or "-", 2)
                kv(s1, "Срок поставки:", c.get("delivery_days") or "-", 3)
                kv(s1, "Создал:", c["creator"], 4)
                kv(s1, "Дата создания:", c["created_at"].strftime("%d.%m.%Y %H:%M"), 5)
                if c["approved_at"]:
                    kv(s1, "Дата утверждения:", c["approved_at"].strftime("%d.%m.%Y %H:%M"), 6)
                s2 = sec("Контрагент")
                kv(s2, "Наименование:", c["cp_name"] or "-", 0)
                kv(s2, "ИНН:", c["inn"] or "-", 1)
                kv(s2, "КПП:", c["kpp"] or "-", 2)
                kv(s2, "Адрес:", c["address"] or "-", 3)
                s3 = sec("Позиции договора")
                tf3, tree3 = sortable_tree(
                    s3,
                    columns=("name", "qty", "unit", "price", "amount"),
                    headings=("Наименование", "Кол-во", "Ед. изм.", "Цена", "Сумма"),
                    widths=[320, 100, 90, 130, 150],
                    anchors={"qty": "center", "unit": "center", "price": "e", "amount": "e"},
                )
                tf3.pack(fill="x")
                cur.execute("""
                    SELECT p.name, ci.quantity, p.unit, ci.price, ci.amount
                    FROM contract_items ci
                    JOIN products p ON ci.product_id=p.id
                    WHERE ci.contract_id=%s
                """, (contract_id,))
                for row in cur.fetchall():
                    tree3.insert("", "end", values=(
                        row[0], f"{float(row[1]):.3f}", row[2],
                        f"{float(row[3]):,.2f} ₽", f"{float(row[4]):,.2f} ₽",
                    ))
                tf_tot = tk.Frame(inner, bg=COLORS["card_bg"],
                                  relief="solid", bd=1, padx=16, pady=10)
                tf_tot.pack(fill="x", pady=(0, 8), padx=2)
                tf_tot.columnconfigure(1, weight=1)
                ta = float(c["total_amount"]   or 0)
                va = float(c["vat_amount"]     or 0)
                tv = float(c["total_with_vat"] or 0)
                for r, (lbl, val, fg, sz, wt) in enumerate([
                    ("Итого без НДС:", f"{ta:,.2f} ₽", COLORS["info"],      11, "bold"),
                    ("НДС (20%):",     f"{va:,.2f} ₽", COLORS["secondary"], 10, "normal"),
                    ("ВСЕГО с НДС:",   f"{tv:,.2f} ₽", COLORS["success"],   12, "bold"),
                ]):
                    tk.Label(tf_tot, text=lbl, bg=COLORS["card_bg"],
                             font=("Segoe UI", 10, "bold")).grid(
                        row=r, column=0, sticky="w", pady=2)
                    tk.Label(tf_tot, text=val, bg=COLORS["card_bg"],
                             font=("Segoe UI", sz, wt), fg=fg).grid(
                        row=r, column=1, sticky="e", padx=16, pady=2)
                cur.execute("""
                    SELECT cc.comment_text, u.username, cc.created_at
                    FROM contract_comments cc
                    JOIN users u ON cc.author_id=u.id
                    WHERE cc.contract_id=%s ORDER BY cc.created_at DESC
                """, (contract_id,))
                comments = cur.fetchall()
                if comments:
                    s4 = sec("Комментарии по доработке")
                    for cm in comments:
                        cb = tk.Frame(s4, bg="#fff8e1", relief="solid", bd=1,
                                      padx=10, pady=6)
                        cb.pack(fill="x", pady=3)
                        tk.Label(
                            cb,
                            text=f"↩ {cm[1]}  •  {cm[2].strftime('%d.%m.%Y %H:%M')}",
                            bg="#fff8e1", font=("Segoe UI", 9, "bold"), fg="#856404",
                        ).pack(anchor="w")
                        tk.Label(cb, text=cm[0], bg="#fff8e1",
                                 font=("Segoe UI", 10),
                                 wraplength=800, justify="left").pack(anchor="w", pady=(3, 0))
        finally:
            conn.close()
        self._switch_content(f)


    def show_review_list(self):
        f   = tk.Frame(self.content_container, bg=COLORS["bg"])
        hdr = self._page_header(f, "Договоры на согласовании")
        toolbar = tk.Frame(hdr, bg=COLORS["bg"])
        toolbar.pack(side="right")
        make_btn(
            toolbar, "🔄 Обновить",
            lambda: self._load_review_contracts(tree),
            COLORS["info"],
        ).pack(side="left", padx=3)
        ff = tk.Frame(f, bg=COLORS["card_bg"], relief="solid", bd=1, padx=12, pady=8)
        ff.pack(fill="x", pady=(0, 8))
        tk.Label(ff, text="🔍  Поиск:", bg=COLORS["card_bg"],
                 font=("Segoe UI", 10)).pack(side="left")
        search_var = tk.StringVar()
        se = tk.Entry(
            ff, textvariable=search_var, font=("Segoe UI", 10),
            relief="solid", bd=1, width=30,
            highlightthickness=1, highlightbackground=COLORS["border"],
            highlightcolor=COLORS["primary"],
        )
        se.pack(side="left", padx=8, ipady=4)
        tf, tree = sortable_tree(
            f,
            columns=("id", "number", "type", "counter", "status", "total", "date"),
            headings=("ID", "Номер договора", "Тип", "Контрагент", "Статус", "Сумма с НДС", "Дата"),
            widths=[45, 160, 100, 280, 150, 150, 110],
            anchors={"id": "center", "type": "center", "status": "center",
                     "total": "e", "date": "center"},
        )
        tree.column("id", width=0, stretch=False)
        tf.pack(fill="both", expand=True)
        search_var.trace_add(
            "write",
            lambda *_: self._load_review_contracts(tree, search_var.get()),
        )
        self._load_review_contracts(tree)


        def on_double(event):
            sel = tree.selection()
            if sel:
                self.show_contract_detail(tree.item(sel[0])["values"][0])


        def on_right(event):
            row_id = tree.identify_row(event.y)
            if not row_id:
                return
            tree.selection_set(row_id)
            vals = tree.item(row_id)["values"]
            cid  = vals[0]
            menu = tk.Menu(
                self.root, tearoff=0, bg=COLORS["white"],
                fg=COLORS["dark"], font=("Segoe UI", 10),
                relief="solid", bd=1,
            )
            menu.add_command(
                label="📄  Просмотр",
                command=lambda: self.show_contract_detail(cid),
            )
            if can(self.user, "contract_approve"):
                menu.add_command(
                    label="✅  Утвердить",
                    command=lambda: self._approve_dialog(cid),
                )
            if can(self.user, "contract_return"):
                menu.add_command(
                    label="↩️  Вернуть на доработку",
                    command=lambda: self._return_dialog(cid),
                )
            menu.post(event.x_root, event.y_root)
        tree.bind("<Double-1>", on_double)
        tree.bind("<Button-3>", on_right)
        self._switch_content(f)


    def _load_review_contracts(self, tree, search=""):
        tree.delete(*tree.get_children())
        conn = get_connection()
        try:
            where_parts = ["c.status='review'"]
            if search:
                s = search.replace("'", "''")
                where_parts.append(
                    "(c.contract_number ILIKE '%{s}%' OR ct.name ILIKE '%{s}%')"
                )
            where = "WHERE " + " AND ".join(where_parts)
            with conn.cursor() as cur:
                cur.execute(
                    "SELECT c.id, c.contract_number, "
                    "CASE WHEN c.contract_type='purchase' THEN 'Закупка' ELSE 'Продажа' END, "
                    "COALESCE(ct.name,'Не указан'), "
                    "'На согласовании', "
                    "ROUND(c.total_with_vat,2), "
                    "TO_CHAR(c.created_at,'DD.MM.YYYY') "
                    "FROM contracts c "
                    "LEFT JOIN counterparties ct ON c.counterparty_id=ct.id "
                    + where +
                    " ORDER BY c.created_at DESC"
                )
                for i, row in enumerate(cur.fetchall()):
                    v = list(row)
                    try:
                        v[5] = f"{float(v[5]):,.2f} ₽"
                    except Exception:
                        v[5] = "0.00 ₽"
                    tree.insert("", "end", values=v, tags=("review",))
        finally:
            conn.close()


    def _send_to_review(self, contract_id, tree=None):
        if not can(self.user, "contract_send_review"):
            messagebox.showwarning("Доступ запрещён",
                                   "У вас нет прав для отправки на согласование")
            return
        conn = get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute("UPDATE contracts SET status='review' WHERE id=%s", (contract_id,))
                log_action(conn, self.user["id"], "Отправка на согласование",
                           "contract", contract_id)
            conn.commit()
            messagebox.showinfo("Успех", "Договор отправлен на согласование")
            if tree:
                self._load_contracts(tree)
            else:
                self.show_contracts_list()
        except Exception as e:
            conn.rollback()
            messagebox.showerror("Ошибка", str(e))
        finally:
            conn.close()


    def _approve_dialog(self, contract_id):
        if not can(self.user, "contract_approve"):
            messagebox.showwarning("Доступ запрещён",
                                   "У вас нет прав для утверждения договоров")
            return
        if not messagebox.askyesno(
            "Утверждение",
            "Вы уверены, что хотите утвердить этот договор?\n"
            "После утверждения редактирование будет заблокировано.",
        ):
            return
        conn = get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute(
                    "UPDATE contracts SET status='approved', approved_at=NOW() WHERE id=%s",
                    (contract_id,),
                )
                log_action(conn, self.user["id"], "Утверждение договора",
                           "contract", contract_id)
            conn.commit()
            messagebox.showinfo("Успех", "Договор утверждён.")
            self.show_contracts_list()
        except Exception as e:
            conn.rollback()
            messagebox.showerror("Ошибка", str(e))
        finally:
            conn.close()


    def _return_dialog(self, contract_id):
        if not can(self.user, "contract_return"):
            messagebox.showwarning("Доступ запрещён",
                                   "У вас нет прав для возврата договора")
            return
        dlg = tk.Toplevel(self.root)
        dlg.title("Возврат на доработку")
        dlg.geometry("540x300")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.configure(bg=COLORS["bg"])
        hdr = tk.Frame(dlg, bg=COLORS["warning_dark"], pady=12)
        hdr.pack(fill="x")
        tk.Label(hdr, text="Возврат договора на доработку",
                 font=("Segoe UI", 13, "bold"),
                 bg=COLORS["warning_dark"], fg="white").pack()
        body = tk.Frame(dlg, bg=COLORS["bg"], padx=16, pady=10)
        body.pack(fill="both", expand=True)
        tk.Label(body, text="Укажите причину возврата:",
                 font=("Segoe UI", 10, "bold"),
                 fg=COLORS["danger"], bg=COLORS["bg"]).pack(anchor="w", pady=(0, 4))
        ct = scrolledtext.ScrolledText(body, font=("Segoe UI", 10), height=7,
                                       relief="solid", bd=1)
        ct.pack(fill="both", expand=True, pady=(0, 8))


        def save():
            comment = ct.get("1.0", "end-1c").strip()
            if not comment:
                messagebox.showwarning("Внимание", "Укажите причину возврата", parent=dlg)
                return
            conn = get_connection()
            try:
                with conn.cursor() as cur:
                    cur.execute("UPDATE contracts SET status='draft' WHERE id=%s", (contract_id,))
                    cur.execute("""
                        INSERT INTO contract_comments(contract_id, author_id, comment_text)
                        VALUES(%s,%s,%s)
                    """, (contract_id, self.user["id"], comment))
                    log_action(conn, self.user["id"], "Возврат на доработку",
                               "contract", contract_id)
                conn.commit()
                messagebox.showinfo("Успех", "Договор возвращён на доработку")
                dlg.destroy()
                self.show_contracts_list()
            except Exception as e:
                conn.rollback()
                messagebox.showerror("Ошибка", str(e))
            finally:
                conn.close()
        bf = tk.Frame(body, bg=COLORS["bg"])
        bf.pack()
        make_btn(bf, "↩️ Вернуть на доработку",
                 save, COLORS["warning"], fg=COLORS["dark"]).pack(side="left", padx=6)
        make_btn(bf, "✕ Отмена",
                 dlg.destroy, COLORS["light"], fg=COLORS["dark"]).pack(side="left", padx=6)


    def _delete_contract(self, contract_id, tree=None):
        if not can(self.user, "contract_delete"):
            messagebox.showwarning("Доступ запрещён",
                                   "У вас нет прав для удаления договоров")
            return
        if not messagebox.askyesno("Удаление",
                                   "Вы уверены, что хотите удалить этот договор?"):
            return
        conn = get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute("DELETE FROM contracts WHERE id=%s", (contract_id,))
                log_action(conn, self.user["id"], "Удаление договора",
                           "contract", contract_id)
            conn.commit()
            messagebox.showinfo("Успех", "Договор удалён")
            if tree:
                self._load_contracts(tree)
            else:
                self.show_contracts_list()
        except Exception as e:
            conn.rollback()
            messagebox.showerror("Ошибка", str(e))
        finally:
            conn.close()


    def export_contract(self, contract_id, fmt="docx"):
        if not can(self.user, "contract_export"):
            messagebox.showwarning("Доступ запрещён",
                                   "У вас нет прав для экспорта договоров")
            return
        conn = get_connection()
        try:
            with conn.cursor(cursor_factory=psycopg2.extras.DictCursor) as cur:
                cur.execute("""
                    SELECT c.*, cp.name as cp_name, cp.inn, cp.kpp, cp.address,
                           u.username as creator
                    FROM contracts c
                    LEFT JOIN counterparties cp ON c.counterparty_id=cp.id
                    LEFT JOIN users u ON c.created_by=u.id
                    WHERE c.id=%s
                """, (contract_id,))
                c = cur.fetchone()
                if not c:
                    messagebox.showerror("Ошибка", "Договор не найден")
                    return
                if c["status"] != "approved":
                    messagebox.showwarning("Внимание",
                                           "Экспортировать можно только утверждённые договоры")
                    return
                cur.execute("""
                    SELECT p.name, ci.quantity, p.unit, ci.price, ci.amount
                    FROM contract_items ci
                    JOIN products p ON ci.product_id=p.id
                    WHERE ci.contract_id=%s
                """, (contract_id,))
                items = cur.fetchall()
            ta   = float(c["total_amount"]   or 0)
            va   = float(c["vat_amount"]     or 0)
            tv   = float(c["total_with_vat"] or 0)
            base = c["contract_number"].replace("/", "-").replace("\\", "-")
            path = filedialog.asksaveasfilename(
                defaultextension=f".{fmt}",
                filetypes=[(f"{fmt.upper()} файлы", f"*.{fmt}"), ("Все файлы", "*.*")],
                initialfile=f"Contract_{base}.{fmt}",
                title="Сохранить документ",
            )
            if not path:
                return
            if fmt == "docx":
                self._export_docx(c, items, ta, va, tv, path)
            else:
                self._export_pdf(c, items, ta, va, tv, path)
            log_action(conn, self.user["id"], f"Экспорт {fmt.upper()}",
                       "contract", contract_id)
            conn.commit()
            if messagebox.askyesno("Готово", f"Файл сохранён:\n{path}\n\nОткрыть файл?"):
                os.startfile(path)
        except Exception as e:
            try:
                conn.rollback()
            except Exception:
                pass
            messagebox.showerror("Ошибка экспорта", str(e))
        finally:
            conn.close()


    def _export_docx(self, c, items, ta, va, tv, path):
        _export_docx_func(c, items, ta, va, tv, path)


    def _export_pdf(self, c, items, ta, va, tv, path):
        _export_pdf_func(c, items, ta, va, tv, path)


    def show_references(self):
        if not can(self.user, "nav_references"):
            messagebox.showwarning("Доступ запрещён", "У вас нет доступа к справочникам")
            return
        f = tk.Frame(self.content_container, bg=COLORS["bg"])
        self._page_header(f, "Справочники")
        switch_frame = tk.Frame(f, bg=COLORS["sidebar"], height=40)
        switch_frame.pack(fill="x", pady=(0, 0))
        btn_counter = tk.Button(
            switch_frame, text="  📚  Контрагенты",
            font=("Segoe UI", 10),
            bg=COLORS["sidebar_active"], fg=COLORS["primary"],
            relief="flat", anchor="w", padx=12, pady=10,
            bd=0, cursor="hand2",
            command=lambda: self._switch_ref_tab(btn_counter, btn_prod, frame_counter, frame_products)
        )
        btn_counter.pack(side="left", fill="y")
        btn_prod = tk.Button(
            switch_frame, text="  📦  Номенклатура",
            font=("Segoe UI", 10),
            bg=COLORS["sidebar"], fg=COLORS["sidebar_text"],
            relief="flat", anchor="w", padx=12, pady=10,
            bd=0, cursor="hand2",
            command=lambda: self._switch_ref_tab(btn_prod, btn_counter, frame_products, frame_counter)
        )
        btn_prod.pack(side="left", fill="y")
        frame_counter = tk.Frame(f, bg=COLORS["white"])
        frame_counter.pack(fill="both", expand=True)
        self._build_counterparties_tab(frame_counter)
        frame_products = tk.Frame(f, bg=COLORS["white"])
        self._build_products_tab(frame_products)
        self._ref_btns = [btn_counter, btn_prod]
        self._ref_frames = [frame_counter, frame_products]
        self._switch_content(f)


    def _switch_ref_tab(self, active_btn, inactive_btn, active_frame, inactive_frame):
        active_btn.config(
            bg=COLORS["sidebar_active"],
            fg=COLORS["primary"],
            font=("Segoe UI", 10, "bold")
        )
        inactive_btn.config(
            bg=COLORS["sidebar"],
            fg=COLORS["sidebar_text"],
            font=("Segoe UI", 10)
        )
        inactive_frame.pack_forget()
        active_frame.pack(fill="both", expand=True)


    def _build_counterparties_tab(self, parent):
        can_edit = can(self.user, "ref_counterparties_edit")
        bf = tk.Frame(parent, bg=COLORS["white"], padx=8, pady=8)
        bf.pack(fill="x")
        if can_edit:
            make_btn(bf, "➕ Добавить",
                     self._add_counterparty_dlg, COLORS["success"]).pack(side="left", padx=(0, 4))
        sf = tk.Frame(parent, bg=COLORS["white"], padx=8, pady=4)
        sf.pack(fill="x")
        tk.Label(sf, text="🔍", bg=COLORS["white"],
                 font=("Segoe UI", 12)).pack(side="left")
        sv = tk.StringVar()
        tk.Entry(
            sf, textvariable=sv, font=("Segoe UI", 10),
            relief="solid", bd=1, width=32,
            highlightthickness=1, highlightbackground=COLORS["border"],
            highlightcolor=COLORS["primary"],
        ).pack(side="left", padx=6, ipady=4)
        tf, self._cp_tree = sortable_tree(
            parent,
            columns=("id", "name", "inn", "kpp", "phone", "email"),
            headings=("ID", "Наименование", "ИНН", "КПП", "Телефон", "Email"),
            widths=[50, 260, 120, 120, 150, 220],
        )
        self._cp_tree.column("id", width=0, stretch=False)
        tf.pack(fill="both", expand=True, padx=8, pady=6)


        def edit_cp(event=None):
            if not can_edit:
                return
            sel = self._cp_tree.selection()
            if sel:
                self._add_counterparty_dlg(self._cp_tree.item(sel[0])["values"][0])


        def del_cp():
            if not can_edit:
                messagebox.showwarning("Доступ запрещён",
                                       "У вас нет прав для удаления контрагентов")
                return
            sel = self._cp_tree.selection()
            if not sel:
                return
            v = self._cp_tree.item(sel[0])["values"]
            if not messagebox.askyesno("Удаление", f"Удалить контрагента «{v[1]}»?"):
                return
            conn = get_connection()
            try:
                with conn.cursor() as cur:
                    cur.execute("DELETE FROM counterparties WHERE id=%s", (v[0],))
                    log_action(conn, self.user["id"],
                               "Удаление контрагента", "counterparty", v[0])
                conn.commit()
                self._load_counterparties(sv.get())
            except Exception as e:
                conn.rollback()
                messagebox.showerror("Ошибка", str(e))
            finally:
                conn.close()
        if can_edit:
            make_btn(bf, "✏️ Редактировать",
                     edit_cp, COLORS["info"]).pack(side="left", padx=4)
            make_btn(bf, "🗑 Удалить",
                     del_cp, COLORS["danger"]).pack(side="left", padx=4)
            self._cp_tree.bind("<Double-1>", edit_cp)
        make_btn(bf, "🔄 Обновить",
                 lambda: self._load_counterparties(sv.get()),
                 COLORS["secondary"]).pack(side="left", padx=4)
        sv.trace_add("write", lambda *_: self._load_counterparties(sv.get()))
        self._load_counterparties()


    def _load_counterparties(self, search=""):
        self._cp_tree.delete(*self._cp_tree.get_children())
        conn = get_connection()
        try:
            with conn.cursor() as cur:
                q = f"%{search}%"
                cur.execute("""
                    SELECT id,name,inn,kpp,phone,email FROM counterparties
                    WHERE name ILIKE %s OR inn ILIKE %s ORDER BY name
                """, (q, q))
                for i, r in enumerate(cur.fetchall()):
                    self._cp_tree.insert("", "end", values=r,
                                         tags=("even" if i % 2 == 0 else "odd",))
        finally:
            conn.close()


    def _add_counterparty_dlg(self, edit_id=None):
        title = "Новый контрагент" if not edit_id else "Редактирование контрагента"
        dlg   = tk.Toplevel(self.root)
        dlg.title(title)
        dlg.geometry("520x400")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)
        dlg.configure(bg=COLORS["bg"])
        hdr = tk.Frame(dlg, bg=COLORS["primary"], pady=14)
        hdr.pack(fill="x")
        tk.Label(hdr, text=title, font=("Segoe UI", 13, "bold"),
                 bg=COLORS["primary"], fg="white").pack()
        body = tk.Frame(dlg, bg=COLORS["bg"], padx=22, pady=14)
        body.pack(fill="both", expand=True)
        body.columnconfigure(1, weight=1)
        e_name  = labeled_entry(body, "Наименование", 0, required=True, bg=COLORS["bg"])
        e_inn   = labeled_entry(body, "ИНН",          1, bg=COLORS["bg"])
        e_kpp   = labeled_entry(body, "КПП",          2, bg=COLORS["bg"])
        e_addr  = labeled_entry(body, "Адрес",        3, bg=COLORS["bg"])
        e_phone = labeled_entry(body, "Телефон",      4, bg=COLORS["bg"])
        e_email = labeled_entry(body, "Email",        5, bg=COLORS["bg"])
        if edit_id:
            conn = get_connection()
            try:
                with conn.cursor() as cur:
                    cur.execute(
                        "SELECT name,inn,kpp,address,phone,email "
                        "FROM counterparties WHERE id=%s", (edit_id,))
                    r = cur.fetchone()
                    if r:
                        for e, v in zip([e_name, e_inn, e_kpp, e_addr, e_phone, e_email], r):
                            e.insert(0, v or "")
            finally:
                conn.close()


        def save():
            name = e_name.get().strip()
            if not name:
                messagebox.showwarning("Внимание", "Наименование обязательно", parent=dlg)
                return
            conn = get_connection()
            try:
                vals = (name, e_inn.get().strip(), e_kpp.get().strip(),
                        e_addr.get().strip(), e_phone.get().strip(), e_email.get().strip())
                with conn.cursor() as cur:
                    if edit_id:
                        cur.execute("""
                            UPDATE counterparties
                            SET name=%s,inn=%s,kpp=%s,address=%s,phone=%s,email=%s
                            WHERE id=%s
                        """, vals + (edit_id,))
                        log_action(conn, self.user["id"],
                                   "Редактирование контрагента", "counterparty", edit_id)
                    else:
                        cur.execute("""
                            INSERT INTO counterparties(name,inn,kpp,address,phone,email)
                            VALUES(%s,%s,%s,%s,%s,%s)
                        """, vals)
                        log_action(conn, self.user["id"],
                                   "Добавление контрагента", "counterparty")
                conn.commit()
                dlg.destroy()
                self._load_counterparties()
            except Exception as e:
                conn.rollback()
                messagebox.showerror("Ошибка", str(e), parent=dlg)
            finally:
                conn.close()
        bf = tk.Frame(dlg, bg=COLORS["bg"], pady=8)
        bf.pack()
        make_btn(bf, "💾 Сохранить",
                 save, COLORS["success"]).pack(side="left", padx=6)
        make_btn(bf, "✕ Отмена",
                 dlg.destroy, COLORS["light"], fg=COLORS["dark"]).pack(side="left", padx=6)


    def _build_products_tab(self, parent):
        can_edit = can(self.user, "ref_products_edit")
        bf = tk.Frame(parent, bg=COLORS["white"], padx=8, pady=8)
        bf.pack(fill="x")
        if can_edit:
            make_btn(bf, "➕ Добавить",
                     self._add_product_dlg, COLORS["success"]).pack(side="left", padx=(0, 4))
        sf = tk.Frame(parent, bg=COLORS["white"], padx=8, pady=4)
        sf.pack(fill="x")
        tk.Label(sf, text="🔍", bg=COLORS["white"],
                 font=("Segoe UI", 12)).pack(side="left")
        sv = tk.StringVar()
        tk.Entry(
            sf, textvariable=sv, font=("Segoe UI", 10),
            relief="solid", bd=1, width=32,
            highlightthickness=1, highlightbackground=COLORS["border"],
            highlightcolor=COLORS["primary"],
        ).pack(side="left", padx=6, ipady=4)
        tf, self._prod_tree = sortable_tree(
            parent,
            columns=("id", "name", "unit", "price"),
            headings=("ID", "Наименование", "Ед. изм.", "Цена"),
            widths=[50, 430, 130, 150],
            anchors={"price": "e"},
        )
        self._prod_tree.column("id", width=0, stretch=False)
        tf.pack(fill="both", expand=True, padx=8, pady=6)


        def edit_prod(event=None):
            if not can_edit:
                return
            sel = self._prod_tree.selection()
            if sel:
                self._add_product_dlg(self._prod_tree.item(sel[0])["values"][0])


        def del_prod():
            if not can_edit:
                messagebox.showwarning("Доступ запрещён",
                                       "У вас нет прав для удаления товаров")
                return
            sel = self._prod_tree.selection()
            if not sel:
                return
            v = self._prod_tree.item(sel[0])["values"]
            if not messagebox.askyesno("Удаление", f"Удалить товар «{v[1]}»?"):
                return
            conn = get_connection()
            try:
                with conn.cursor() as cur:
                    cur.execute("DELETE FROM products WHERE id=%s", (v[0],))
                    log_action(conn, self.user["id"], "Удаление товара", "product", v[0])
                conn.commit()
                self._load_products(sv.get())
            except Exception as e:
                conn.rollback()
                messagebox.showerror("Ошибка", str(e))
            finally:
                conn.close()
        if can_edit:
            make_btn(bf, "✏️ Редактировать",
                     edit_prod, COLORS["info"]).pack(side="left", padx=4)
            make_btn(bf, "🗑 Удалить",
                     del_prod, COLORS["danger"]).pack(side="left", padx=4)
            self._prod_tree.bind("<Double-1>", edit_prod)
        make_btn(bf, "🔄 Обновить",
                 lambda: self._load_products(sv.get()),
                 COLORS["secondary"]).pack(side="left", padx=4)
        sv.trace_add("write", lambda *_: self._load_products(sv.get()))
        self._load_products()


    def _load_products(self, search=""):
        self._prod_tree.delete(*self._prod_tree.get_children())
        conn = get_connection()
        try:
            with conn.cursor() as cur:
                q = f"%{search}%"
                cur.execute(
                    "SELECT id,name,unit,price FROM products "
                    "WHERE name ILIKE %s ORDER BY name", (q,))
                for i, r in enumerate(cur.fetchall()):
                    v = list(r)
                    try:
                        v[3] = f"{float(v[3]):,.2f} ₽"
                    except Exception:
                        v[3] = "0.00 ₽"
                    self._prod_tree.insert("", "end", values=v,
                                          tags=("even" if i % 2 == 0 else "odd",))
        finally:
            conn.close()


    def _add_product_dlg(self, edit_id=None):
        title = "Новый товар" if not edit_id else "Редактирование товара"
        dlg   = tk.Toplevel(self.root)
        dlg.title(title)
        dlg.geometry("460x280")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)
        dlg.configure(bg=COLORS["bg"])
        hdr = tk.Frame(dlg, bg=COLORS["primary"], pady=14)
        hdr.pack(fill="x")
        tk.Label(hdr, text=title, font=("Segoe UI", 13, "bold"),
                 bg=COLORS["primary"], fg="white").pack()
        body = tk.Frame(dlg, bg=COLORS["bg"], padx=22, pady=14)
        body.pack(fill="both", expand=True)
        body.columnconfigure(1, weight=1)
        e_name  = labeled_entry(body, "Наименование", 0, required=True, bg=COLORS["bg"])
        e_unit  = labeled_entry(body, "Ед. изм.",     1, required=True, bg=COLORS["bg"])
        e_price = labeled_entry(body, "Цена",         2, required=True, bg=COLORS["bg"])
        if edit_id:
            conn = get_connection()
            try:
                with conn.cursor() as cur:
                    cur.execute("SELECT name,unit,price FROM products WHERE id=%s", (edit_id,))
                    r = cur.fetchone()
                    if r:
                        e_name.insert(0, r[0])
                        e_unit.insert(0, r[1])
                        e_price.insert(0, str(r[2]))
            finally:
                conn.close()


        def save():
            name = e_name.get().strip()
            unit = e_unit.get().strip()
            try:
                price = float(e_price.get().replace(",", "."))
                if price < 0:
                    raise ValueError
            except ValueError:
                messagebox.showwarning("Ошибка", "Введите корректную цену (≥ 0)", parent=dlg)
                return
            if not name or not unit:
                messagebox.showwarning("Внимание", "Заполните все обязательные поля",
                                       parent=dlg)
                return
            conn = get_connection()
            try:
                with conn.cursor() as cur:
                    if edit_id:
                        cur.execute(
                            "UPDATE products SET name=%s,unit=%s,price=%s WHERE id=%s",
                            (name, unit, price, edit_id))
                        log_action(conn, self.user["id"],
                                   "Редактирование товара", "product", edit_id)
                    else:
                        cur.execute(
                            "INSERT INTO products(name,unit,price) VALUES(%s,%s,%s)",
                            (name, unit, price))
                        log_action(conn, self.user["id"], "Добавление товара", "product")
                conn.commit()
                dlg.destroy()
                self._load_products()
            except Exception as e:
                conn.rollback()
                messagebox.showerror("Ошибка", str(e), parent=dlg)
            finally:
                conn.close()
        bf = tk.Frame(dlg, bg=COLORS["bg"], pady=8)
        bf.pack()
        make_btn(bf, "💾 Сохранить",
                 save, COLORS["success"]).pack(side="left", padx=6)
        make_btn(bf, "✕ Отмена",
                 dlg.destroy, COLORS["light"], fg=COLORS["dark"]).pack(side="left", padx=6)


    def show_users(self):
        if not can(self.user, "users_manage"):
            messagebox.showwarning("Доступ запрещён",
                                   "У вас нет прав для управления пользователями")
            return
        f = tk.Frame(self.content_container, bg=COLORS["bg"])
        self._page_header(f, "Управление пользователями",
                          "Создание учётных записей и назначение ролей")
        bf = tk.Frame(f, bg=COLORS["bg"])
        bf.pack(fill="x", pady=(0, 8))
        make_btn(bf, "➕ Добавить пользователя",
                 self._add_user_dlg, COLORS["success"]).pack(side="left", padx=(0, 4))
        make_btn(bf, "✏️ Изменить",
                 self._edit_user_dlg, COLORS["info"]).pack(side="left", padx=4)
        make_btn(bf, "🗑 Удалить",
                 self._del_user, COLORS["danger"]).pack(side="left", padx=4)
        make_btn(bf, "🔄 Обновить",
                 self._load_users, COLORS["secondary"]).pack(side="left", padx=4)
        tf, self._users_tree = sortable_tree(
            f,
            columns=("id", "username", "role", "created"),
            headings=("ID", "Логин", "Роль", "Дата создания"),
            widths=[50, 200, 280, 200],
            anchors={"id": "center", "created": "center"},
        )
        self._users_tree.column("id", width=0, stretch=False)
        tf.pack(fill="both", expand=True)
        self._load_users()
        self._switch_content(f)


    def _load_users(self):
        self._users_tree.delete(*self._users_tree.get_children())
        conn = get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute("""
                    SELECT u.id, u.username, r.name,
                           TO_CHAR(u.created_at,'DD.MM.YYYY HH24:MI')
                    FROM users u JOIN roles r ON u.role_id=r.id
                    ORDER BY u.id
                """)
                role_names = {v[1]: v[0] for v in ROLE_MAP.values()}
                for i, r in enumerate(cur.fetchall()):
                    v    = list(r)
                    v[2] = role_names.get(v[2], v[2])
                    self._users_tree.insert("", "end", values=v,
                                           tags=("even" if i % 2 == 0 else "odd",))
        finally:
            conn.close()


    def _add_user_dlg(self, edit_id=None):
        title = "Новый пользователь" if not edit_id else "Редактирование пользователя"
        dlg   = tk.Toplevel(self.root)
        dlg.title(title)
        dlg.geometry("460x300")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.resizable(False, False)
        dlg.configure(bg=COLORS["bg"])
        hdr = tk.Frame(dlg, bg=COLORS["primary"], pady=14)
        hdr.pack(fill="x")
        tk.Label(hdr, text=title, font=("Segoe UI", 13, "bold"),
                 bg=COLORS["primary"], fg="white").pack()
        body = tk.Frame(dlg, bg=COLORS["bg"], padx=22, pady=14)
        body.pack(fill="both", expand=True)
        body.columnconfigure(1, weight=1)
        e_login = labeled_entry(body, "Логин",  0, required=True,        bg=COLORS["bg"])
        e_pass  = labeled_entry(body, "Пароль", 1, required=not edit_id, bg=COLORS["bg"])
        if edit_id:
            tk.Label(body, text="(оставьте пустым — без изменений)",
                     font=("Segoe UI", 8), fg=COLORS["secondary"],
                     bg=COLORS["bg"]).grid(row=1, column=1, sticky="e")
        tk.Label(body, text="Роль:", bg=COLORS["bg"], font=("Segoe UI", 10),
                 ).grid(row=2, column=0, sticky="w",
                                           padx=(0, 10), pady=4)
        role_var      = tk.StringVar()
        roles_display = [v[0] for v in ROLE_MAP.values()]
        ttk.Combobox(body, textvariable=role_var, values=roles_display,
                     state="readonly", font=("Segoe UI", 10)).grid(
            row=2, column=1, sticky="ew", pady=4, ipady=4)
        if edit_id:
            conn = get_connection()
            try:
                with conn.cursor() as cur:
                    cur.execute("SELECT username, role_id FROM users WHERE id=%s", (edit_id,))
                    r = cur.fetchone()
                    if r:
                        e_login.insert(0, r[0])
                        role_var.set(ROLE_MAP[r[1]][0])
            finally:
                conn.close()
        else:
            role_var.set(roles_display[1])


        def save():
            login     = e_login.get().strip()
            pw        = e_pass.get().strip()
            role_name = role_var.get()
            if not login or not role_name:
                messagebox.showwarning("Внимание", "Заполните обязательные поля",
                                       parent=dlg)
                return
            if not edit_id and not pw:
                messagebox.showwarning("Внимание", "Введите пароль", parent=dlg)
                return
            role_id = next((k for k, v in ROLE_MAP.items() if v[0] == role_name), None)
            if not role_id:
                messagebox.showerror("Ошибка", "Выберите роль", parent=dlg)
                return
            conn = get_connection()
            try:
                with conn.cursor() as cur:
                    if edit_id:
                        if pw:
                            cur.execute(
                                "UPDATE users SET username=%s,password=%s,"
                                "role_id=%s WHERE id=%s",
                                (login, pw, role_id, edit_id))
                        else:
                            cur.execute(
                                "UPDATE users SET username=%s,role_id=%s WHERE id=%s",
                                (login, role_id, edit_id))
                        log_action(conn, self.user["id"],
                                   "Редактирование пользователя", "user", edit_id)
                    else:
                        cur.execute(
                            "INSERT INTO users(username,password,role_id) "
                            "VALUES(%s,%s,%s)",
                            (login, pw, role_id))
                        log_action(conn, self.user["id"], "Создание пользователя", "user")
                conn.commit()
                dlg.destroy()
                self._load_users()
            except Exception as e:
                conn.rollback()
                messagebox.showerror("Ошибка", str(e), parent=dlg)
            finally:
                conn.close()
        bf = tk.Frame(dlg, bg=COLORS["bg"], pady=8)
        bf.pack()
        make_btn(bf, "💾 Сохранить",
                 save, COLORS["success"]).pack(side="left", padx=6)
        make_btn(bf, "✕ Отмена",
                 dlg.destroy, COLORS["light"], fg=COLORS["dark"]).pack(side="left", padx=6)


    def _edit_user_dlg(self):
        sel = self._users_tree.selection()
        if not sel:
            messagebox.showwarning("Внимание", "Выберите пользователя")
            return
        self._add_user_dlg(self._users_tree.item(sel[0])["values"][0])


    def _del_user(self):
        sel = self._users_tree.selection()
        if not sel:
            messagebox.showwarning("Внимание", "Выберите пользователя")
            return
        v = self._users_tree.item(sel[0])["values"]
        if v[0] == self.user["id"]:
            messagebox.showerror("Ошибка", "Нельзя удалить самого себя")
            return
        if not messagebox.askyesno("Удаление", f"Удалить пользователя «{v[1]}»?"):
            return
        conn = get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute("DELETE FROM users WHERE id=%s", (v[0],))
                log_action(conn, self.user["id"], "Удаление пользователя", "user", v[0])
            conn.commit()
            self._load_users()
        except Exception as e:
            conn.rollback()
            messagebox.showerror("Ошибка", str(e))
        finally:
            conn.close()


    def show_audit_log(self):
        if not can(self.user, "audit_view"):
            messagebox.showwarning("Доступ запрещён",
                                   "У вас нет доступа к журналу действий")
            return
        f = tk.Frame(self.content_container, bg=COLORS["bg"])
        self._page_header(f, "Журнал действий", "Последние 500 записей")
        ff = tk.Frame(f, bg=COLORS["card_bg"], relief="solid", bd=1, padx=12, pady=8)
        ff.pack(fill="x", pady=(0, 8))
        tk.Label(ff, text="🔍  Поиск:", bg=COLORS["card_bg"],
                 font=("Segoe UI", 10)).pack(side="left")
        sv = tk.StringVar()
        tk.Entry(
            ff, textvariable=sv, font=("Segoe UI", 10),
            relief="solid", bd=1, width=28,
            highlightthickness=1, highlightbackground=COLORS["border"],
            highlightcolor=COLORS["primary"],
        ).pack(side="left", padx=8, ipady=4)
        tk.Label(ff, text="Пользователь:", bg=COLORS["card_bg"],
                 font=("Segoe UI", 10)).pack(side="left", padx=(12, 4))
        user_var = tk.StringVar(value="Все")
        self._audit_user_cb = ttk.Combobox(
            ff, textvariable=user_var, values=["Все"],
            state="readonly", width=18, font=("Segoe UI", 10),
        )
        self._audit_user_cb.pack(side="left")
        make_btn(ff, "🔄 Обновить",
                 lambda: self._load_audit(tree, sv.get(), user_var.get()),
                 COLORS["info"]).pack(side="left", padx=10)
        tf, tree = sortable_tree(
            f,
            columns=("time", "user", "action"),
            headings=("Дата / Время", "Пользователь", "Действие"),
            widths=[180, 200, 700],
            anchors={"time": "center", "user": "center"},
        )
        tf.pack(fill="both", expand=True)
        conn = get_connection()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT DISTINCT username FROM users ORDER BY username")
                self._audit_user_cb["values"] = ["Все"] + [r[0] for r in cur.fetchall()]
        finally:
            conn.close()
        sv.trace_add("write",       lambda *_: self._load_audit(tree, sv.get(), user_var.get()))
        user_var.trace_add("write", lambda *_: self._load_audit(tree, sv.get(), user_var.get()))
        self._load_audit(tree)
        self._switch_content(f)


    def _load_audit(self, tree, search="", user_filter="Все"):
        tree.delete(*tree.get_children())
        conn = get_connection()
        try:
            with conn.cursor() as cur:
                params     = []
                conditions = []
                if search:
                    conditions.append("(u.username ILIKE %s OR a.action ILIKE %s)")
                    q = f"%{search}%"
                    params.extend([q, q])
                if user_filter and user_filter != "Все":
                    conditions.append("u.username = %s")
                    params.append(user_filter)
                where = ("WHERE " + " AND ".join(conditions)) if conditions else ""
                cur.execute(f"""
                    SELECT a.created_at, u.username, a.action
                    FROM audit_log a
                    JOIN users u ON a.user_id=u.id
                    {where}
                    ORDER BY a.created_at DESC
                    LIMIT 500
                """, params)
                for i, r in enumerate(cur.fetchall()):
                    v    = list(r)
                    v[0] = v[0].strftime("%d.%m.%Y %H:%M:%S")
                    tree.insert("", "end", values=v,
                                tags=("even" if i % 2 == 0 else "odd",))
        finally:
            conn.close()


    def show_backup(self):
        if not can(self.user, "nav_backup"):
            messagebox.showwarning("Доступ запрещён",
                                   "У вас нет прав для создания резервных копий")
            return
        f = tk.Frame(self.content_container, bg=COLORS["bg"])
        self._page_header(f, "Резервное копирование БД")
        card = tk.Frame(f, bg=COLORS["card_bg"], relief="solid", bd=1, padx=26, pady=20)
        card.pack(fill="x", pady=(0, 10))
        tk.Label(card, text="💾  Создание резервной копии PostgreSQL",
                 font=("Segoe UI", 13, "bold"),
                 bg=COLORS["card_bg"], fg=COLORS["primary"]).pack(anchor="w", pady=(0, 6))
        tf = tk.Frame(card, bg=COLORS["card_bg"])
        tf.pack(fill="x", pady=(0, 10))
        tk.Label(tf, text="Директория:", bg=COLORS["card_bg"],
                 font=("Segoe UI", 10, "bold")).pack(side="left")
        path_var = tk.StringVar(value=os.path.expanduser("~\\Desktop"))
        tk.Entry(
            tf, textvariable=path_var, font=("Segoe UI", 10),
            relief="solid", bd=1, width=44,
            highlightthickness=1, highlightbackground=COLORS["border"],
            highlightcolor=COLORS["primary"],
        ).pack(side="left", padx=8, ipady=4)
        make_btn(tf, "📁 Выбрать",
                 lambda: path_var.set(filedialog.askdirectory() or path_var.get()),
                 COLORS["secondary"]).pack(side="left")
        log_box = scrolledtext.ScrolledText(
            card, font=("Consolas", 9), height=8,
            bg="#f8f9fa", fg=COLORS["dark"],
            relief="solid", bd=1, state="disabled",
        )
        log_box.pack(fill="x", pady=(0, 8))


        def log(text):
            log_box.config(state="normal")
            log_box.insert("end", text + "\n")
            log_box.see("end")
            log_box.config(state="disabled")


        def run_backup():
            import subprocess
            dest = path_var.get().strip()
            if not dest or not os.path.isdir(dest):
                messagebox.showwarning("Внимание", "Выберите существующую директорию")
                return
            ts    = datetime.now().strftime("%Y%m%d_%H%M%S")
            from database import DB_CONFIG
            fname = os.path.join(dest, f"backup_{DB_CONFIG['dbname']}_{ts}.sql")
            log(f"[{datetime.now().strftime('%H:%M:%S')}] Начало резервного копирования...")
            log(f"База: {DB_CONFIG['dbname']}  →  {fname}")
            env               = os.environ.copy()
            env["PGPASSWORD"] = DB_CONFIG["password"]
            pg_dump_path = r"C:\Program Files\PostgreSQL\18\bin\pg_dump.exe"
            cmd = [
                pg_dump_path,
                "-h", DB_CONFIG["host"],
                "-p", str(DB_CONFIG["port"]),
                "-U", DB_CONFIG["user"],
                "-F", "p",
                "-f", fname,
                DB_CONFIG["dbname"]
            ]
            try:
                result = subprocess.run(cmd, env=env, capture_output=True,
                                        text=True, timeout=120)
                if result.returncode == 0:
                    size = os.path.getsize(fname)
                    log(f"[OK] Готово ({size // 1024} КБ)")
                    conn = get_connection()
                    try:
                        log_action(conn, self.user["id"],
                                   "Резервное копирование БД", "system")
                        conn.commit()
                    finally:
                        conn.close()
                    messagebox.showinfo("Успех", f"Резервная копия сохранена:\n{fname}")
                else:
                    log(f"[ОШИБКА] {result.stderr}")
                    messagebox.showerror("Ошибка",
                                         f"pg_dump завершился с ошибкой:\n{result.stderr[:300]}")
            except FileNotFoundError:
                log("[ОШИБКА] pg_dump не найден. Проверьте PATH.")
                messagebox.showerror("Ошибка",
                                     "pg_dump не найден.\n"
                                     "Добавьте путь к PostgreSQL\\bin в переменную PATH.")
            except subprocess.TimeoutExpired:
                log("[ОШИБКА] Превышено время ожидания (120 с)")
                messagebox.showerror("Ошибка", "Превышено время ожидания")
            except Exception as e:
                log(f"[ОШИБКА] {e}")
                messagebox.showerror("Ошибка", str(e))
        make_btn(card, "▶  Создать резервную копию",
                 run_backup, COLORS["success"]).pack(anchor="w", pady=4)
        self._switch_content(f)
