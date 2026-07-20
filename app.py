import customtkinter as ctk
import openpyxl
import csv
import os
import sys
import io
import re
import threading
from tkinter import filedialog, messagebox
from datetime import datetime

CLOUD_URL = "https://disk.yandex.ru/i/nuTYg9DBGXKyIQ"

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

COLORS = {
    "bg": "#0f0f1a",
    "bg2": "#161625",
    "bg3": "#1e1e32",
    "card": "#1a1a2e",
    "input": "#12121f",
    "accent": "#6c63ff",
    "accent_hover": "#7f78ff",
    "green": "#00c9a7",
    "green_hover": "#00e6c0",
    "red": "#ff6b6b",
    "orange": "#ffa726",
    "blue": "#42a5f5",
    "text": "#e8e8f0",
    "text2": "#9999b3",
    "text3": "#666680",
    "border": "#2a2a45",
    "border_light": "#333355",
}

SECTION_MAP = {
    "1. Подготовка": "preparation",
    "2. Земляные работы": "earthwork",
    "3. Фундамент": "foundation",
    "4. Каркас": "frame",
    "5. Утепление": "insulation",
    "6. Кровля": "roofing",
    "7. Фасад": "facade",
    "8. Окна и двери": "windows",
}

SECTION_TITLES = {
    "preparation": "1. Подготовка",
    "earthwork": "2. Земляные работы",
    "foundation": "3. Фундамент",
    "frame": "4. Каркас",
    "insulation": "5. Утепление",
    "roofing": "6. Кровля",
    "facade": "7. Фасад",
    "windows": "8. Окна и двери",
}

SECTION_ICONS = {
    "preparation": "⚒",
    "earthwork": "⛏",
    "foundation": "⚓",
    "frame": "⚒",
    "insulation": "❄",
    "roofing": "⛁",
    "facade": "⚐",
    "windows": "■",
}


def format_price(val):
    if val is None or val == "" or val == "цена скрыта":
        return None
    try:
        s = str(val).replace("\u20bd", "").replace(" ", "").replace(",", ".").strip()
        return float(s)
    except (ValueError, TypeError):
        return None


def format_currency(val):
    if val is None or val == 0:
        return "—"
    return f"{val:,.0f} \u20bd".replace(",", " ")


class Item:
    def __init__(self, row):
        self.id = int(row[0])
        self.section = str(row[1]).strip() if row[1] else ""
        self.subsection = str(row[2]).strip() if row[2] else ""
        self.name = str(row[3]).strip() if row[3] else ""
        self.type = str(row[4]).strip() if row[4] else ""
        self.unit = str(row[5]).strip() if row[5] else ""
        self.min_price = format_price(row[6])
        self.base_price = format_price(row[7])
        self.max_price = format_price(row[8])
        self.status = str(row[9]).strip() if row[9] else ""
        self.price_basis = str(row[10]).strip() if row[10] else ""
        self.comment = str(row[11]).strip() if row[11] else ""
        self.enabled = False
        self.quantity = 1
        self._switch_var = None

    def is_option(self):
        return self.status in ("Вариант", "По выбранному покрытию", "По выбранной отделке")

    def is_required(self):
        return self.status == "Обязательно"

    def line_max(self):
        p = self.max_price or self.base_price
        return (p or 0) * self.quantity if p and self.enabled else 0


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Калькулятор Каркасного Дома")
        self.geometry("1400x900")
        self.minsize(900, 600)
        self.configure(fg_color=COLORS["bg"])

        self.items = []
        self.sections = {k: [] for k in SECTION_TITLES}
        self.house_area = 120
        self.roof_area = 150
        self.facade_area = 200
        self.foundation_length = 60
        self.data_loaded = False
        self.param_entries = {}

        self._item_card = {}
        self._item_line_lbl = {}
        self._item_qty_entry = {}
        self._sec_count_lbl = {}
        self._sec_total_lbl = {}
        self._total_lbl = None
        self._total_m2_lbl = None
        self._total_cnt_lbl = None

        self._build_ui()
        self._show_empty()

    def _build_ui(self):
        header = ctk.CTkFrame(self, fg_color=COLORS["bg2"], corner_radius=0)
        header.pack(fill="x")

        title_row = ctk.CTkFrame(header, fg_color="transparent")
        title_row.pack(fill="x", padx=24, pady=(16, 8))

        ctk.CTkLabel(title_row, text="\u2692", font=ctk.CTkFont(size=20),
                     text_color="white", width=40, height=40,
                     fg_color=COLORS["accent"], corner_radius=10).pack(side="left", padx=(0, 12))

        ctk.CTkLabel(title_row, text="Калькулятор каркасного дома",
                     font=ctk.CTkFont(size=20, weight="bold"),
                     text_color=COLORS["text"]).pack(side="left")

        self.status_label = ctk.CTkLabel(title_row, text="\u25cf Нет данных",
                                         font=ctk.CTkFont(size=12),
                                         text_color=COLORS["orange"])
        self.status_label.pack(side="right")

        ctk.CTkFrame(header, height=1, fg_color=COLORS["border"]).pack(fill="x", padx=12)

        params_row = ctk.CTkFrame(header, fg_color="transparent")
        params_row.pack(fill="x", padx=24, pady=(12, 8))

        for i, (label, key) in enumerate([
            ("Площадь дома, м²", "house"),
            ("Площадь кровли, м²", "roof"),
            ("Площадь фасада, м²", "facade"),
            ("Периметр фундамента, м", "found"),
        ]):
            ctk.CTkLabel(params_row, text=label, font=ctk.CTkFont(size=11),
                         text_color=COLORS["text2"]).pack(side="left", padx=(16 if i else 0, 4))
            val = {"house": self.house_area, "roof": self.roof_area,
                   "facade": self.facade_area, "found": self.foundation_length}[key]
            entry = ctk.CTkEntry(params_row, width=80, height=32,
                                 font=ctk.CTkFont(size=13),
                                 fg_color=COLORS["input"], border_color=COLORS["border"],
                                 text_color=COLORS["text"], corner_radius=6)
            entry.pack(side="left", padx=(0, 2))
            entry.insert(0, str(val))
            unit = label.split(", ")[-1] if ", " in label else ""
            ctk.CTkLabel(params_row, text=unit, font=ctk.CTkFont(size=11),
                         text_color=COLORS["text3"]).pack(side="left", padx=(0, 8))
            self.param_entries[key] = entry

        btn_row = ctk.CTkFrame(header, fg_color="transparent")
        btn_row.pack(fill="x", padx=24, pady=(0, 12))

        ctk.CTkButton(btn_row, text="Применить параметры", command=self._apply_params,
                      fg_color=COLORS["accent"], hover_color=COLORS["accent_hover"],
                      font=ctk.CTkFont(size=12, weight="bold"),
                      height=32, corner_radius=8).pack(side="left")
        ctk.CTkButton(btn_row, text="\U0001f4c2 Загрузить данные", command=self._load_file,
                      fg_color=COLORS["bg3"], hover_color=COLORS["border_light"],
                      text_color=COLORS["text"], font=ctk.CTkFont(size=12),
                      height=32, corner_radius=8, border_width=1,
                      border_color=COLORS["border"]).pack(side="left", padx=(12, 0))
        ctk.CTkButton(btn_row, text="\U0001f4cb Шаблон", command=self._load_template,
                      fg_color=COLORS["bg3"], hover_color=COLORS["border_light"],
                      text_color=COLORS["text"], font=ctk.CTkFont(size=12),
                      height=32, corner_radius=8, border_width=1,
                      border_color=COLORS["border"]).pack(side="left", padx=(8, 0))
        ctk.CTkButton(btn_row, text="\u2715 Очистить", command=self._clear_data,
                      fg_color=COLORS["bg3"], hover_color=COLORS["border_light"],
                      text_color=COLORS["text2"], font=ctk.CTkFont(size=12),
                      height=32, corner_radius=8, border_width=1,
                      border_color=COLORS["border"]).pack(side="left", padx=(8, 0))

        self.cloud_btn = ctk.CTkButton(btn_row, text="\u21bb Обновить данные",
                      command=self._update_from_cloud,
                      fg_color=COLORS["green"], hover_color=COLORS["green_hover"],
                      text_color="#0f0f1a", font=ctk.CTkFont(size=12, weight="bold"),
                      height=32, corner_radius=8)
        self.cloud_btn.pack(side="right")

        self.scroll = ctk.CTkScrollableFrame(self, fg_color=COLORS["bg"],
                                              scrollbar_button_color=COLORS["border"])
        self.scroll.pack(fill="both", expand=True)
        self.scroll.grid_columnconfigure(0, weight=1)

    def _clear_content(self):
        for w in self.scroll.winfo_children():
            w.destroy()
        self._item_card.clear()
        self._item_line_lbl.clear()
        self._item_qty_entry.clear()
        self._sec_count_lbl.clear()
        self._sec_total_lbl.clear()

    def _show_empty(self):
        self._clear_content()
        f = self.scroll
        ctk.CTkLabel(f, text="\U0001f4c2", font=ctk.CTkFont(size=48),
                     text_color=COLORS["text3"]).grid(row=0, column=0, pady=(40, 8))
        ctk.CTkLabel(f, text="Данные не загружены",
                     font=ctk.CTkFont(size=18, weight="bold"),
                     text_color=COLORS["text2"]).grid(row=1, column=0, pady=(0, 8))
        ctk.CTkLabel(f, text="Загрузите файл прайса или используйте встроенный шаблон",
                     font=ctk.CTkFont(size=13),
                     text_color=COLORS["text3"]).grid(row=2, column=0, pady=(0, 20))

    def _build_all_sections(self):
        self._clear_content()
        if not self.data_loaded:
            self._show_empty()
            return

        f = self.scroll
        row = 0

        for sec_key, sec_title in SECTION_TITLES.items():
            sec_items = [i for i in self.items if SECTION_MAP.get(i.section) == sec_key]
            if not sec_items:
                continue

            icon = SECTION_ICONS.get(sec_key, "")
            sec_card = ctk.CTkFrame(f, fg_color=COLORS["card"], corner_radius=10,
                                    border_color=COLORS["accent"], border_width=1)
            sec_card.grid(row=row, column=0, sticky="ew", pady=(16 if row else 0, 0), padx=16)
            sec_card.grid_columnconfigure(0, weight=1)

            hf = ctk.CTkFrame(sec_card, fg_color="transparent")
            hf.grid(row=0, column=0, sticky="ew", padx=16, pady=(12, 4))
            hf.grid_columnconfigure(1, weight=1)

            ctk.CTkLabel(hf, text=f"{icon} {sec_title}",
                         font=ctk.CTkFont(size=15, weight="bold"),
                         text_color=COLORS["text"]).grid(row=0, column=0, sticky="w")

            cnt_lbl = ctk.CTkLabel(hf, text="", font=ctk.CTkFont(size=12),
                                   text_color=COLORS["text3"])
            cnt_lbl.grid(row=0, column=1, sticky="e", padx=(8, 0))
            self._sec_count_lbl[sec_key] = cnt_lbl

            total_lbl = ctk.CTkLabel(hf, text="", font=ctk.CTkFont(size=13, weight="bold"),
                                     text_color=COLORS["green"])
            total_lbl.grid(row=0, column=2, sticky="e", padx=(8, 0))
            self._sec_total_lbl[sec_key] = total_lbl

            row += 1

            for item in sec_items:
                card = ctk.CTkFrame(f, fg_color=COLORS["input"], corner_radius=8,
                                    border_color=COLORS["border"], border_width=1)
                card.grid(row=row, column=0, sticky="ew", padx=16, pady=2)
                card.grid_columnconfigure(1, weight=1)
                self._item_card[item.id] = card

                left = ctk.CTkFrame(card, fg_color="transparent")
                left.grid(row=0, column=0, padx=12, pady=8, sticky="w")

                var = ctk.StringVar(value="on" if item.enabled else "off")
                ctk.CTkSwitch(
                    left, text="", variable=var, onvalue="on", offvalue="off",
                    command=lambda it=item: self._toggle_item(it),
                    progress_color=COLORS["accent"],
                    button_color=COLORS["text"],
                    button_hover_color=COLORS["accent_hover"],
                    fg_color=COLORS["border"],
                ).grid(row=0, column=0, padx=(0, 8), sticky="w")
                item._switch_var = var

                info = ctk.CTkFrame(left, fg_color="transparent")
                info.grid(row=0, column=1, sticky="w")
                nr = ctk.CTkFrame(info, fg_color="transparent")
                nr.pack(anchor="w")
                ctk.CTkLabel(nr, text=item.name, font=ctk.CTkFont(size=13, weight="bold"),
                             text_color=COLORS["text"], anchor="w",
                             wraplength=500).pack(side="left")

                sc = {"Обязательно": COLORS["red"], "Вариант": COLORS["accent"],
                      "По выбранному покрытию": COLORS["accent"], "По выбранной отделке": COLORS["accent"],
                      "Рекомендуется": COLORS["green"], "По ситуации": COLORS["orange"]}
                bc = sc.get(item.status, COLORS["text3"])
                ctk.CTkLabel(nr, text=f"  {item.status}", font=ctk.CTkFont(size=10, weight="bold"),
                             text_color=bc, fg_color=COLORS["bg3"],
                             corner_radius=10).pack(side="left", padx=(6, 0), pady=2)

                tf = ctk.CTkFrame(info, fg_color="transparent")
                tf.pack(anchor="w")
                ctk.CTkLabel(tf, text=item.unit, font=ctk.CTkFont(size=11),
                             text_color=COLORS["text3"]).pack(side="left")
                if item.comment:
                    ctk.CTkLabel(tf, text=f"  {item.comment}", font=ctk.CTkFont(size=10),
                                 text_color=COLORS["text3"]).pack(side="left", padx=(6, 0))

                mid = ctk.CTkFrame(card, fg_color="transparent")
                mid.grid(row=0, column=1, padx=8, pady=8, sticky="e")

                qf = ctk.CTkFrame(mid, fg_color=COLORS["bg"], corner_radius=6,
                                  border_color=COLORS["border"], border_width=1)
                qf.pack(side="left")

                ctk.CTkButton(qf, text="\u2212", width=28, height=28,
                              fg_color="transparent", hover_color=COLORS["bg3"],
                              text_color=COLORS["text"], font=ctk.CTkFont(size=14, weight="bold"),
                              corner_radius=4,
                              command=lambda it=item: self._change_qty(it, -1)).pack(side="left")

                qe = ctk.CTkEntry(qf, width=50, height=28,
                                  font=ctk.CTkFont(size=12, weight="bold"),
                                  fg_color="transparent", border_width=0,
                                  text_color=COLORS["text"], justify="center")
                qe.delete(0, "end")
                qe.insert(0, str(item.quantity))
                qe.pack(side="left")
                qe.bind("<Return>", lambda e, it=item: self._qty_changed(it))
                qe.bind("<FocusOut>", lambda e, it=item: self._qty_changed(it))
                self._item_qty_entry[item.id] = qe

                ctk.CTkButton(qf, text="+", width=28, height=28,
                              fg_color="transparent", hover_color=COLORS["bg3"],
                              text_color=COLORS["text"], font=ctk.CTkFont(size=14, weight="bold"),
                              corner_radius=4,
                              command=lambda it=item: self._change_qty(it, 1)).pack(side="left")

                right = ctk.CTkFrame(card, fg_color="transparent")
                right.grid(row=0, column=2, padx=12, pady=8, sticky="e")

                p = item.max_price or item.base_price or 0
                ctk.CTkLabel(right, text=format_currency(p), font=ctk.CTkFont(size=11),
                             text_color=COLORS["text3"]).pack(anchor="e")

                ll = ctk.CTkLabel(right, text="", font=ctk.CTkFont(size=14, weight="bold"),
                                  text_color=COLORS["green"])
                ll.pack(anchor="e", pady=(2, 0))
                self._item_line_lbl[item.id] = ll

                row += 1

            ctk.CTkFrame(f, height=1, fg_color=COLORS["border"]).grid(
                row=row, column=0, sticky="ew", padx=32, pady=(8, 0))
            row += 1

        tc = ctk.CTkFrame(f, fg_color=COLORS["card"], corner_radius=12,
                          border_color=COLORS["green"], border_width=2)
        tc.grid(row=row, column=0, sticky="ew", pady=(24, 16), padx=16)

        inner = ctk.CTkFrame(tc, fg_color="transparent")
        inner.grid(row=0, column=0, padx=24, pady=20, sticky="ew")
        inner.grid_columnconfigure((0, 1, 2), weight=1)

        ctk.CTkLabel(inner, text="ИТОГО", font=ctk.CTkFont(size=18, weight="bold"),
                     text_color=COLORS["accent"]).grid(row=0, column=0, sticky="w")

        sf = ctk.CTkFrame(inner, fg_color="transparent")
        sf.grid(row=0, column=1, sticky="e")
        self._total_cnt_lbl = ctk.CTkLabel(sf, text="", font=ctk.CTkFont(size=12),
                                           text_color=COLORS["text2"])
        self._total_cnt_lbl.pack(side="left", padx=(0, 16))

        pf = ctk.CTkFrame(inner, fg_color="transparent")
        pf.grid(row=0, column=2, sticky="e")
        self._total_lbl = ctk.CTkLabel(pf, text="", font=ctk.CTkFont(size=22, weight="bold"),
                                       text_color=COLORS["green"])
        self._total_lbl.pack(side="left", padx=(0, 12))
        self._total_m2_lbl = ctk.CTkLabel(pf, text="", font=ctk.CTkFont(size=14, weight="bold"),
                                          text_color=COLORS["accent"])
        self._total_m2_lbl.pack(side="left")

        ef = ctk.CTkFrame(tc, fg_color="transparent")
        ef.grid(row=1, column=0, padx=24, pady=(0, 16), sticky="w")
        ctk.CTkButton(ef, text="\U0001f4c2 Экспорт CSV", command=self._export_csv,
                      fg_color=COLORS["bg3"], hover_color=COLORS["border_light"],
                      text_color=COLORS["text"], font=ctk.CTkFont(size=12),
                      height=32, corner_radius=8, border_width=1,
                      border_color=COLORS["border"]).pack(side="left")
        ctk.CTkButton(ef, text="\U0001f4ca Экспорт Excel", command=self._export_excel,
                      fg_color=COLORS["bg3"], hover_color=COLORS["border_light"],
                      text_color=COLORS["text"], font=ctk.CTkFont(size=12),
                      height=32, corner_radius=8, border_width=1,
                      border_color=COLORS["border"]).pack(side="left", padx=(8, 0))

        self._refresh_labels()

    def _refresh_labels(self):
        total_max = 0
        for sec_key in SECTION_TITLES:
            sec_items = [i for i in self.items if SECTION_MAP.get(i.section) == sec_key]
            en = sum(1 for i in sec_items if i.enabled)
            sm = sum(i.line_max() for i in sec_items)
            total_max += sm
            if sec_key in self._sec_count_lbl:
                self._sec_count_lbl[sec_key].configure(text=f"{en}/{len(sec_items)}")
            if sec_key in self._sec_total_lbl:
                self._sec_total_lbl[sec_key].configure(
                    text=format_currency(sm) if sm > 0 else "")

        for item in self.items:
            lm = item.line_max()
            if item.id in self._item_line_lbl:
                self._item_line_lbl[item.id].configure(
                    text=format_currency(lm),
                    text_color=COLORS["green"] if lm > 0 else COLORS["text3"])
            if item.id in self._item_card:
                self._item_card[item.id].configure(
                    border_color=COLORS["accent"] if item.enabled else COLORS["border"])

        enabled_count = sum(1 for i in self.items if i.enabled and i.quantity > 0)
        price_m2 = total_max / self.house_area if self.house_area else 0
        if self._total_lbl:
            self._total_lbl.configure(text=format_currency(total_max))
        if self._total_m2_lbl:
            self._total_m2_lbl.configure(text=f"{format_currency(price_m2)} / м\u00b2")
        if self._total_cnt_lbl:
            self._total_cnt_lbl.configure(text=f"Позиций: {enabled_count}")

    def _toggle_item(self, item):
        item.enabled = not item.enabled
        if item.is_option() and item.enabled:
            for other in self.items:
                if (other != item and other.section == item.section
                        and other.subsection == item.subsection and other.is_option()):
                    other.enabled = False
                    if other._switch_var:
                        other._switch_var.set("off")
        self._refresh_labels()

    def _change_qty(self, item, delta):
        item.quantity = max(0, item.quantity + delta)
        if item.id in self._item_qty_entry:
            e = self._item_qty_entry[item.id]
            e.delete(0, "end")
            e.insert(0, str(item.quantity))
        self._refresh_labels()

    def _qty_changed(self, item):
        e = self._item_qty_entry.get(item.id)
        if not e:
            return
        try:
            item.quantity = max(0, int(e.get()))
        except ValueError:
            e.delete(0, "end")
            e.insert(0, str(item.quantity))
        self._refresh_labels()

    def _apply_params(self):
        for key, attr in [("house", "house_area"), ("roof", "roof_area"),
                          ("facade", "facade_area"), ("found", "foundation_length")]:
            try:
                setattr(self, attr, int(self.param_entries[key].get()))
            except ValueError:
                pass
        self._recalc_quantities()
        for item in self.items:
            if item.id in self._item_qty_entry:
                e = self._item_qty_entry[item.id]
                e.delete(0, "end")
                e.insert(0, str(item.quantity))
        self._refresh_labels()

    def _recalc_quantities(self):
        for item in self.items:
            item.quantity = self._default_qty(item)

    def _default_qty(self, item):
        u = item.unit.lower()
        if u == "м\u00b2 кровли":
            return self.roof_area
        if u == "м\u00b2 фасада":
            return self.facade_area
        if u == "м\u00b2 площади дома":
            return self.house_area
        if u == "м\u00b2 стены":
            return self.house_area * 3
        if u == "м\u00b2" or u == "м\u00b2 остекления":
            sec = item.section.lower()
            if "кровл" in sec:
                return self.roof_area
            if "фасад" in sec:
                return self.facade_area
            if "утеплен" in sec:
                return self.house_area * 3
            if "окна" in sec:
                return 20
            return self.house_area
        if u == "м\u00b3":
            return 10
        if u == "пог. м":
            if "обвязк" in item.name.lower():
                return self.foundation_length
            if "дренаж" in item.name.lower():
                return int(self.foundation_length * 1.5)
            return 30
        return 1

    def _load_file(self):
        path = filedialog.askopenfilename(
            title="Загрузить прайс",
            filetypes=[("Таблицы", "*.xlsx *.xls *.csv"), ("Все файлы", "*.*")])
        if not path:
            return
        try:
            if path.lower().endswith(".csv"):
                with open(path, encoding="utf-8-sig") as f:
                    rows = list(csv.reader(f, delimiter=";"))
                self._parse_rows(rows)
            else:
                wb = openpyxl.load_workbook(path, data_only=True)
                ws = wb.active
                rows = [list(r) for r in ws.iter_rows(values_only=True)]
                self._parse_rows(rows)
            self._recalc_quantities()
            self.status_label.configure(text=f"\u25cf Загружено {len(self.items)} позиций",
                                        text_color=COLORS["green"])
            self._build_all_sections()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка загрузки:\n{e}")

    def _load_template(self):
        candidates = [
            os.path.join(os.path.dirname(os.path.abspath(__file__)),
                         "spravochnik_stoimosti_karkasnogo_doma_2026Copy.xlsx"),
            os.path.join(os.path.dirname(os.path.abspath(sys.executable)),
                         "spravochnik_stoimosti_karkasnogo_doma_2026Copy.xlsx"),
            os.path.join(os.getcwd(), "spravochnik_stoimosti_karkasnogo_doma_2026Copy.xlsx"),
        ]
        path = None
        for c in candidates:
            if os.path.exists(c):
                path = c
                break
        if not path:
            messagebox.showerror("Ошибка", "Шаблон не найден")
            return
        try:
            wb = openpyxl.load_workbook(path, data_only=True)
            ws = wb.active
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            self._parse_rows(rows)
            self._recalc_quantities()
            self.status_label.configure(text=f"\u25cf Шаблон: {len(self.items)} позиций",
                                        text_color=COLORS["green"])
            self._build_all_sections()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка:\n{e}")

    def _parse_rows(self, rows):
        self.items = []
        self.sections = {k: [] for k in SECTION_TITLES}
        for row in rows[1:]:
            if not row or len(row) < 6:
                continue
            try:
                id_val = row[0]
                if id_val is None or str(id_val).strip() == "":
                    continue
                int(str(id_val).strip())
            except (ValueError, TypeError):
                continue
            item = Item(row)
            if not item.name:
                continue
            self.items.append(item)
            sec_key = SECTION_MAP.get(item.section)
            if sec_key:
                self.sections[sec_key].append(item)
                item.enabled = item.is_required()
        self.data_loaded = len(self.items) > 0

    def _clear_data(self):
        self.items = []
        self.sections = {k: [] for k in SECTION_TITLES}
        self.data_loaded = False
        self.status_label.configure(text="\u25cf Нет данных", text_color=COLORS["orange"])
        self._show_empty()

    def _download_cloud_file(self):
        import requests as _req
        s = _req.Session()
        s.headers.update({
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/131.0.0.0 Safari/537.36"
            ),
            "Cache-Control": "no-cache, no-store, must-revalidate",
            "Pragma": "no-cache",
        })
        s.get(CLOUD_URL, allow_redirects=True)
        api = (
            "https://cloud-api.yandex.net/v1/disk/public/"
            "resources/download?public_key=" + CLOUD_URL
        )
        r = s.get(api)
        dl_url = r.json().get("href", "")
        if not dl_url:
            raise Exception(
                "Не удалось получить ссылку на скачивание.\n"
                "Проверьте, что доступ к файлу открыт."
            )
        r2 = s.get(dl_url, allow_redirects=True)
        if r2.content[:4] == b"PK\x03\x04" and len(r2.content) > 500:
            return io.BytesIO(r2.content)
        raise Exception("Скачанный файл повреждён или пуст.")

    def _update_from_cloud(self):
        self.cloud_btn.configure(state="disabled", text="\u23bb Загрузка...")
        def _do_update():
            try:
                content = self._download_cloud_file()
                wb = openpyxl.load_workbook(content, data_only=True)
                ws = wb.active
                rows = [list(r) for r in ws.iter_rows(values_only=True)]
                old_items = {i.id: (i.enabled, i.quantity) for i in self.items}
                self._parse_rows(rows)
                self._recalc_quantities()
                for item in self.items:
                    if item.id in old_items:
                        item.enabled, item.quantity = old_items[item.id]
                self.after(0, self._cloud_done, len(self.items), None)
            except Exception as e:
                self.after(0, self._cloud_done, 0, str(e))
        threading.Thread(target=_do_update, daemon=True).start()

    def _cloud_done(self, count, error):
        self.cloud_btn.configure(state="normal", text="\u21bb Обновить данные")
        if error:
            messagebox.showerror("Ошибка обновления", error)
            return
        self.status_label.configure(text=f"\u25cf Обновлено {count} позиций из облака",
                                    text_color=COLORS["green"])
        self._build_all_sections()
        messagebox.showinfo("Обновление", f"Данные обновлены: {count} позиций")

    def _export_csv(self):
        path = filedialog.asksaveasfilename(
            title="Сохранить CSV", defaultextension=".csv",
            filetypes=[("CSV", "*.csv")],
            initialfile=f"smeta_{datetime.now().strftime('%Y-%m-%d')}.csv")
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f, delimiter=";")
                w.writerow(["Раздел", "Наименование", "Ед.", "Кол-во", "Макс.цена", "Сумма max"])
                for item in self.items:
                    if not item.enabled or item.quantity == 0:
                        continue
                    sec = SECTION_TITLES.get(SECTION_MAP.get(item.section, ""), item.section)
                    w.writerow([sec, item.name, item.unit, item.quantity,
                                item.max_price or "", item.line_max()])
                w.writerow(["", "ИТОГО", "", "", "", sum(i.line_max() for i in self.items)])
            messagebox.showinfo("Экспорт", f"CSV сохранён:\n{path}")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка:\n{e}")

    def _export_excel(self):
        path = filedialog.asksaveasfilename(
            title="Сохранить Excel", defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"smeta_{datetime.now().strftime('%Y-%m-%d')}.xlsx")
        if not path:
            return
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Смета"

            header_font = openpyxl.styles.Font(bold=True, size=12)
            title_font = openpyxl.styles.Font(bold=True, size=14)
            money_fmt = '#,##0'

            ws.merge_cells("A1:F1")
            ws["A1"] = "Смета на строительство каркасного дома"
            ws["A1"].font = title_font

            ws["A2"] = f"Площадь дома: {self.house_area} м\u00b2"
            ws["A3"] = f"Дата: {datetime.now().strftime('%d.%m.%Y')}"

            headers = ["Раздел", "Наименование", "Ед.", "Кол-во", "Макс.цена", "Сумма"]
            for c, h in enumerate(headers, 1):
                cell = ws.cell(row=5, column=c, value=h)
                cell.font = header_font

            r = 6
            prev_sec = None
            for item in self.items:
                if not item.enabled or item.quantity == 0:
                    continue
                sec = SECTION_TITLES.get(SECTION_MAP.get(item.section, ""), item.section)
                if sec != prev_sec:
                    if prev_sec is not None:
                        r += 1
                    prev_sec = sec
                ws.cell(row=r, column=1, value=sec)
                ws.cell(row=r, column=2, value=item.name)
                ws.cell(row=r, column=3, value=item.unit)
                ws.cell(row=r, column=4, value=item.quantity)
                ws.cell(row=r, column=5, value=item.max_price or 0)
                cell_sum = ws.cell(row=r, column=6, value=item.line_max())
                r += 1

            r += 1
            total_max = sum(i.line_max() for i in self.items)
            ws.cell(row=r, column=2, value="ИТОГО").font = header_font
            ws.cell(row=r, column=6, value=total_max).font = header_font

            r += 1
            price_m2 = total_max / self.house_area if self.house_area else 0
            ws.cell(row=r, column=2, value="Цена за м\u00b2").font = header_font
            ws.cell(row=r, column=6, value=round(price_m2)).font = header_font

            for col_letter, width in [("A", 20), ("B", 50), ("C", 12), ("D", 10), ("E", 14), ("F", 14)]:
                ws.column_dimensions[col_letter].width = width

            wb.save(path)
            messagebox.showinfo("Экспорт", f"Excel сохранён:\n{path}")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка:\n{e}")


if __name__ == "__main__":
    app = App()
    app.mainloop()
