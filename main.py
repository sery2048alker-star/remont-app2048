import flet as ft
import openpyxl
import os
import sys
import shutil
import json
import calendar
from datetime import datetime, date, timedelta

# ================== ПУТИ ==================
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

UPLOAD_ROOT = os.path.join(BASE_DIR, "uploads")
DATA_FILE = os.path.join(BASE_DIR, "data.json")
STOCK_FILE = os.path.join(BASE_DIR, "stock.json")
INCOME_FILE = os.path.join(BASE_DIR, "income.json")
SMENA_FILE = os.path.join(BASE_DIR, "smena.json")
PRICE_FILE = os.path.join(BASE_DIR, "ПРАЙС ЗАПЧАСТИ.xlsx")
os.makedirs(UPLOAD_ROOT, exist_ok=True)

RATE_SVAR = 2600
RATE_SLES = 2500

# ================== ЦИКЛ СМЕН 2/2 ==================
CYCLE_START = date(2026, 12, 7)

def shift_for_date(d: date) -> str:
    delta = (d - CYCLE_START).days
    if delta >= 0:
        return "А" if (delta // 2) % 2 == 0 else "Б"
    return "А" if ((delta + 1) // 2) % 2 == 0 else "Б"

WEEK_ANCHOR = date(2026, 12, 1)

def week_bounds(any_date: date):
    delta = (any_date - WEEK_ANCHOR).days
    week_num = delta // 7
    start = WEEK_ANCHOR + timedelta(days=week_num * 7)
    end = start + timedelta(days=6)
    return start, end

def week_key(d: date) -> str:
    return week_bounds(d)[0].strftime("%Y-%m-%d")

def week_label(w: date) -> str:
    _, e = week_bounds(w)
    return f"{w.strftime('%d.%m.%Y')} – {e.strftime('%d.%m.%Y')}"

def parse_ddmmyyyy(s):
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d.%m.%y"):
        try:
            return datetime.strptime(s, fmt).date()
        except Exception:
            pass
    return None

# ================== ПАРСЕР EXCEL ==================
def cell_right_of(ws, label, max_row=15, max_col=10):
    for r in range(1, max_row + 1):
        for c in range(1, max_col + 1):
            v = ws.cell(row=r, column=c).value
            if v and isinstance(v, str) and label.lower() in v.lower():
                for cc in range(c + 1, max_col + 1):
                    vv = ws.cell(row=r, column=cc).value
                    if vv is not None and str(vv).strip() != "":
                        return vv
    return None

def detect_technique(text):
    if not text:
        return "Неизвестно"
    t = str(text).lower()
    if "полуприцеп" in t: return "Полуприцеп"
    if "тягач" in t: return "Тягач"
    if "прицеп" in t: return "Прицеп"
    if "сортиментовоз" in t: return "Сортиментовоз"
    return "Прочее"

def parse_tables(ws):
    max_row = ws.max_row
    sles_header = svar_header = None
    for r in range(10, max_row + 1):
        v = ws.cell(row=r, column=7).value
        if isinstance(v, str):
            low = v.lower().strip()
            if "слесарные работы" in low and sles_header is None: sles_header = r
            if "сварочные работы" in low and svar_header is None: svar_header = r

    if sles_header is None:
        for r in range(10, max_row + 1):
            v = ws.cell(row=r, column=7).value
            if isinstance(v, str) and v.strip() and "итого" not in v.lower():
                sles_header = r - 1; break

    def read_block(header_row, is_welding):
        hours = cost = 0.0
        works = []
        if header_row is None: return hours, cost, works
        end_row = None
        for r in range(header_row + 1, max_row + 1):
            v = ws.cell(row=r, column=7).value
            if isinstance(v, str) and "итого" in v.lower():
                end_row = r; break
        if end_row is None: end_row = max_row

        for r in range(header_row + 1, end_row):
            name = ws.cell(row=r, column=7).value
            if not isinstance(name, str): continue
            low = name.lower().strip()
            if not low: continue
            if "слесарные работы" in low or "сварочные работы" in low: break
            if "итого" in low: break
            if any(x in low for x in ("здесь", "тут", "перечень", "сумма")): continue

            norm = ws.cell(row=r, column=8).value
            cnt = ws.cell(row=r, column=9).value
            K = ws.cell(row=r, column=11).value
            tot_c = ws.cell(row=r, column=12).value

            h = 0.0
            if is_welding:
                try: h = float(K or 0)
                except Exception: h = 0.0
            else:
                try:
                    if K not in (None, ""): h = float(K)
                except Exception: h = 0.0
                if h == 0:
                    try: h = float(norm or 0) * float(cnt or 0)
                    except Exception: h = 0.0

            try: cst = float(tot_c or 0)
            except Exception: cst = 0.0
            if not cst and h:
                try:
                    rate = float(ws.cell(row=r, column=10).value or 0)
                    cst = rate * h
                except Exception: pass

            if h or cst:
                works.append({"работа": name.strip(), "часы": round(h, 2), "стоимость": cst})
                hours += h; cost += cst
        return hours, cost, works

    if sles_header is not None:
        sleb_h, sleb_c, works_sles = read_block(sles_header, is_welding=False)
    elif svar_header is not None:
        first_work = None
        for r in range(10, svar_header):
            v = ws.cell(row=r, column=7).value
            if isinstance(v, str) and v.strip() and "итого" not in v.lower():
                first_work = r; break
        if first_work:
            sleb_h, sleb_c, works_sles = read_block(first_work - 1, is_welding=False)
        else:
            sleb_h = sleb_c = 0.0; works_sles = []
    else:
        sleb_h = sleb_c = 0.0; works_sles = []

    svar_h, svar_c, works_svar = read_block(svar_header, is_welding=True)

    parts_detail = []
    for r in range(14, max_row + 1):
        name = ws.cell(row=r, column=3).value
        price = ws.cell(row=r, column=4).value
        qty = ws.cell(row=r, column=5).value
        if name and isinstance(name, str) and name.strip() and qty:
            low = name.lower().strip()
            if any(x in low for x in ("здесь", "тут", "перечень", "сумма")): continue
            try: q = float(qty)
            except Exception: q = 0
            try: p = float(price or 0)
            except Exception: p = 0
            if q == 0: continue
            parts_detail.append({"name": name.strip(), "qty": q, "price": p, "sum": round(p * q, 2)})

    return {
        "Слесарные ч": round(sleb_h, 2),
        "Слесарные стоимость": round(sleb_c, 2),
        "Сварочные ч": round(svar_h, 2),
        "Сварочные стоимость": round(svar_c, 2),
        "Запчасти_detail": parts_detail,
        "Работы слесарные": works_sles,
        "Работы сварочные": works_svar,
    }

def parse_file(path, name):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    ds_raw = cell_right_of(ws, "Дата приема заказа")
    de_raw = cell_right_of(ws, "Дата окончания работ")
    data = {
        "Файл": name, "Дата приёма": ds_raw, "Дата окончания": de_raw,
        "Госномер": cell_right_of(ws, "гос.№"),
        "Лист обращения": cell_right_of(ws, "Лист обращения"),
        "Заказчик": cell_right_of(ws, "Заказчик"),
    }
    op = ""
    for r in range(10, 18):
        v = ws.cell(row=r, column=2).value
        if isinstance(v, str) and len(v) > 10: op += " " + v
    data["Вид техники"] = detect_technique(op)
    data.update(parse_tables(ws))

    ds, de = ds_raw, de_raw
    if isinstance(ds, datetime): ds = ds.date()
    elif isinstance(ds, str): ds = parse_ddmmyyyy(ds)
    if isinstance(de, datetime): de = de.date()
    elif isinstance(de, str): de = parse_ddmmyyyy(de)
    data["_start"], data["_end"] = ds, de

    for k in ("Дата приёма", "Дата окончания"):
        v = data[k]
        data[k] = v.strftime("%d.%m.%Y") if isinstance(v, (datetime, date)) else (str(v)[:10] if v else "—")

    data["Всего ч"] = round(data["Слесарные ч"] + data["Сварочные ч"], 2)
    data["Сумма материалов"] = round(sum(p["sum"] for p in data.get("Запчасти_detail", [])), 2)
    days = max(1, (de - ds).days + 1) if (ds and de) else 1
    data["Дней"] = days
    data["Часов/день"] = round(data["Всего ч"] / days, 2)
    return data

# ================== ХРАНИЛИЩЕ ==================
def load_json(path, default):
    if not os.path.exists(path): return default
    try:
        with open(path, "r", encoding="utf-8") as f: return json.load(f)
    except Exception: return default

def save_json(path, data):
    try:
        with open(path, "w", encoding="utf-8") as f: json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception as e: print(f"Не удалось сохранить {path}:", e)

def load_data():
    raw = load_json(DATA_FILE, {})
    out = {}
    for wk, recs in raw.items():
        fixed = []
        for r in recs:
            r["_start"] = datetime.strptime(r["_start"], "%Y-%m-%d").date() if r.get("_start") else None
            r["_end"] = datetime.strptime(r["_end"], "%Y-%m-%d").date() if r.get("_end") else None
            fixed.append(r)
        out[wk] = fixed
    return out

def save_data(by_week):
    raw = {}
    for wk, recs in by_week.items():
        raw[wk] = []
        for r in recs:
            r2 = dict(r)
            r2["_start"] = r["_start"].isoformat() if r.get("_start") else None
            r2["_end"] = r["_end"].isoformat() if r.get("_end") else None
            raw[wk].append(r2)
    save_json(DATA_FILE, raw)

def load_price():
    if not os.path.exists(PRICE_FILE): return []
    try:
        wb = openpyxl.load_workbook(PRICE_FILE, data_only=True)
        ws = wb["прайс запчасти"] if "прайс запчасти" in wb.sheetnames else wb.active
        items = []
        for r in range(1, ws.max_row + 1):
            name = ws.cell(row=r, column=2).value
            price = ws.cell(row=r, column=3).value
            if name and isinstance(name, str) and name.strip() and isinstance(price, (int, float)):
                items.append({"name": name.strip(), "price": float(price)})
        return items
    except Exception as e:
        print("Не удалось прочитать прайс:", e); return []

def load_stock(): return load_json(STOCK_FILE, {})
def save_stock(s): save_json(STOCK_FILE, s)
def load_income(): return load_json(INCOME_FILE, {})
def save_income(s): save_json(INCOME_FILE, s)

def load_smena():
    s = load_json(SMENA_FILE, {})
    if "workers" not in s: s["workers"] = []
    if "hours" not in s: s["hours"] = {}
    if "roles" not in s: s["roles"] = {}
    if "rates" not in s: s["rates"] = {}
    return s

def save_smena(s): save_json(SMENA_FILE, s)

# ================== СПИСОК НЕДЕЛЬ ==================
today = date.today()
cur_start, _ = week_bounds(today)
weeks = []
for i in range(-12, 13):
    w_start = WEEK_ANCHOR + timedelta(days=i * 7)
    weeks.append(w_start)
weeks = sorted(set(weeks))

# Насыщенные цвета недель
WEEK_COLORS = [
    "#BBDEFB", "#FFCCBC", "#C8E6C9", "#E1BEE7",
    "#FFF9C4", "#B2DFDB", "#FFCDD2", "#D7CCC8",
    "#B3E5FC", "#F8BBD0", "#DCEDC8", "#D1C4E9",
]

# ================== ЦВЕТА ==================
COLOR_SLES_BG = "#B3D4F0"
COLOR_SLES_BORDER = "#2E6DA4"
COLOR_SVAR_BG = "#F5C99A"
COLOR_SVAR_BORDER = "#B85C1E"
COLOR_PARTS_BG = "#B8E0B8"
COLOR_PARTS_BORDER = "#2F7A2F"
COLOR_DETAIL_BG = "#E0E0E0"
COLOR_DETAIL_BORDER = "#555555"
COLOR_NAV_ACTIVE = "#FFB300"
COLOR_PANEL_BG = "#FFF3C4"


def main(page: ft.Page):
    page.title = "Смены и заказ-наряды: ремонт техники"
    page.theme_mode = ft.ThemeMode.LIGHT
    page.bgcolor = "#FFF8E1"
    page.padding = 12
    page.scroll = ft.ScrollMode.AUTO

    by_week = load_data()
    stock = load_stock()
    income = load_income()
    price_items = load_price()
    smena = load_smena()

    state = {
        "active_week": cur_start if cur_start in weeks else weeks[0],
        "selected_doc": None,
        "page": "main",
        "search": "",
        "smena_period": "week",
        "smena_month": (today.year, today.month),
        "stock_page": "balance",
        "income_month": (today.year, today.month),
        "income_mat": None,
        "material_filter": None,
    }

    fp = ft.FilePicker()
    page.overlay.append(fp)

    # ── контейнеры ──
    main_col = ft.Column(spacing=10, scroll=ft.ScrollMode.AUTO, expand=True)
    shifts_col = ft.Column(spacing=10, scroll=ft.ScrollMode.AUTO, expand=True, visible=False)
    materials_col = ft.Column(spacing=10, scroll=ft.ScrollMode.AUTO, expand=True, visible=False)
    stock_col = ft.Column(spacing=10, scroll=ft.ScrollMode.AUTO, expand=True, visible=False)
    detail_col = ft.Column(spacing=10, scroll=ft.ScrollMode.AUTO, expand=True, visible=False)

    weeks_col = ft.Column(spacing=6, scroll=ft.ScrollMode.AUTO, width=250)
    weeks_panel = ft.Container(
        content=weeks_col,
        bgcolor=COLOR_PANEL_BG,
        padding=10, border_radius=10,
        border=ft.border.all(2, "#C8A200"),
        width=250, height=700,
    )

    week_buttons = {}

    def rebuild_weeks():
        weeks_col.controls.clear()
        week_buttons.clear()
        for i, w in enumerate(weeks):
            wk = week_key(w)
            color = WEEK_COLORS[i % len(WEEK_COLORS)]
            btn = ft.Container(
                content=ft.Column([
                    ft.Text(week_label(w), size=11, weight=ft.FontWeight.BOLD),
                    ft.Text(f"{len(by_week.get(wk, []))} файлов", size=9),
                ], spacing=2),
                bgcolor=color,
                padding=8, border_radius=6,
                border=ft.border.all(2, "#C8A200") if w == state["active_week"] else None,
                on_click=(lambda e, week=w: set_active_week(week)),
            )
            week_buttons[wk] = btn
            weeks_col.controls.append(btn)

    def set_active_week(week):
        state["active_week"] = week
        idx = weeks.index(week) if week in weeks else 0
        page.bgcolor = WEEK_COLORS[idx % len(WEEK_COLORS)]
        rebuild_weeks()
        switch_page(state["page"])

    def consume_from_stock(rec):
        changed = False
        for p in rec.get("Запчасти_detail", []):
            key = p["name"].strip().lower()
            for stock_name in list(stock.keys()):
                if isinstance(stock[stock_name], dict): continue
                if stock_name.strip().lower() == key:
                    try: current = float(stock[stock_name] or 0)
                    except Exception: current = 0
                    stock[stock_name] = max(0.0, current - p["qty"])
                    changed = True; break
        if changed: save_stock(stock)

    def on_pick(e: ft.FilePickerResultEvent):
        if not e.files: return
        wk = week_key(state["active_week"])
        folder = os.path.join(UPLOAD_ROOT, wk)
        os.makedirs(folder, exist_ok=True)
        recs = by_week.get(wk, [])
        existing = {r["Файл"] for r in recs}
        for f in e.files:
            if f.name in existing: continue
            dest = os.path.join(folder, f.name)
            try:
                if f.path: shutil.copy(f.path, dest)
                else:
                    with open(dest, "wb") as out: out.write(f.read())
                rec = parse_file(dest, f.name)
                recs.append(rec)
                consume_from_stock(rec)
            except Exception as ex:
                page.show_snack_bar(ft.SnackBar(ft.Text(f"{f.name}: {ex}")))
        by_week[wk] = recs
        save_data(by_week)
        set_active_week(state["active_week"])

    fp.on_result = on_pick

    def pick_files(e):
        fp.pick_files(allow_multiple=True, allowed_extensions=["xlsx"])

    def switch_page(name):
        state["page"] = name
        main_col.visible = (name == "main")
        shifts_col.visible = (name == "shifts")
        materials_col.visible = (name == "materials")
        stock_col.visible = (name == "stock")
        detail_col.visible = (name == "detail")
        weeks_panel.visible = (name != "stock")
        if name == "main": render_main()
        elif name == "shifts": render_shifts()
        elif name == "materials": render_materials()
        elif name == "stock": render_stock()
        else: render_detail()
        page.update()

    def go_main(e=None): switch_page("main")
    def go_shifts(e=None): switch_page("shifts")
    def go_materials(e=None): switch_page("materials")
    def go_stock(e=None): switch_page("stock")

    def nav_row():
        def btn(label, page_name, click):
            active = state["page"] == page_name
            return ft.ElevatedButton(
                label, on_click=click, height=40,
                bgcolor=COLOR_NAV_ACTIVE if active else "#FFE082",
                color="#3E2723",
            )
        return ft.Row([
            btn("🏠 Наряды", "main", go_main),
            btn("👷 Смены", "shifts", go_shifts),
            btn("🛒 Материалы", "materials", go_materials),
            btn("📦 Склад", "stock", go_stock),
        ], spacing=10)

    def works_block(title, works, bg, border):
        cols = [
            ft.DataColumn(ft.Text("Работа", weight=ft.FontWeight.BOLD)),
            ft.DataColumn(ft.Text("Часы", weight=ft.FontWeight.BOLD), numeric=True),
            ft.DataColumn(ft.Text("Стоимость", weight=ft.FontWeight.BOLD), numeric=True),
        ]
        rows = [ft.DataRow(cells=[
            ft.DataCell(ft.Text(w["работа"])),
            ft.DataCell(ft.Text(f"{w['часы']:.2f}")),
            ft.DataCell(ft.Text(f"{w['стоимость']:.2f} ₽")),
        ]) for w in works]
        return ft.Container(
            content=ft.Column([ft.Text(title, weight=ft.FontWeight.BOLD, size=14),
                               ft.DataTable(columns=cols, rows=rows)], spacing=6),
            bgcolor=bg, border=ft.border.all(2, border), border_radius=8, padding=12,
        )

    def parts_block(title, parts, bg, border):
        cols = [
            ft.DataColumn(ft.Text("Наименование", weight=ft.FontWeight.BOLD)),
            ft.DataColumn(ft.Text("Кол-во", weight=ft.FontWeight.BOLD), numeric=True),
            ft.DataColumn(ft.Text("Цена", weight=ft.FontWeight.BOLD), numeric=True),
            ft.DataColumn(ft.Text("Сумма", weight=ft.FontWeight.BOLD), numeric=True),
        ]
        rows = [ft.DataRow(cells=[
            ft.DataCell(ft.Text(p["name"])),
            ft.DataCell(ft.Text(f"{p['qty']:.2f}")),
            ft.DataCell(ft.Text(f"{p['price']:.2f} ₽")),
            ft.DataCell(ft.Text(f"{p['sum']:.2f} ₽")),
        ]) for p in parts]
        return ft.Container(
            content=ft.Column([ft.Text(title, weight=ft.FontWeight.BOLD, size=14),
                               ft.DataTable(columns=cols, rows=rows)], spacing=6),
            bgcolor=bg, border=ft.border.all(2, border), border_radius=8, padding=12,
        )

    def move_plate(plate, from_wk, direction):
        try: from_date = datetime.strptime(from_wk, "%Y-%m-%d").date()
        except Exception: return
        if direction < 0: to_date, _ = week_bounds(from_date - timedelta(days=1))
        else:
            _, e = week_bounds(from_date)
            to_date, _ = week_bounds(e + timedelta(days=1))
        to_wk = week_key(to_date)
        if to_date not in weeks:
            weeks.append(to_date); weeks.sort()
        src = by_week.get(from_wk, [])
        moving = [r for r in src if (r.get("Госномер") or "—") == plate]
        if not moving: return
        by_week[from_wk] = [r for r in src if (r.get("Госномер") or "—") != plate]
        dst = by_week.get(to_wk, [])
        existing_names = {r["Файл"] for r in dst}
        for r in moving:
            if r["Файл"] in existing_names: continue
            old_path = os.path.join(UPLOAD_ROOT, from_wk, r["Файл"])
            new_folder = os.path.join(UPLOAD_ROOT, to_wk)
            os.makedirs(new_folder, exist_ok=True)
            new_path = os.path.join(new_folder, r["Файл"])
            try:
                if os.path.exists(old_path): shutil.copy2(old_path, new_path)
            except Exception as ex: print("Не удалось скопировать файл:", ex)
            dst.append(r)
        by_week[to_wk] = dst
        save_data(by_week)
        state["selected_doc"] = None
        state["active_week"] = to_date
        switch_page("main")

    def render_detail():
        detail_col.controls.clear()
        detail_col.controls.append(nav_row())
        if not state["selected_doc"]:
            detail_col.controls.append(ft.Text("Прицеп не выбран", italic=True)); return
        wk_s, fn_s = state["selected_doc"]
        sel = next((r for r in by_week.get(wk_s, []) if r["Файл"] == fn_s), None)
        if not sel:
            detail_col.controls.append(ft.Text("Документ не найден", italic=True)); return
        total_mat = sum(p["sum"] for p in sel.get("Запчасти_detail", []))

        def back(e): state["selected_doc"] = None; switch_page("main")
        def prev_week(e): move_plate(sel["Госномер"], wk_s, -1)
        def next_week(e): move_plate(sel["Госномер"], wk_s, +1)

        detail_col.controls.append(ft.Row([
            ft.ElevatedButton("⬅ Назад", on_click=back, height=30, bgcolor="#FFE082"),
            ft.ElevatedButton("⬅ Пред. неделя", on_click=prev_week, height=30, bgcolor="#B3D4F0"),
            ft.ElevatedButton("След. неделя ➡", on_click=next_week, height=30, bgcolor="#B3D4F0"),
        ], spacing=10))

        blocks = [ft.Container(
            content=ft.Column([
                ft.Text(f"🔎 {sel['Вид техники']} · {sel['Госномер']}", weight=ft.FontWeight.BOLD, size=20),
                ft.Text(f"Лист обращения: {sel['Лист обращения']}"),
                ft.Text(f"Приём: {sel['Дата приёма']} → Окончание: {sel['Дата окончания']}"),
                ft.Text(f"Дней: {sel['Дней']} · Часов/день: {sel['Часов/день']}"),
                ft.Divider(),
                ft.Text(f"🔧 Слесарные: {sel['Слесарные ч']} ч", size=16, weight=ft.FontWeight.BOLD),
                ft.Text(f"⚡ Сварочные: {sel['Сварочные ч']} ч", size=16, weight=ft.FontWeight.BOLD),
                ft.Text(f"🛒 Материалы: {total_mat:,.2f} ₽", size=16, weight=ft.FontWeight.BOLD),
                ft.Text(f"📊 Всего часов: {sel['Всего ч']} ч", size=18, weight=ft.FontWeight.BOLD),
            ], spacing=4),
            bgcolor=COLOR_DETAIL_BG, border=ft.border.all(2, COLOR_DETAIL_BORDER),
            border_radius=8, padding=12,
        )]
        if sel.get("Работы слесарные"):
            blocks.append(works_block("🔧 Слесарные работы", sel["Работы слесарные"], COLOR_SLES_BG, COLOR_SLES_BORDER))
        if sel.get("Работы сварочные"):
            blocks.append(works_block("⚡ Сварочные работы", sel["Работы сварочные"], COLOR_SVAR_BG, COLOR_SVAR_BORDER))
        if sel.get("Запчасти_detail"):
            blocks.append(parts_block("🛒 Материалы документа", sel["Запчасти_detail"], COLOR_PARTS_BG, COLOR_PARTS_BORDER))
        detail_col.controls.append(ft.Column(blocks, spacing=10))

    def render_main():
        main_col.controls.clear()
        main_col.controls.append(nav_row())

        sel_w = state["active_week"]
        wk = week_key(sel_w)
        recs = by_week.get(wk, [])
        total_sles = sum(r["Слесарные ч"] for r in recs)
        total_svar = sum(r["Сварочные ч"] for r in recs)
        total_all = total_sles + total_svar
        total_mat = sum(r.get("Сумма материалов", 0) for r in recs)

        ts_hours = 0.0
        for _, hmap in smena.get("hours", {}).items():
            for day in [week_bounds(sel_w)[0] + timedelta(days=i) for i in range(7)]:
                try: ts_hours += float(str(hmap.get(day.isoformat(), "")).replace(",", ".") or 0)
                except Exception: pass

        main_col.controls.append(ft.Text(f"📁 Неделя {week_label(sel_w)}", size=20, weight=ft.FontWeight.BOLD))
        main_col.controls.append(ft.Row([
            ft.ElevatedButton("📤 Загрузить .xlsx", on_click=pick_files, bgcolor="#FFE082"),
        ]))
        main_col.controls.append(ft.Container(
            content=ft.Column([
                ft.Text("📈 Часы за неделю", size=16, weight=ft.FontWeight.BOLD),
                ft.Text(f"🔧 Слесарные: {total_sles:.1f} ч", size=15),
                ft.Text(f"⚡ Сварочные: {total_svar:.1f} ч", size=15),
                ft.Text(f"📊 Сумма (слес.+свар.): {total_all:.1f} ч", size=16, weight=ft.FontWeight.BOLD),
                ft.Text(f"🛒 Материалы за неделю: {total_mat:,.2f} ₽", size=15),
                ft.Divider(),
                ft.Text(f"🕒 Табельные часы за неделю: {ts_hours:.1f} ч", size=15, weight=ft.FontWeight.BOLD),
            ], spacing=4),
            bgcolor="#CCE0F5", border=ft.border.all(2, "#2E6DA4"),
            border_radius=8, padding=12,
        ))

        def on_search(e):
            state["search"] = e.control.value
            render_main(); page.update()

        main_col.controls.append(ft.TextField(
            label="🔍 Поиск по госномеру или листу обращения (по всем неделям)",
            value=state["search"], on_change=on_search,
        ))
        main_col.controls.append(ft.Divider())

        q = state["search"].strip().lower()

        if q:
            found = []
            for wkk, rlist in by_week.items():
                for r in rlist:
                    plate = (r.get("Госномер") or "—")
                    sheet = (r.get("Лист обращения") or "")
                    if q in plate.lower() or q in sheet.lower():
                        found.append((wkk, r))
            main_col.controls.append(ft.Text(f"Найдено нарядов: {len(found)}", size=18, weight=ft.FontWeight.BOLD))
            cards_row = ft.Row(wrap=True, spacing=10, run_spacing=10)
            max_h = max((r["Всего ч"] for _, r in found), default=0) or 1.0
            for wkk, r in found:
                hours = r["Всего ч"]
                ratio = max(0.0, min(1.0, hours / max_h))
                r_ = int(180 + (230 - 180) * ratio)
                g_ = int(230 + (180 - 230) * ratio)
                bg = f"#{r_:02X}{g_:02X}B0"

                def make_open_found(wk_, f):
                    def h(e):
                        state["active_week"] = datetime.strptime(wk_, "%Y-%m-%d").date()
                        state["selected_doc"] = (wk_, f)
                        switch_page("detail")
                    return h

                cards_row.controls.append(ft.Container(
                    content=ft.Column([
                        ft.Text(f"🚚 {r.get('Госномер') or '—'}", weight=ft.FontWeight.BOLD, size=15),
                        ft.Text(f"📄 {r.get('Лист обращения') or '—'}", size=14, weight=ft.FontWeight.BOLD),
                        ft.Text(f"🔧 {r.get('Вид техники', '—')}", size=14),
                        ft.Text(f"⏱ {hours:.1f} ч", size=14),
                        ft.Text(f"📅 оконч. {r.get('Дата окончания') or '—'}", size=14),
                        ft.Text(f"неделя: {week_label(datetime.strptime(wkk, '%Y-%m-%d').date())}", size=11, italic=True),
                        ft.ElevatedButton("Открыть", on_click=make_open_found(wkk, r["Файл"]), height=26),
                    ], spacing=3),
                    bgcolor=bg, border=ft.border.all(2, "#2E6DA4"), border_radius=8, padding=10, width=230,
                ))
            main_col.controls.append(cards_row)
            return

        if not recs:
            main_col.controls.append(ft.Text("Файлов нет", italic=True))
        else:
            by_plate = {}
            for r in recs:
                by_plate.setdefault(r.get("Госномер") or "—", []).append(r)

            plates = list(by_plate.items())
            plates.sort(key=lambda x: len(x[1]), reverse=True)
            total_orders = sum(len(pr) for _, pr in plates)
            main_col.controls.append(ft.Text(f"Нарядов — {total_orders}", size=18, weight=ft.FontWeight.BOLD))

            all_recs_flat = [r for _, pr in plates for r in pr]
            max_h = max((r["Всего ч"] for r in all_recs_flat), default=0) or 1.0

            cards_row = ft.Row(wrap=True, spacing=10, run_spacing=10)
            for plate, pr in plates:
                pr_sorted = sorted(pr, key=lambda r: (r.get("Дата окончания") or ""))
                for r in pr_sorted:
                    fname = r["Файл"]
                    hours = r["Всего ч"]

                    def make_open_one(week, f):
                        def h(e):
                            state["selected_doc"] = (week, f)
                            switch_page("detail")
                        return h

                    def make_del_one(week, f):
                        def h(e):
                            by_week[week] = [x for x in by_week.get(week, []) if x["Файл"] != f]
                            save_data(by_week); render_main(); page.update()
                        return h

                    ratio = max(0.0, min(1.0, hours / max_h))
                    r_ = int(180 + (230 - 180) * ratio)
                    g_ = int(230 + (180 - 230) * ratio)
                    bg = f"#{r_:02X}{g_:02X}B0"

                    cards_row.controls.append(ft.Container(
                        content=ft.Column([
                            ft.Text(f"🚚 {plate}", weight=ft.FontWeight.BOLD, size=15),
                            ft.Text(f"📄 {r.get('Лист обращения') or '—'}", size=14, weight=ft.FontWeight.BOLD),
                            ft.Text(f"🔧 {r.get('Вид техники', '—')}", size=14),
                            ft.Text(f"⏱ {hours:.1f} ч (слес. {r.get('Слесарные ч', 0):.1f} / свар. {r.get('Сварочные ч', 0):.1f})", size=14),
                            ft.Text(f"📅 оконч. {r.get('Дата окончания') or '—'}", size=14),
                            ft.Row([
                                ft.ElevatedButton("Открыть", on_click=make_open_one(wk, fname), height=26),
                                ft.ElevatedButton("🗑 Удалить", on_click=make_del_one(wk, fname),
                                                  height=26, bgcolor="#EF9A9A"),
                            ], spacing=4),
                        ], spacing=3),
                        bgcolor=bg, border=ft.border.all(2, "#2E6DA4"), border_radius=8, padding=10, width=230,
                    ))
            main_col.controls.append(cards_row)

    # ---------- СМЕНЫ ----------
    def render_shifts():
        shifts_col.controls.clear()
        shifts_col.controls.append(nav_row())
        shifts_col.controls.append(ft.Text("👷 Смены: табель по дням", size=20, weight=ft.FontWeight.BOLD))

        def set_period(p):
            state["smena_period"] = p; render_shifts(); page.update()

        shifts_col.controls.append(ft.Row([
            ft.ElevatedButton("Неделя", on_click=lambda e: set_period("week"),
                              bgcolor=COLOR_NAV_ACTIVE if state["smena_period"] == "week" else "#FFE082"),
            ft.ElevatedButton("Месяц", on_click=lambda e: set_period("month"),
                              bgcolor=COLOR_NAV_ACTIVE if state["smena_period"] == "month" else "#FFE082"),
        ], spacing=10))

        if state["smena_period"] == "week":
            sel_w = state["active_week"]
            w_start, _ = week_bounds(sel_w)
            days = [w_start + timedelta(days=i) for i in range(7)]
            period_label = f"Неделя {week_label(sel_w)}"
        else:
            y, m = state["smena_month"]
            first = date(y, m, 1)
            last = (date(y + 1, 1, 1) if m == 12 else date(y, m + 1, 1)) - timedelta(days=1)
            days = [first + timedelta(days=i) for i in range((last - first).days + 1)]
            period_label = f"Месяц {first.strftime('%m.%Y')}"

        shifts_col.controls.append(ft.Text(period_label, size=16, weight=ft.FontWeight.BOLD))

        if state["smena_period"] == "month":
            def set_month(offset):
                y, m = state["smena_month"]
                m += offset
                if m < 1: m = 12; y -= 1
                elif m > 12: m = 1; y += 1
                state["smena_month"] = (y, m); render_shifts(); page.update()
            shifts_col.controls.append(ft.Row([
                ft.ElevatedButton("◀ Пред. месяц", on_click=lambda e: set_month(-1), height=28),
                ft.Text(f"{days[0].strftime('%m.%Y')}", size=14, weight=ft.FontWeight.BOLD),
                ft.ElevatedButton("След. месяц ▶", on_click=lambda e: set_month(+1), height=28),
            ], spacing=10))

        workers = smena["workers"]
        hours_map = smena["hours"]
        roles = smena["roles"]
        rates = smena["rates"]

        total_all = 0.0
        total_cost = 0.0
        for w in workers:
            rate = float(str(rates.get(w, 0) or 0).replace(",", "."))
            for d_ in days:
                iso = d_.isoformat()
                try: v = float(str(hours_map.get(w, {}).get(iso, "")).replace(",", ".") or 0)
                except Exception: v = 0.0
                total_all += v
                total_cost += v * rate

        shifts_col.controls.append(ft.Container(
            content=ft.Column([
                ft.Text(f"📊 Итого часов: {total_all:.1f}", size=16, weight=ft.FontWeight.BOLD),
                ft.Text(f"💰 Стоимость работ: {total_cost:,.2f} ₽", size=16, weight=ft.FontWeight.BOLD),
            ], spacing=4),
            bgcolor="#CCE0F5", border=ft.border.all(2, "#2E6DA4"), border_radius=8, padding=12,
        ))

        new_name = ft.TextField(label="ФИО", width=180, height=40)
        new_role = ft.TextField(label="Должность", width=170, height=40)
        new_rate = ft.TextField(label="Ставка ₽/ч", width=110, height=40)

        def add_worker(e):
            name = new_name.value.strip()
            if not name or name in workers: return
            workers.append(name)
            roles[name] = new_role.value.strip()
            try: rates[name] = float(str(new_rate.value).replace(",", ".") or 0)
            except Exception: rates[name] = 0.0
            hours_map.setdefault(name, {})
            save_smena(smena)
            new_name.value = ""; new_role.value = ""; new_rate.value = ""
            render_shifts(); page.update()

        shifts_col.controls.append(ft.Row([
            new_name, new_role, new_rate,
            ft.ElevatedButton("➕ Добавить", on_click=add_worker, height=40, bgcolor="#A5D6A7"),
        ], spacing=8))

        def make_hour_change(worker, day_iso):
            def h(e):
                hours_map.setdefault(worker, {})[day_iso] = e.control.value
                save_smena(smena)
                render_shifts(); page.update()
            return h

        def make_meta_change(worker, field):
            def h(e):
                if field == "role": roles[worker] = e.control.value
                elif field == "rate":
                    try: rates[worker] = float(str(e.control.value).replace(",", ".") or 0)
                    except Exception: rates[worker] = 0.0
                save_smena(smena)
            return h

        def make_del_worker(worker):
            def h(e):
                workers.remove(worker); hours_map.pop(worker, None)
                roles.pop(worker, None); rates.pop(worker, None)
                save_smena(smena); render_shifts(); page.update()
            return h

        cols = [
            ft.DataColumn(ft.Text("ФИО", weight=ft.FontWeight.BOLD)),
            ft.DataColumn(ft.Text("Должность", weight=ft.FontWeight.BOLD)),
            ft.DataColumn(ft.Text("Ставка ₽/ч", weight=ft.FontWeight.BOLD)),
        ]
        for d_ in days:
            cols.append(ft.DataColumn(ft.Text(d_.strftime("%d.%m"), weight=ft.FontWeight.BOLD), numeric=True))
        cols.append(ft.DataColumn(ft.Text("Итого ч", weight=ft.FontWeight.BOLD), numeric=True))
        cols.append(ft.DataColumn(ft.Text("Стоимость", weight=ft.FontWeight.BOLD), numeric=True))
        cols.append(ft.DataColumn(ft.Text("", weight=ft.FontWeight.BOLD)))

        rows = []
        for w in workers:
            worker_total = 0.0
            cells = [
                ft.DataCell(ft.Text(w, weight=ft.FontWeight.BOLD)),
                ft.DataCell(ft.TextField(value=roles.get(w, ""), width=130, height=32,
                                         text_size=12, content_padding=4,
                                         on_change=make_meta_change(w, "role"))),
                ft.DataCell(ft.TextField(value=str(rates.get(w, 0)), width=75, height=32,
                                         text_size=12, content_padding=4,
                                         on_change=make_meta_change(w, "rate"))),
            ]
            for d_ in days:
                iso = d_.isoformat()
                val = hours_map.get(w, {}).get(iso, "")
                try: worker_total += float(str(val).replace(",", ".") or 0)
                except Exception: pass
                cells.append(ft.DataCell(ft.TextField(
                    value=str(val), width=48, height=32, text_size=12,
                    content_padding=2, text_align=ft.TextAlign.CENTER,
                    on_change=make_hour_change(w, iso),
                )))
            rate = float(str(rates.get(w, 0) or 0).replace(",", "."))
            cells.append(ft.DataCell(ft.Text(f"{worker_total:.1f}")))
            cells.append(ft.DataCell(ft.Text(f"{worker_total * rate:,.0f} ₽")))
            cells.append(ft.DataCell(ft.ElevatedButton("🗑", on_click=make_del_worker(w),
                                                       height=26, bgcolor="#EF9A9A")))
            rows.append(ft.DataRow(cells=cells))

        table = ft.DataTable(columns=cols, rows=rows,
                             column_spacing=2, horizontal_margin=4,
                             data_row_min_height=38, data_row_max_height=42)
        shifts_col.controls.append(table)

    # ---------- МАТЕРИАЛЫ ----------
    def render_materials():
        materials_col.controls.clear()
        materials_col.controls.append(nav_row())
        materials_col.controls.append(ft.Text("🛒 Материалы за неделю", size=20, weight=ft.FontWeight.BOLD))

        sel_w = state["active_week"]
        wk = week_key(sel_w)
        recs = by_week.get(wk, [])

        agg = {}
        for rec in recs:
            for p in rec.get("Запчасти_detail", []):
                k = p["name"].strip().lower()
                if k not in agg:
                    agg[k] = {"name": p["name"], "qty": 0.0, "price": p["price"], "sum": 0.0}
                agg[k]["qty"] += p["qty"]; agg[k]["sum"] += p["sum"]

        if not agg:
            materials_col.controls.append(ft.Text("Материалов нет", italic=True)); return

        total_mat = sum(m["sum"] for m in agg.values())
        materials_col.controls.append(ft.Container(
            content=ft.Text(f"💰 Сумма всех материалов за неделю: {total_mat:,.2f} ₽",
                            size=18, weight=ft.FontWeight.BOLD),
            bgcolor=COLOR_PARTS_BG, border=ft.border.all(2, COLOR_PARTS_BORDER),
            border_radius=8, padding=12,
        ))

        if state["material_filter"]:
            mkey = state["material_filter"]
            found = []
            for r in recs:
                for p in r.get("Запчасти_detail", []):
                    if p["name"].strip().lower() == mkey:
                        found.append((r, p)); break

            def back_mat(e):
                state["material_filter"] = None; render_materials(); page.update()

            materials_col.controls.append(ft.Row([
                ft.ElevatedButton("⬅ К списку материалов", on_click=back_mat, height=30),
            ]))
            materials_col.controls.append(ft.Text(f"Материал: {found[0][1]['name'] if found else mkey}",
                                                   size=16, weight=ft.FontWeight.BOLD))

            row = ft.Row(wrap=True, spacing=10, run_spacing=10)
            for r, p in found:
                def make_open_from_mat(week, f):
                    def h(e):
                        state["selected_doc"] = (week, f); switch_page("detail")
                    return h
                row.controls.append(ft.Container(
                    content=ft.Column([
                        ft.Text(f"🚚 {r.get('Госномер') or '—'}", weight=ft.FontWeight.BOLD, size=15),
                        ft.Text(f"📄 {r.get('Лист обращения') or '—'}", size=14),
                        ft.Text(f"🔧 {r.get('Вид техники', '—')}", size=14),
                        ft.Text(f"Кол-во: {p['qty']:.2f} × {p['price']:.2f} ₽ = {p['sum']:.2f} ₽", size=13),
                        ft.Text(f"📅 оконч. {r.get('Дата окончания') or '—'}", size=13),
                        ft.ElevatedButton("Открыть наряд", on_click=make_open_from_mat(wk, r["Файл"]), height=26),
                    ], spacing=3),
                    bgcolor=COLOR_PARTS_BG, border=ft.border.all(2, COLOR_PARTS_BORDER),
                    border_radius=8, padding=10, width=240,
                ))
            materials_col.controls.append(row)
            return

        # таблица, где наименование — кнопка
        cols = [
            ft.DataColumn(ft.Text("Наименование", weight=ft.FontWeight.BOLD)),
            ft.DataColumn(ft.Text("Кол-во", weight=ft.FontWeight.BOLD), numeric=True),
            ft.DataColumn(ft.Text("Цена", weight=ft.FontWeight.BOLD), numeric=True),
            ft.DataColumn(ft.Text("Сумма", weight=ft.FontWeight.BOLD), numeric=True),
        ]
        rows = []
        for k, m in sorted(agg.items(), key=lambda x: x[1]["sum"], reverse=True):
            def make_click(key):
                def h(e):
                    state["material_filter"] = key; render_materials(); page.update()
                return h
            rows.append(ft.DataRow(cells=[
                ft.DataCell(ft.ElevatedButton(m["name"], on_click=make_click(k),
                                              bgcolor=COLOR_PARTS_BG, height=28,
                                              style=ft.ButtonStyle(padding=8))),
                ft.DataCell(ft.Text(f"{m['qty']:.2f}")),
                ft.DataCell(ft.Text(f"{m['price']:.2f} ₽")),
                ft.DataCell(ft.Text(f"{m['sum']:.2f} ₽")),
            ]))
        materials_col.controls.append(ft.DataTable(columns=cols, rows=rows,
                                                   column_spacing=4, horizontal_margin=6))

    # ---------- СКЛАД ----------
    def render_stock():
        stock_col.controls.clear()
        stock_col.controls.append(nav_row())
        stock_col.controls.append(ft.Text("📦 Склад", size=20, weight=ft.FontWeight.BOLD))

        def set_stock_page(p):
            state["stock_page"] = p; render_stock(); page.update()

        stock_col.controls.append(ft.Row([
            ft.ElevatedButton("Остаток", on_click=lambda e: set_stock_page("balance"),
                              bgcolor=COLOR_NAV_ACTIVE if state["stock_page"] == "balance" else "#FFE082"),
            ft.ElevatedButton("Приход", on_click=lambda e: set_stock_page("income"),
                              bgcolor=COLOR_NAV_ACTIVE if state["stock_page"] == "income" else "#FFE082"),
        ], spacing=10))

        if state["stock_page"] == "balance":
            if not price_items:
                stock_col.controls.append(ft.Text(f"Прайс не найден: {PRICE_FILE}", color="#B00020"))
                return

            spent = {}
            for wkk, rlist in by_week.items():
                for r in rlist:
                    for p in r.get("Запчасти_detail", []):
                        k = p["name"].strip().lower()
                        spent[k] = spent.get(k, 0.0) + p["qty"]

            arrived = {}
            for month, table in income.items():
                for mat, days_map in table.items():
                    k = mat.strip().lower()
                    for d_iso, val in days_map.items():
                        try: arrived[k] = arrived.get(k, 0.0) + float(str(val).replace(",", ".") or 0)
                        except Exception: pass

            rows = []
            for item in price_items:
                k = item["name"].strip().lower()
                arr = arrived.get(k, 0.0)
                spr = spent.get(k, 0.0)
                bal = arr - spr
                rows.append(ft.DataRow(cells=[
                    ft.DataCell(ft.Text(item["name"])),
                    ft.DataCell(ft.Text(f"{item['price']:.2f} ₽")),
                    ft.DataCell(ft.Text(f"{arr:.2f}")),
                    ft.DataCell(ft.Text(f"{spr:.2f}")),
                    ft.DataCell(ft.Text(f"{bal:.2f}", weight=ft.FontWeight.BOLD,
                                        color=("#B00020" if bal < 0 else "#006400"))),
                ]))

            stock_col.controls.append(ft.DataTable(
                columns=[
                    ft.DataColumn(ft.Text("Наименование", weight=ft.FontWeight.BOLD)),
                    ft.DataColumn(ft.Text("Цена", weight=ft.FontWeight.BOLD), numeric=True),
                    ft.DataColumn(ft.Text("Приход", weight=ft.FontWeight.BOLD), numeric=True),
                    ft.DataColumn(ft.Text("Расход", weight=ft.FontWeight.BOLD), numeric=True),
                    ft.DataColumn(ft.Text("Остаток", weight=ft.FontWeight.BOLD), numeric=True),
                ],
                rows=rows, column_spacing=4, horizontal_margin=6,
            ))
            return

        # === ПРИХОД ===
        y, m = state["income_month"]
        first = date(y, m, 1)
        last = (date(y + 1, 1, 1) if m == 12 else date(y, m + 1, 1)) - timedelta(days=1)
        days = [first + timedelta(days=i) for i in range((last - first).days + 1)]
        month_key = first.strftime("%Y-%m")

        def set_month(offset):
            yy, mm = state["income_month"]
            mm += offset
            if mm < 1: mm = 12; yy -= 1
            elif mm > 12: mm = 1; yy += 1
            state["income_month"] = (yy, mm); render_stock(); page.update()

        stock_col.controls.append(ft.Row([
            ft.ElevatedButton("◀ Пред. месяц", on_click=lambda e: set_month(-1), height=28),
            ft.Text(first.strftime("%m.%Y"), size=14, weight=ft.FontWeight.BOLD),
            ft.ElevatedButton("След. месяц ▶", on_click=lambda e: set_month(+1), height=28),
        ], spacing=10))

        # выбор материала (чтобы не грузить 200×30 полей)
        mat_names = [it["name"] for it in price_items]
        if state["income_mat"] is None and mat_names:
            state["income_mat"] = mat_names[0]

        def on_mat_change(e):
            state["income_mat"] = e.control.value
            render_stock(); page.update()

        mat_dd = ft.Dropdown(
            label="Материал", width=500,
            value=state["income_mat"],
            options=[ft.dropdown.Option(n) for n in mat_names],
            on_change=on_mat_change,
        )
        stock_col.controls.append(mat_dd)

        mat = state["income_mat"]
        if mat:
            month_table = income.get(month_key, {}).get(mat, {})

            def make_income_change(d_iso):
                def h(e):
                    income.setdefault(month_key, {}).setdefault(mat, {})[d_iso] = e.control.value
                    save_income(income)
                return h

            cols = [ft.DataColumn(ft.Text("Дата", weight=ft.FontWeight.BOLD)),
                    ft.DataColumn(ft.Text("Кол-во", weight=ft.FontWeight.BOLD), numeric=True)]
            rows = []
            for d_ in days:
                iso = d_.isoformat()
                val = month_table.get(iso, "")
                rows.append(ft.DataRow(cells=[
                    ft.DataCell(ft.Text(d_.strftime("%d.%m.%Y"))),
                    ft.DataCell(ft.TextField(value=str(val), width=90, height=32,
                                             text_size=12, content_padding=4,
                                             on_change=make_income_change(iso))),
                ]))
            stock_col.controls.append(ft.DataTable(columns=cols, rows=rows,
                                                   column_spacing=4, horizontal_margin=6,
                                                   data_row_min_height=34, data_row_max_height=38))

    rebuild_weeks()
    render_main()
    render_shifts()
    render_materials()
    render_stock()
    render_detail()

    content_area = ft.Column([main_col, shifts_col, materials_col, stock_col, detail_col],
                             spacing=0, expand=True, alignment=ft.MainAxisAlignment.START)

    page.add(
        ft.Row([
            weeks_panel,
            ft.Container(content=content_area, expand=True),
        ], expand=True, spacing=12, vertical_alignment=ft.CrossAxisAlignment.START)
    )


if __name__ == "__main__":
    ft.app(target=main)