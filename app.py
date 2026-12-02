import os
import sqlite3
from datetime import date
from decimal import Decimal, ROUND_HALF_UP

import streamlit as st
from docx import Document

DB = "smeta.db"
MONEY = Decimal("0.01")
HUNDRED = Decimal("100")

def init_db():
    con = sqlite3.connect(DB)
    con.execute("""
        CREATE TABLE IF NOT EXISTS estimates (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            number TEXT UNIQUE NOT NULL,
            title TEXT,
            customer TEXT,
            executor TEXT,
            created_at TEXT
        )
    """)
    con.execute("""
        CREATE TABLE IF NOT EXISTS items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            estimate_id INTEGER NOT NULL,
            position INTEGER,
            name TEXT,
            unit TEXT,
            qty TEXT,
            price TEXT,
            vat_rate TEXT,
            sum_net TEXT,
            vat TEXT,
            sum_gross TEXT,
            FOREIGN KEY (estimate_id) REFERENCES estimates(id)
        )
    """)
    con.commit()
    con.close()

def save_estimate(number, title, customer, executor, items):
    con = sqlite3.connect(DB)
    cur = con.cursor()
    cur.execute(
        "INSERT INTO estimates(number,title,customer,executor,created_at) VALUES(?,?,?,?,?)",
        (number, title, customer, executor, date.today().isoformat()),
    )
    eid = cur.lastrowid
    for i, it in enumerate(items, start=1):
        cur.execute(
            """INSERT INTO items(estimate_id,position,name,unit,qty,price,vat_rate,sum_net,vat,sum_gross)
               VALUES(?,?,?,?,?,?,?,?,?,?)""",
            (eid, i, it["name"], it["unit"], str(it["qty"]), str(it["price"]),
             str(it["vat_rate"]), str(it["sum_net"]), str(it["vat"]), str(it["sum_gross"])),
        )
    con.commit()
    con.close()
    return eid

def list_estimates():
    con = sqlite3.connect(DB)
    rows = con.execute(
        "SELECT id,number,title,customer,created_at FROM estimates ORDER BY id DESC"
    ).fetchall()
    con.close()
    return rows

def load_estimate(eid):
    con = sqlite3.connect(DB)
    est = con.execute(
        "SELECT number,title,customer,executor FROM estimates WHERE id=?", (eid,)
    ).fetchone()
    items = con.execute(
        """SELECT position,name,unit,qty,price,vat_rate,sum_net,vat,sum_gross
           FROM items WHERE estimate_id=? ORDER BY position""", (eid,)
    ).fetchall()
    con.close()
    return est, items

def q(v):
    return Decimal(v).quantize(MONEY, rounding=ROUND_HALF_UP)

def calc(qty, price, vat_rate):
    net = q(Decimal(str(qty)) * Decimal(str(price)))
    vat = q(net * Decimal(str(vat_rate)) / HUNDRED)
    return net, vat, q(net + vat)

def make_contract(number, title, customer, executor, items):
    doc = Document()
    doc.add_heading(f"Договор № {number}", level=1)
    doc.add_paragraph(f"Дата: {date.today().strftime('%d.%m.%Y')}")
    doc.add_paragraph(f"Заказчик: {customer or '—'}")
    doc.add_paragraph(f"Исполнитель: {executor or '—'}")
    doc.add_paragraph(f"Предмет: {title or '—'}")
    doc.add_heading("Смета", level=2)

    table = doc.add_table(rows=1, cols=6)
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    for i, h in enumerate(["№", "Наименование", "Кол-во", "Цена", "НДС", "Сумма"]):
        hdr[i].text = h

    total = Decimal("0.00")
    for it in items:
        cells = table.add_row().cells
        cells[0].text = str(it["position"])
        cells[1].text = f"{it['name']} ({it['unit']})"
        cells[2].text = str(it["qty"])
        cells[3].text = f"{it['price']:.2f}"
        cells[4].text = f"{it['vat']:.2f}"
        cells[5].text = f"{it['sum_gross']:.2f}"
        total += it["sum_gross"]

    doc.add_paragraph(f"ИТОГО с НДС: {total:.2f} ₽")
    path = f"contract_{number}.docx"
    doc.save(path)
    return path

st.set_page_config(page_title="Сметы и договоры", page_icon="📄", layout="wide")
init_db()

st.title("📄 Сметы и договоры")

tab1, tab2 = st.tabs(["Новая смета", "Сохранённые сметы"])

with tab1:
    col1, col2, col3 = st.columns(3)
    number = col1.text_input("Номер сметы", value=f"СМ-{date.today().strftime('%Y%m%d')}-01")
    title = col2.text_input("Название / предмет")
    customer = col3.text_input("Заказчик")

    executor = st.text_input("Исполнитель")

    st.subheader("Позиции сметы")
    default = [{"name": "", "unit": "шт", "qty": 1.0, "price": 0.0, "vat_rate": 20.0}]
    rows = st.session_state.get("rows", default)
    edited = st.data_editor(
        rows,
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "name": "Наименование",
            "unit": "Ед.",
            "qty": st.column_config.NumberColumn("Кол-во", min_value=0.0, format="%.3f"),
            "price": st.column_config.NumberColumn("Цена", min_value=0.0, format="%.2f"),
            "vat_rate": st.column_config.NumberColumn("НДС %", min_value=0.0, format="%.2f"),
        },
        key="editor",
    )
    st.session_state["rows"] = edited

    calc_items = []
    t_net = t_vat = t_gross = Decimal("0.00")
    for i, r in enumerate(edited, start=1):
        if not r.get("name"):
            continue
        net, vat, gross = calc(r["qty"], r["price"], r["vat_rate"])
        calc_items.append({
            "position": i, "name": r["name"], "unit": r["unit"],
            "qty": r["qty"], "price": Decimal(str(r["price"])),
            "vat_rate": Decimal(str(r["vat_rate"])),
            "sum_net": net, "vat": vat, "sum_gross": gross,
        })
        t_net += net; t_vat += vat; t_gross += gross

    c1, c2, c3 = st.columns(3)
    c1.metric("Сумма без НДС", f"{t_net:.2f} ₽")
    c2.metric("НДС", f"{t_vat:.2f} ₽")
    c3.metric("Итого с НДС", f"{t_gross:.2f} ₽")

    if st.button("💾 Сохранить смету", type="primary"):
        if not number:
            st.error("Укажи номер сметы")
        elif not calc_items:
            st.error("Добавь хотя бы одну позицию с наименованием")
        else:
            try:
                save_estimate(number, title, customer, executor, calc_items)
                st.success(f"Смета {number} сохранена")
            except sqlite3.IntegrityError:
                st.error("Смета с таким номером уже существует")

with tab2:
    rows = list_estimates()
    if not rows:
        st.info("Пока нет сохранённых смет")
    else:
        st.write("Выбери смету:")
        options = {f"{r[1]} — {r[2] or 'без названия'}": r[0] for r in rows}
        pick = st.selectbox("Смета", list(options.keys()))
        eid = options[pick]
        est, items = load_estimate(eid)
        number, title, customer, executor = est

        st.subheader(f"Смета {number}")
        st.write(f"**{title or '—'}**")
        st.write(f"Заказчик: {customer or '—'}")

        rows_out = [
            {"№": it[0], "Наименование": it[1], "Ед.": it[2],
             "Кол-во": it[3], "Цена": it[4], "НДС %": it[5],
             "Без НДС": it[6], "НДС": it[7], "Сумма": it[8]}
            for it in items
        ]
        st.dataframe(rows_out, use_container_width=True)

        total = sum(Decimal(it[8]) for it in items)
        st.markdown(f"### Итого с НДС: **{total:.2f} ₽**")

        items_for_doc = [
            {"position": it[0], "name": it[1], "unit": it[2],
             "qty": it[3], "price": Decimal(it[4]), "vat": Decimal(it[7]),
             "sum_gross": Decimal(it[8])}
            for it in items
        ]
        if st.button("📄 Сгенерировать договор (DOCX)"):
            path = make_contract(number, title, customer, executor, items_for_doc)
            with open(path, "rb") as f:
                st.download_button(
                    "⬇️ Скачать договор", f,
                    file_name=os.path.basename(path),
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
