import os
from datetime import datetime
import flet as ft
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement


def main(page: ft.Page):
    page.title = "حاسبة فواتير البيع"
    page.rtl = True
    page.scroll = ft.ScrollMode.AUTO
    page.padding = 20

    items = []
    grand_total = 0.0

    shop_field = ft.TextField(label="اسم المحل")
    name_field = ft.TextField(label="اسم المنتج")
    price_field = ft.TextField(label="سعر الوحدة", keyboard_type=ft.KeyboardType.NUMBER)
    qty_field = ft.TextField(label="الكمية", keyboard_type=ft.KeyboardType.NUMBER)

    items_column = ft.Column(spacing=6)
    total_text = ft.Text("المجموع الكلي: 0.00", size=20, weight=ft.FontWeight.BOLD, color="blue")
    status_text = ft.Text("", size=14)

    def refresh_ui():
        items_column.controls.clear()
        for idx, item in enumerate(items):
            name, qty, price, sub = item
            row = ft.Row(
                alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                controls=[
                    ft.Text(f"{name} | {qty} × {price:.2f} = {sub:.2f}", size=15),
                    ft.IconButton(
                        icon=ft.Icons.DELETE,
                        icon_color="red",
                        on_click=lambda e, i=idx: remove_item(i),
                    ),
                ],
            )
            items_column.controls.append(row)
        total_text.value = f"المجموع الكلي: {grand_total:.2f}"
        page.update()

    def remove_item(index):
        nonlocal grand_total
        sub = items[index][3]
        grand_total = max(0.0, grand_total - sub)
        items.pop(index)
        refresh_ui()

    def add_item(e):
        nonlocal grand_total
        name = (name_field.value or "").strip()
        price_str = (price_field.value or "").strip()
        qty_str = (qty_field.value or "").strip()

        if not name or not price_str or not qty_str:
            status_text.value = "يرجى ملء اسم المنتج والسعر والكمية."
            status_text.color = "orange"
            page.update()
            return

        try:
            price = float(price_str)
            qty = int(qty_str)
            if price < 0 or qty <= 0:
                raise ValueError
        except ValueError:
            status_text.value = "يرجى إدخال سعر وكمية صحيحين."
            status_text.color = "red"
            page.update()
            return

        sub = price * qty
        grand_total += sub
        items.append((name, qty, price, sub))

        name_field.value = ""
        price_field.value = ""
        qty_field.value = ""
        status_text.value = ""
        refresh_ui()

    def clear_invoice(e):
        nonlocal grand_total
        items.clear()
        grand_total = 0.0
        status_text.value = ""
        refresh_ui()

    def save_invoice(e):
        if not items:
            status_text.value = "الفاتورة فارغة، أضف منتجات أولاً."
            status_text.color = "orange"
            page.update()
            return

        now = datetime.now()
        filename = now.strftime("invoice_%Y-%m-%d_%H-%M-%S.docx")
        save_dir = os.path.join(os.path.expanduser("~"), "Documents")
        os.makedirs(save_dir, exist_ok=True)
        filepath = os.path.join(save_dir, filename)

        doc = Document()
        shop_name = (shop_field.value or "").strip() or "فاتورة مبيعات"
        title = doc.add_heading(shop_name, level=1)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        date_p = doc.add_paragraph(f"التاريخ: {now.strftime('%Y-%m-%d %H:%M')}")
        date_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        table = doc.add_table(rows=1, cols=4)
        table.style = "Table Grid"
        table._tbl.tblPr.append(OxmlElement("w:bidiVisual"))

        titles = ["المنتج", "الكمية", "سعر الوحدة", "المجموع"]
        for i, t in enumerate(titles):
            table.rows[0].cells[i].text = t
            table.rows[0].cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

        for name, qty, price, sub in items:
            row = table.add_row().cells
            vals = [name, str(qty), f"{price:.2f}", f"{sub:.2f}"]
            for i, v in enumerate(vals):
                row[i].text = v
                row[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

        total_p = doc.add_paragraph(f"\nالمجموع الكلي: {grand_total:.2f}")
        total_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        doc.save(filepath)
        status_text.value = f"تم حفظ الفاتورة في: {filepath}"
        status_text.color = "green"
        page.update()

    page.add(
        ft.Text("حاسبة فواتير البيع", size=24, weight=ft.FontWeight.BOLD),
        shop_field,
        name_field,
        price_field,
        qty_field,
        ft.Row(
            wrap=True,
            controls=[
                ft.Button("إضافة للفاتورة", on_click=add_item, bgcolor="green", color="white"),
                ft.Button("حفظ Word", on_click=save_invoice, bgcolor="blue", color="white"),
                ft.Button("فاتورة جديدة", on_click=clear_invoice, bgcolor="red", color="white"),
            ],
        ),
        ft.Divider(),
        items_column,
        total_text,
        status_text,
    )


ft.run(main)