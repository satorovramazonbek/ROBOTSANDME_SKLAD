import tkinter as tk
from tkinter import messagebox
from PIL import Image, ImageTk
import os
import datetime
import openpyxl
from tkinter import filedialog

from database import init_db, get_products, delete_product, reorder_ids
from windows import open_add_window, open_quantity_window, open_transfer_window,open_add_window2

sort_by = None
sort_reverse = False

HEADER_FONT = ("Segoe UI", 12, "bold")
TEXT_FONT = ("Segoe UI", 11)
BUTTON_STYLE = {
    "font": ("Segoe UI", 11, "bold"),
    "fg": "white",
    "activeforeground": "white",
    "bd": 0,
    "relief": "ridge",
    "cursor": "hand2",
    "padx": 10,
    "pady": 6
}

def on_delete(product_id, name, refresh_func):
    if messagebox.askyesno("Удалить", f"Удалить '{name}'?"):
        delete_product(product_id)
        refresh_func()

def create_table_header(parent, load_func):
    headers = [
        ("ID", "id"),
        ("Фото", None),
        ("Название", "name"),
        ("Цена", "price"),
        ("Магазин", None),
        ("Склад", None),
        ("Общее", "total"),
        ("Действия", None)
    ]
    for col, (header, sort_key) in enumerate(headers):
        frame = tk.Frame(parent, bg="#f8f9fa", bd=1, relief="solid")
        frame.grid(row=0, column=col, sticky="nsew")
        tk.Label(frame, text=header, font=HEADER_FONT, bg="#f8f9fa").pack(side=tk.LEFT, padx=5, pady=3)
        if sort_key:
            tk.Button(frame, text="⇅", font=("Segoe UI", 10), command=lambda k=sort_key: load_func(k), bg="#dee2e6").pack(side=tk.RIGHT, padx=5)

def create_product_row(parent, row, images, refresh_func, index):
    bg_color = "#ffffff" if index % 2 != 0 else "#e9ecef"

    row_frame = tk.Frame(parent, bg=bg_color, bd=1, relief="solid")
    row_frame.grid(row=index, column=0, columnspan=8, sticky="nsew")

    for col in range(8):
        row_frame.grid_columnconfigure(col, weight=1)

    tk.Label(row_frame, text=str(row[0]), font=TEXT_FONT, bg=bg_color).grid(row=0, column=0, padx=5, pady=5)

    img = None
    if row[7] and os.path.exists(row[7]):
        try:
            pil_img = Image.open(row[7]).resize((160, 160))
            img = ImageTk.PhotoImage(pil_img)
        except:
            pass
    images.append(img)
    tk.Label(row_frame, image=img, bg=bg_color).grid(row=0, column=1, padx=5, pady=5)

    tk.Label(row_frame, text=row[1], font=("Segoe UI", 11, "bold"), anchor="w", bg=bg_color).grid(row=0, column=2, sticky="w", padx=5)
    tk.Label(row_frame, text=f"{row[2]} сум", font=TEXT_FONT, bg=bg_color).grid(row=0, column=3)
    tk.Label(row_frame, text=f"{row[3]} ({row[4]})", font=TEXT_FONT, bg=bg_color).grid(row=0, column=4)
    tk.Label(row_frame, text=f"{row[5]} ({row[6]})", font=TEXT_FONT, bg=bg_color).grid(row=0, column=5)

    total = row[3] + row[5]
    if total < 30:
        total_bg = "#dc3545"
        total_fg = "white"
    else:
        total_bg = bg_color
        total_fg = "black"

    tk.Label(row_frame, text=str(total), font=("Segoe UI", 11, "bold"), fg=total_fg, bg=total_bg, pady=3).grid(row=0, column=6, sticky="nsew", padx=1, pady=2)

    btn_frame = tk.Frame(row_frame, bg=bg_color)
    btn_frame.grid(row=0, column=7, padx=5)

    for text, btn_color, command in [
        ("➖", "#28a745", lambda: open_quantity_window(row[0], row[3], refresh_func)),
        ("🔄", "#17a2b8", lambda: open_transfer_window(row[0], refresh_func)),
        ("✏️", "#ffc107", lambda: open_add_window2(refresh_func, existing=row)),
        ("🗑", "#dc3545", lambda: on_delete(row[0], row[1], refresh_func))
    ]:
        tk.Button(btn_frame, text=text, font=("Segoe UI", 10), width=3, bg=btn_color, fg="white",
                  command=command, relief="flat").pack(side=tk.LEFT, padx=2)

# The rest of the code remains unchanged
def export_to_excel():
    data = get_products("")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Products"

    # Установка ширины столбцов
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 30
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 20
    ws.column_dimensions['E'].width = 25
    ws.column_dimensions['F'].width = 20
    ws.column_dimensions['G'].width = 25
    ws.column_dimensions['H'].width = 20
    ws.column_dimensions['I'].width = 15

    # Заголовки
    headers = [
        "ID", "Название товара", "Цена товара",
        "Количество в магазине", "Расположение в магазине",
        "Количество в складе", "Расположение в складе",
        "Общее количество товара", "Изображение"
    ]
    ws.append(headers)

    # Стиль для заголовков
    for col in range(1, len(headers) + 1):
        ws.cell(row=1, column=col).font = openpyxl.styles.Font(bold=True)
        ws.cell(row=1, column=col).alignment = openpyxl.styles.Alignment(horizontal='center')

    for row_idx, row in enumerate(data, start=2):
        total = row[3] + row[5]
        ws.append([
            row[0], row[1], row[2],
            row[3], row[4],
            row[5], row[6],
            total, ""
        ])

        # Добавление изображения, если оно существует
        if row[7] and os.path.exists(row[7]):
            try:
                img = openpyxl.drawing.image.Image(row[7])
                # Масштабирование изображения (примерно до 100x100 пикселей)
                img.width = 100
                img.height = 100
                # Размещение изображения в столбце I (9-й столбец)
                ws.column_dimensions['I'].width = 15  # Ширина столбца для изображений
                ws.row_dimensions[row_idx].height = 80  # Высота строки
                img.anchor = f'I{row_idx}'
                ws.add_image(img)
            except Exception as e:
                print(f"Ошибка при добавлении изображения {row[7]}: {e}")
                ws.cell(row=row_idx, column=9, value="Ошибка изображения")

    # Форматирование данных
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=8):
        for cell in row:
            cell.alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')

    # Форматирование столбца с ценой
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=3).number_format = '#,##0" сум"'

    filename = f"export_{datetime.date.today()}.xlsx"
    save_path = filedialog.asksaveasfilename(
        defaultextension=".xlsx",
        initialfile=filename,
        filetypes=[("Excel Files", "*.xlsx")]
    )

    if save_path:
        try:
            wb.save(save_path)
            messagebox.showinfo("Успешно", f"Экспорт завершён: {save_path}")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить файл: {str(e)}")


def main():
    global sort_by, sort_reverse
    init_db()
    root = tk.Tk()
    root.title("Склад RobotsAndMe")
    root.state("zoomed")
    root.configure(bg="#f8f9fa")
    # root.iconbitmap("robotsandme.ico")
    images = []
    search_var = tk.StringVar()

    # Asosiy search frame
    search_frame = tk.Frame(root, bg="#f8f9fa")
    search_frame.pack(fill=tk.X, pady=5, padx=10)

    # Grid konfiguratsiyasi
    search_frame.grid_columnconfigure(0, weight=1)  # Chap tugmalar
    search_frame.grid_columnconfigure(1, weight=3)  # Qidiruv
    search_frame.grid_columnconfigure(2, weight=1)  # O'ng tugmalar

    # Chap tomondagi tugmalar
    left_btn_frame = tk.Frame(search_frame, bg="#f8f9fa")
    left_btn_frame.grid(row=0, column=0, sticky="w")

    # Yangilash tugmasi
    refresh_btn = tk.Button(
        left_btn_frame,
        text="🔄 Yangilash",
        command=lambda: load_products(),
        bg="#6c757d",
        activebackground="#5a6268",
        **BUTTON_STYLE
    )
    refresh_btn.pack(side=tk.LEFT, padx=5)

    # Tovar qo'shish tugmasi
    tk.Button(
        left_btn_frame,
        text="➕ Товар",
        command=lambda: open_add_window(lambda: load_products()),
        bg="#007BFF",
        activebackground="#0056b3",
        **BUTTON_STYLE
    ).pack(side=tk.LEFT, padx=5)

    # Qidiruv maydoni (markazda)
    center_frame = tk.Frame(search_frame, bg="#f8f9fa")
    center_frame.grid(row=0, column=1, padx=10)

    tk.Label(center_frame, text="🔍 Поиск товара:", font=HEADER_FONT, bg="#f8f9fa").pack(side=tk.LEFT)
    search_entry = tk.Entry(center_frame, textvariable=search_var, font=TEXT_FONT, width=40)
    search_entry.pack(side=tk.LEFT, padx=10)

    # O'ng tomondagi tugmalar
    right_btn_frame = tk.Frame(search_frame, bg="#f8f9fa")
    right_btn_frame.grid(row=0, column=2, sticky="e")

    # Export tugmasi
    tk.Button(
        right_btn_frame,
        text="📥 Export to Excel",
        command=export_to_excel,
        bg="#28a745",
        activebackground="#218838",
        **BUTTON_STYLE
    ).pack(side=tk.RIGHT, padx=5)

    # Asosiy kontent uchun canvas va scrollbar
    canvas_frame = tk.Frame(root, bg="#f8f9fa")
    canvas_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

    canvas = tk.Canvas(canvas_frame, bg="#ffffff")
    scrollbar = tk.Scrollbar(canvas_frame, orient="vertical", command=canvas.yview)
    canvas.configure(yscrollcommand=scrollbar.set)

    scrollable_frame = tk.Frame(canvas, bg="#ffffff")
    canvas_window = canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")

    def on_configure(event):
        canvas.configure(scrollregion=canvas.bbox("all"))
        canvas.itemconfig(canvas_window, width=canvas.winfo_width())

    scrollable_frame.bind("<Configure>", on_configure)
    canvas.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")

    def _on_mousewheel(event):
        canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    canvas.bind_all("<MouseWheel>", _on_mousewheel)

    def load_products(sort_key=None):
        reorder_ids()
        nonlocal images
        global sort_by, sort_reverse

        # Yangilash animatsiyasi
        refresh_btn.config(state=tk.DISABLED, text="Yuklanmoqda...")
        root.update()

        if sort_key:
            if sort_by == sort_key:
                sort_reverse = not sort_reverse
            else:
                sort_by = sort_key
                sort_reverse = False

        # Eski widgetlarni tozalash
        for widget in scrollable_frame.winfo_children():
            widget.destroy()
        images.clear()

        # Grid konfiguratsiyasi
        for col in range(8):
            scrollable_frame.grid_columnconfigure(col, weight=1)

        # Ma'lumotlarni bazadan olish
        data = get_products(search_var.get())

        # Saralash
        if sort_by:
            if sort_by == "id":
                data.sort(key=lambda x: x[0], reverse=sort_reverse)
            elif sort_by == "name":
                data.sort(key=lambda x: x[1], reverse=sort_reverse)
            elif sort_by == "price":
                data.sort(key=lambda x: x[2], reverse=sort_reverse)
            elif sort_by == "total":
                data.sort(key=lambda x: x[3] + x[5], reverse=sort_reverse)

        # Jadval yaratish
        create_table_header(scrollable_frame, load_products)

        for idx, row in enumerate(data):
            create_product_row(scrollable_frame, row, images, refresh_func=load_products, index=idx + 1)

        # Tugmani qayta faollashtirish
        refresh_btn.config(state=tk.NORMAL, text="🔄 Yangilash")

    # Qidiruvni kuzatish
    search_var.trace_add("write", lambda *args: load_products())

    # Dastur boshlanganda birinchi yuklash
    load_products()
    root.mainloop()

if __name__ == "__main__":
    main()
