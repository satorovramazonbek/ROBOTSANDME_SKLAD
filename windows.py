import tkinter as tk
from tkinter import filedialog, messagebox
import shutil
import openpyxl
import pandas as pd
import sqlite3
import os
from openpyxl import load_workbook
from database import (
    add_or_update_product,
    get_product_by_id,
    update_magazine_quantity,
    transfer_sklad_to_magazin
)
BTN_STYLE = {
    "font": ("Segoe UI", 10, "bold"),
    "bg": "#007BFF",
    "fg": "white",
    "activebackground": "#0056b3",
    "activeforeground": "white",
    "bd": 0,
    "relief": "ridge",
    "cursor": "hand2",
    "padx": 10,
    "pady": 5
}

ENTRY_STYLE = {
    "font": ("Segoe UI", 11),
    "bd": 2,
    "relief": "groove",
    "highlightthickness": 1,
    "highlightbackground": "#cccccc"
}
def import_excel_to_db(callback=None):
    # 1. Faylni tanlash oynasini ochish
    file_path = filedialog.askopenfilename(
        title="Excel faylini tanlang",
        filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")]
    )

    if not file_path:
        return  # Fayl tanlanmagan

    try:
        # 2. Excel faylini ochish
        workbook = openpyxl.load_workbook(file_path)
        sheet = workbook.active

        # 3. warehouse bazasiga ulanamiz
        conn = sqlite3.connect("warehouse.db")
        cursor = conn.cursor()

        # 4. Jadval mavjudligini tekshirish
        cursor.execute("""
        SELECT name FROM sqlite_master 
        WHERE type='table' AND name='products'
        """)
        table_exists = cursor.fetchone()

        if not table_exists:
            messagebox.showerror("Xato", "Bazada 'products' jadvali topilmadi!")
            conn.close()
            workbook.close()
            return

        # 5. Exceldan ma'lumotlarni o'qib, bazaga yozish
        added_rows = 0
        for row in sheet.iter_rows(min_row=2, values_only=True):  # 1-qator sarlavha
            if len(row) >= 7:  # Kamida 7 ta maydon bo'lishi kerak (id ni hisobga olmasak)
                try:
                    # Tovar nomi bo'sh bo'lmasligi kerak
                    if not row[1] or str(row[1]).strip() == "":
                        continue

                    # Avval mahsulot bazada bor-yo'qligini tekshiramiz (nomi bo'yicha)
                    cursor.execute("SELECT id FROM products WHERE name=?", (str(row[1]).strip(),))
                    existing_product = cursor.fetchone()

                    if existing_product:
                        # Agar mahsulot bazada bo'lsa, yangilaymiz
                        cursor.execute("""
                        UPDATE products SET
                            name=?,
                            price=?,
                            magazine_quantity=?,
                            magazine_shelf=?,
                            sklad_quantity=?,
                            sklad_shelf=?,
                            image_path=?
                        WHERE id=?
                        """, (
                            str(row[1]).strip(),  # name
                            float(row[2]) if row[2] else 0.0,  # price
                            int(row[3]) if row[3] else 0,  # magazine_quantity
                            str(row[4]).strip() if row[4] else None,  # magazine_shelf
                            int(row[5]) if row[5] else 0,  # sklad_quantity
                            str(row[6]).strip() if row[6] else None,  # sklad_shelf
                            str(row[7]).strip() if len(row) > 7 and row[7] else None,  # image_path
                            existing_product[0]  # id
                        ))
                    else:
                        # Yangi mahsulot qo'shamiz
                        cursor.execute("""
                        INSERT INTO products 
                        (name, price, magazine_quantity, magazine_shelf, sklad_quantity, sklad_shelf, image_path)
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                        """, (
                            str(row[1]).strip(),  # name
                            float(row[2]) if row[2] else 0.0,  # price
                            int(row[3]) if row[3] else 0,  # magazine_quantity
                            str(row[4]).strip() if row[4] else None,  # magazine_shelf
                            int(row[5]) if row[5] else 0,  # sklad_quantity
                            str(row[6]).strip() if row[6] else None,  # sklad_shelf
                            str(row[7]).strip() if len(row) > 7 and row[7] else None  # image_path
                        ))
                    added_rows += 1
                except Exception as e:
                    print(f"Xato: {e} - Qator: {row}")
                    continue

        conn.commit()
        conn.close()
        workbook.close()

        # 6. Xabar bilan foydalanuvchiga xabar berish
        messagebox.showinfo(
            "Muvaffaqiyat",
            f"Ma'lumotlar muvaffaqiyatli import qilindi!\n"
            f"Fayl: {os.path.basename(file_path)}\n"
            f"Qo'shilgan/yangilangan yozuvlar: {added_rows}"
        )

        # 7. Agar callback funksiya berilgan bo'lsa, uni chaqiramiz
        if callback:
            callback()

    except Exception as e:
        messagebox.showerror("Xato", f"Faylni import qilishda xato yuz berdi:\n{str(e)}")
        if 'conn' in locals():
            conn.close()
        if 'workbook' in locals():
            workbook.close()



def open_add_window2(refresh_callback, existing=None):
    top = tk.Toplevel()
    top.title("Изменить товар" if existing else "Добавить товар")
    top.geometry("400x650")
    top.resizable(False, False)
    top.configure(bg="white")

    def label(text):
        return tk.Label(top, text=text, bg="white", font=("Segoe UI", 10, "bold"))

    name_var = tk.StringVar(value=existing[1] if existing else "")
    price_var = tk.StringVar(value=str(existing[2]) if existing else "")
    mag_qty_var = tk.StringVar(value=str(existing[3]) if existing else "")
    mag_shelf_var = tk.StringVar(value=existing[4] if existing else "")
    skl_qty_var = tk.StringVar(value=str(existing[5]) if existing else "")
    skl_shelf_var = tk.StringVar(value=existing[6] if existing else "")
    img_path = [existing[7] if existing else None]

    def choose_image():
        path = filedialog.askopenfilename(filetypes=[("Images", "*.png *.jpg *.jpeg")])
        if path:
            os.makedirs("images", exist_ok=True)
            new_path = os.path.join("images", os.path.basename(path))
            shutil.copy(path, new_path)
            img_path[0] = new_path
            image_label.config(text=os.path.basename(new_path))
            top.lift()
            top.focus_force()

    def import_from_excel():
        file_path = filedialog.askopenfilename(
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")]
        )
        if not file_path:
            return

        try:
            # Чтение Excel файла
            df = pd.read_excel(file_path)

            # Проверка наличия нужных колонок
            required_columns = ['Название', 'Цена', 'Количество_магазин', 'Полка_магазин',
                                'Количество_склад', 'Полка_склад']

            if not all(col in df.columns for col in required_columns):
                messagebox.showerror("Ошибка", "Файл Excel не содержит всех необходимых колонок")
                return

            # Заполняем поля данными из первой строки
            first_row = df.iloc[0]
            name_var.set(first_row['Название'])
            price_var.set(str(first_row['Цена']))
            mag_qty_var.set(str(first_row['Количество_магазин']))
            mag_shelf_var.set(first_row['Полка_магазин'])
            skl_qty_var.set(str(first_row['Количество_склад']))
            skl_shelf_var.set(first_row['Полка_склад'])

            # Если есть путь к изображению
            if 'Изображение' in df.columns and pd.notna(first_row['Изображение']):
                img_path = first_row['Изображение']
                if os.path.exists(img_path):
                    img_path[0] = img_path
                    image_label.config(text=os.path.basename(img_path))

            messagebox.showinfo("Успех", "Данные успешно импортированы из Excel")

        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось прочитать файл Excel: {str(e)}")

    # Поля ввода
    for label_text, var in [
        ("Название товара:", name_var),
        ("Цена (сум):", price_var),
        ("Количество в магазине:", mag_qty_var),
        ("Полка в магазине:", mag_shelf_var),
        ("Количество на складе:", skl_qty_var),
        ("Полка на складе:", skl_shelf_var)
    ]:
        label(label_text).pack(anchor="w", padx=15, pady=(8, 0))
        tk.Entry(top, textvariable=var, **ENTRY_STYLE).pack(fill="x", padx=15)

    # Кнопка выбора изображения
    tk.Button(top, text="📷 Выбрать изображение", command=choose_image, **BTN_STYLE).pack(pady=8)

    # Метка изображения
    image_label = tk.Label(top, text=os.path.basename(img_path[0]) if img_path[0] else "Нет изображения",
                           bg="white", fg="gray")
    image_label.pack()

    def save_product():
        try:
            add_or_update_product(
                existing,
                name_var.get(),
                float(price_var.get()),
                int(mag_qty_var.get()),
                mag_shelf_var.get(),
                int(skl_qty_var.get()),
                skl_shelf_var.get(),
                img_path[0]
            )
            refresh_callback()
            top.destroy()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Неверные данные: {e}")

    # Кнопка сохранения
    tk.Button(top, text="💾 Сохранить", command=save_product,
              font=("Segoe UI", 11, "bold"), bg="#28a745", fg="white",
              activebackground="#218838", padx=12, pady=6).pack(pady=10)



def open_add_window(refresh_callback, existing=None):
    top = tk.Toplevel()
    top.title("Изменить товар" if existing else "Добавить товар")
    top.geometry("400x650")
    top.resizable(False, False)
    top.configure(bg="white")

    def label(text):
        return tk.Label(top, text=text, bg="white", font=("Segoe UI", 10, "bold"))

    name_var = tk.StringVar(value=existing[1] if existing else "")
    price_var = tk.StringVar(value=str(existing[2]) if existing else "")
    mag_qty_var = tk.StringVar(value=str(existing[3]) if existing else "")
    mag_shelf_var = tk.StringVar(value=existing[4] if existing else "")
    skl_qty_var = tk.StringVar(value=str(existing[5]) if existing else "")
    skl_shelf_var = tk.StringVar(value=existing[6] if existing else "")
    img_path = [existing[7] if existing else None]

    def choose_image():
        path = filedialog.askopenfilename(filetypes=[("Images", "*.png *.jpg *.jpeg")])
        if path:
            os.makedirs("images", exist_ok=True)
            new_path = os.path.join("images", os.path.basename(path))
            shutil.copy(path, new_path)
            img_path[0] = new_path
            image_label.config(text=os.path.basename(new_path))
            top.lift()
            top.focus_force()

    def import_from_excel():
        file_path = filedialog.askopenfilename(
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")]
        )
        if not file_path:
            return

        try:
            # Чтение Excel файла
            df = pd.read_excel(file_path)

            # Проверка наличия нужных колонок
            required_columns = ['Название', 'Цена', 'Количество_магазин', 'Полка_магазин',
                                'Количество_склад', 'Полка_склад']

            if not all(col in df.columns for col in required_columns):
                messagebox.showerror("Ошибка", "Файл Excel не содержит всех необходимых колонок")
                return

            # Заполняем поля данными из первой строки
            first_row = df.iloc[0]
            name_var.set(first_row['Название'])
            price_var.set(str(first_row['Цена']))
            mag_qty_var.set(str(first_row['Количество_магазин']))
            mag_shelf_var.set(first_row['Полка_магазин'])
            skl_qty_var.set(str(first_row['Количество_склад']))
            skl_shelf_var.set(first_row['Полка_склад'])

            # Если есть путь к изображению
            if 'Изображение' in df.columns and pd.notna(first_row['Изображение']):
                img_path = first_row['Изображение']
                if os.path.exists(img_path):
                    img_path[0] = img_path
                    image_label.config(text=os.path.basename(img_path))

            messagebox.showinfo("Успех", "Данные успешно импортированы из Excel")

        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось прочитать файл Excel: {str(e)}")

    # Поля ввода
    for label_text, var in [
        ("Название товара:", name_var),
        ("Цена (сум):", price_var),
        ("Количество в магазине:", mag_qty_var),
        ("Полка в магазине:", mag_shelf_var),
        ("Количество на складе:", skl_qty_var),
        ("Полка на складе:", skl_shelf_var)
    ]:
        label(label_text).pack(anchor="w", padx=15, pady=(8, 0))
        tk.Entry(top, textvariable=var, **ENTRY_STYLE).pack(fill="x", padx=15)

    # Кнопка выбора изображения
    tk.Button(top, text="📷 Выбрать изображение", command=choose_image, **BTN_STYLE).pack(pady=8)

    # Метка изображения
    image_label = tk.Label(top, text=os.path.basename(img_path[0]) if img_path[0] else "Нет изображения",
                           bg="white", fg="gray")
    image_label.pack()

    def save_product():
        try:
            add_or_update_product(
                existing,
                name_var.get(),
                float(price_var.get()),
                int(mag_qty_var.get()),
                mag_shelf_var.get(),
                int(skl_qty_var.get()),
                skl_shelf_var.get(),
                img_path[0]
            )
            refresh_callback()
            top.destroy()
        except Exception as e:
            messagebox.showerror("Ошибка", f"Неверные данные: {e}")

    # Кнопка сохранения
    tk.Button(top, text="💾 Сохранить", command=save_product,
              font=("Segoe UI", 11, "bold"), bg="#28a745", fg="white",
              activebackground="#218838", padx=12, pady=6).pack(pady=10)
    tk.Button(
        top,
        text="📥 Exceldan Import",
        command=import_excel_to_db,
        font=("Segoe UI", 11, "bold"),
        bg="#6c757d",
        fg="white",
        activebackground="#5a6268",
        padx=12,
        pady=6
    ).pack(pady=(0, 20))



def open_quantity_window(product_id, current_quantity, refresh_callback):
    top = tk.Toplevel()
    top.title("Удалить с магазина")
    top.geometry("350x180")  # Увеличил размер окна для кнопки
    top.resizable(False, False)
    top.configure(bg="white")

    qty_var = tk.IntVar(value=1)

    # Основной фрейм для центрирования содержимого
    main_frame = tk.Frame(top, bg="white")
    main_frame.pack(expand=True, fill="both", padx=20, pady=15)

    tk.Label(main_frame, text="Сколько удалить?", bg="white", font=("Segoe UI", 11)).pack(pady=(0, 10))

    # Фрейм для элементов управления количеством
    control_frame = tk.Frame(main_frame, bg="white")
    control_frame.pack(pady=5)

    # Кнопка уменьшения
    tk.Button(control_frame, text="-", width=3, command=lambda: qty_var.set(max(qty_var.get() - 1, 1)),
              font=("Segoe UI", 10), bg="#e0e0e0", relief="flat").pack(side=tk.LEFT)

    # Поле ввода количества
    qty_entry = tk.Entry(control_frame, textvariable=qty_var, width=8, font=("Segoe UI", 12),
                         justify="center", bd=2, relief="groove")
    qty_entry.pack(side=tk.LEFT, padx=5)

    # Кнопка увеличения
    tk.Button(control_frame, text="+", width=3, command=lambda: qty_var.set(min(qty_var.get() + 1, current_quantity)),
              font=("Segoe UI", 10), bg="#e0e0e0", relief="flat").pack(side=tk.LEFT)

    # Метка с доступным количеством
    tk.Label(main_frame, text=f"Доступно: {current_quantity} шт.", bg="white", font=("Segoe UI", 9), fg="#6c757d").pack(
        pady=(5, 0))

    # Фрейм для кнопок
    button_frame = tk.Frame(main_frame, bg="white")
    button_frame.pack(pady=(15, 0))

    # Кнопка отмены
    tk.Button(button_frame, text="❌ Отмена", command=top.destroy,
              font=("Segoe UI", 10), bg="#dc3545", fg="white",
              activebackground="#c82333", padx=12).pack(side=tk.LEFT, padx=5)

    # Кнопка сохранения
    def save_changes():
        try:
            value = qty_var.get()
            if value <= 0:
                messagebox.showerror("Ошибка", "Количество должно быть больше 0")
                return
            if value > current_quantity:
                messagebox.showerror("Ошибка", "Недостаточно товара")
                return

            update_magazine_quantity(product_id, current_quantity - value)
            refresh_callback()
            top.destroy()
            messagebox.showinfo("Успешно", f"Удалено {value} шт. товара")

        except Exception as e:
            messagebox.showerror("Ошибка", f"Ошибка при сохранении: {str(e)}")

    tk.Button(button_frame, text="💾 Сохранить", command=save_changes,
              font=("Segoe UI", 10, "bold"), bg="#28a745", fg="white",
              activebackground="#218838", padx=12).pack(side=tk.LEFT, padx=5)

    # Валидация ввода
    def validate_input(new_val):
        if not new_val:
            return True
        try:
            value = int(new_val)
            return 1 <= value <= current_quantity
        except ValueError:
            return False

    vcmd = (top.register(validate_input), '%P')
    qty_entry.config(validate="key", validatecommand=vcmd)

    # Установка фокуса на поле ввода
    qty_entry.focus_set()
def open_transfer_window(product_id, refresh_callback):
    product = get_product_by_id(product_id)
    if not product:
        messagebox.showerror("Ошибка", "Товар не найден")
        return

    name = product[1]
    mag_qty = product[3]
    skl_qty = product[5]

    top = tk.Toplevel()
    top.title(f"Переместить товар: {name}")
    top.geometry("420x300")
    top.resizable(False, False)
    top.configure(bg="white")

    qty_var = tk.IntVar(value=1)
    direction = tk.StringVar(value="sklad_to_mag")

    def get_max_qty():
        return skl_qty if direction.get() == "sklad_to_mag" else mag_qty

    def validate_input(new_value):
        if not new_value:  # Пустая строка
            return True
        try:
            value = int(new_value)
            if 1 <= value <= get_max_qty():
                return True
            return False
        except ValueError:
            return False

    def update_display(*args):
        max_val = get_max_qty()
        try:
            val = int(qty_var.get())
            if val > max_val:
                qty_var.set(max_val)
            elif val < 1:
                qty_var.set(1)
        except (ValueError, tk.TclError):
            qty_var.set(1)

    def increase():
        try:
            current = int(qty_var.get())
            qty_var.set(min(current + 1, get_max_qty()))
        except (ValueError, tk.TclError):
            qty_var.set(1)

    def decrease():
        try:
            current = int(qty_var.get())
            qty_var.set(max(current - 1, 1))
        except (ValueError, tk.TclError):
            qty_var.set(1)

    # Следим за изменениями направления и переменной количества
    direction.trace_add('write', lambda *args: update_display())
    qty_var.trace_add('write', update_display)

    tk.Label(top, text=f"Товар: {name}", bg="white", font=("Segoe UI", 13, "bold")).pack(pady=12)

    dir_frame = tk.Frame(top, bg="white")
    dir_frame.pack(pady=5)
    tk.Label(dir_frame, text="Направление:", bg="white", font=("Segoe UI", 10)).pack(side=tk.LEFT)
    tk.Radiobutton(dir_frame, text="Со склада в магазин", variable=direction, value="sklad_to_mag", bg="white",
                   command=update_display).pack(side=tk.LEFT)
    tk.Radiobutton(dir_frame, text="Из магазина в склад", variable=direction, value="mag_to_sklad", bg="white",
                   command=update_display).pack(side=tk.LEFT)

    qty_frame = tk.Frame(top, bg="white")
    qty_frame.pack(pady=10)

    tk.Button(qty_frame, text="-", width=3, height=1, command=decrease, font=("Segoe UI", 10), bg="#e0e0e0",
              relief="flat").grid(row=0, column=0)

    # Заменяем Label на Entry для ручного ввода
    validate_cmd = (top.register(validate_input), '%P')
    qty_entry = tk.Entry(qty_frame, textvariable=qty_var, width=5, font=("Segoe UI", 12), justify="center",
                         validate="key", validatecommand=validate_cmd)
    qty_entry.grid(row=0, column=1, padx=5)

    tk.Button(qty_frame, text="+", width=3, height=1, command=increase, font=("Segoe UI", 10), bg="#e0e0e0",
              relief="flat").grid(row=0, column=2)

    def confirm_transfer():
        try:
            qty = int(qty_var.get())
        except (ValueError, tk.TclError):
            messagebox.showerror("Ошибка", "Введите корректное количество")
            return

        if (direction.get() == "sklad_to_mag" and qty > skl_qty) or (
                direction.get() == "mag_to_sklad" and qty > mag_qty):
            messagebox.showerror("Ошибка", "Недостаточно товара")
            return
        if not messagebox.askyesno("Подтверждение", f"Переместить {qty} шт?"):
            return
        success = transfer_sklad_to_magazin(product_id, qty if direction.get() == "sklad_to_mag" else -qty)
        if success:
            messagebox.showinfo("Успешно", "Перемещение завершено")
            refresh_callback()
            top.destroy()
        else:
            messagebox.showerror("Ошибка", "Перемещение не удалось")

    tk.Button(top, text="✅ Переместить", font=("Segoe UI", 11, "bold"), bg="#17a2b8", fg="white",
              activebackground="#138496", command=confirm_transfer).pack(pady=15)
