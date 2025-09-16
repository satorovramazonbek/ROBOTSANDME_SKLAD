import openpyxl
import sqlite3


def excel_to_sqlite(excel_file, db_file, table_name):
    """
    Excel fayldan ma'lumotlarni o'qib, SQLite bazasiga saqlaydi.

    Parametrlar:
        excel_file (str): Excel fayl nomi
        db_file (str): SQLite bazasi fayl nomi
        table_name (str): Bazadagi jadval nomi
    """

    # Excel faylni ochamiz
    try:
        workbook = openpyxl.load_workbook(excel_file)
        sheet = workbook.active
    except Exception as e:
        print(f"Excel faylni ochishda xatolik: {e}")
        return

    # SQLite bazasiga ulanamiz
    conn = None
    try:
        conn = sqlite3.connect(db_file)
        cursor = conn.cursor()

        # Avvalgi ma'lumotlarni tozalash
        cursor.execute(f"DROP TABLE IF EXISTS {table_name}")
        conn.commit()

        # Yangi jadval yaratamiz (id avtomatik o'sadi)
        cursor.execute(f"""
        CREATE TABLE {table_name} (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            price TEXT NOT NULL,
            magazine_quantity TEXT NOT NULL,
            magazine_shelf TEXT NOT NULL,
            sklad_quantity TEXT NOT NULL,
            sklad_shelf TEXT NOT NULL,
            image_path TEXT
        )
        """)
        conn.commit()

        # Exceldan ma'lumotlarni o'qib, bazaga yozamiz
        added_rows = 0
        for row_num, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
            # Qatorni tekshirish (kamida 7 ta ustun va kerakli maydonlar bo'sh bo'lmasligi)
            if len(row) >= 7 and all(row[1:7]):
                try:
                    # Ma'lumotlarni tozalash
                    data = (
                        str(row[1]).strip(),  # name
                        str(row[2]).strip(),  # price
                        str(row[3]).strip(),  # magazine_quantity
                        str(row[4]).strip(),  # magazine_shelf
                        str(row[5]).strip(),  # sklad_quantity
                        str(row[6]).strip(),  # sklad_shelf
                        str(row[7]).strip() if len(row) > 7 and row[7] else None  # image_path
                    )

                    cursor.execute(f"""
                    INSERT INTO {table_name} 
                    (name, price, magazine_quantity, magazine_shelf, sklad_quantity, sklad_shelf, image_path)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    """, data)
                    added_rows += 1
                except Exception as e:
                    print(f"Qator {row_num} ni qo'shishda xatolik: {e}")
                    continue

        conn.commit()
        print(f"Ma'lumotlar muvaffaqiyatli import qilindi! {added_rows} qator qo'shildi.")

        # Bazadagi ma'lumotlarni tekshirish
        cursor.execute(f"SELECT COUNT(*) FROM {table_name}")
        count = cursor.fetchone()[0]
        print(f"Bazada jami {count} ta yozuv mavjud.")

    except Exception as e:
        print(f"SQLite bazasida xatolik: {e}")
    finally:
        if conn:
            conn.close()

    # Excel faylni yopamiz
    workbook.close()


# Foydalanish misoli
if __name__ == "__main__":
    excel_file = "1234567.xlsx"  # Excel fayl nomi
    db_file = "database.db"  # SQLite bazasi nomi
    table_name = "products"  # Jadval nomi

    excel_to_sqlite(excel_file, db_file, table_name)