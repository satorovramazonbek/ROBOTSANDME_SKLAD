import sqlite3
import os

DB_NAME = "warehouse.db"
IMAGE_DIR = "images"


def init_db():
    """Bazani yaratish va jadvallarni ishlatish"""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS products (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE,
            price REAL NOT NULL,
            magazine_quantity INTEGER NOT NULL,
            magazine_shelf TEXT,
            sklad_quantity INTEGER NOT NULL,
            sklad_shelf TEXT,
            image_path TEXT
        )
    """)

    conn.commit()
    conn.close()


def find_gap_ids():
    """Bazadagi bo'sh ID larni topish"""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()

    cursor.execute("SELECT id FROM products ORDER BY id")
    ids = [row[0] for row in cursor.fetchall()]

    gaps = []
    expected_id = 1
    for id in ids:
        if id > expected_id:
            gaps.extend(range(expected_id, id))
        expected_id = id + 1

    conn.close()
    return gaps


def get_next_available_id():
    """Keyingi mavjud bo'sh ID ni qaytaradi"""
    gaps = find_gap_ids()
    return gaps[0] if gaps else None


def check_product_exists(name, exclude_id=None):
    """Tovar nomi bazada borligini tekshiradi"""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()

    query = "SELECT id FROM products WHERE name = ?"
    params = (name,)

    if exclude_id:
        query += " AND id != ?"
        params = (name, exclude_id)

    cursor.execute(query, params)
    exists = cursor.fetchone() is not None
    conn.close()
    return exists


def add_or_update_product(existing_id, name, price, mag_qty, mag_shelf, skl_qty, skl_shelf, image_path):
    """Tovar qo'shish yoki yangilash"""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()

    try:
        # Nom takrorlanishini tekshirish
        if existing_id is None and check_product_exists(name):
            raise ValueError("Товар с таким названием уже существует")
        if existing_id and check_product_exists(name, exclude_id=existing_id):
            raise ValueError("Товар с таким названием уже существует")

        if existing_id:
            # Yangilash
            cursor.execute("""
                UPDATE products 
                SET name=?, price=?, magazine_quantity=?, magazine_shelf=?,
                    sklad_quantity=?, sklad_shelf=?, image_path=?
                WHERE id=?
            """, (name, price, mag_qty, mag_shelf, skl_qty, skl_shelf, image_path, existing_id))
        else:
            # Yangi qo'shish - avval bo'sh ID larni to'ldiramiz
            next_id = get_next_available_id()
            if next_id:
                # Bo'sh ID bor, undan foydalanamiz
                cursor.execute("""
                    INSERT INTO products 
                    (id, name, price, magazine_quantity, magazine_shelf, sklad_quantity, sklad_shelf, image_path)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """, (next_id, name, price, mag_qty, mag_shelf, skl_qty, skl_shelf, image_path))
            else:
                # Yangi ID yaratamiz
                cursor.execute("""
                    INSERT INTO products 
                    (name, price, magazine_quantity, magazine_shelf, sklad_quantity, sklad_shelf, image_path)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                """, (name, price, mag_qty, mag_shelf, skl_qty, skl_shelf, image_path))

        conn.commit()
        return True
    except sqlite3.IntegrityError as e:
        conn.rollback()
        raise ValueError("Товар с таким названием уже существует")
    except Exception as e:
        conn.rollback()
        raise e
    finally:
        conn.close()


def get_products(search=""):
    """Barcha tovarlarni olish"""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()

    if search:
        cursor.execute("SELECT * FROM products WHERE name LIKE ? ORDER BY id", ('%' + search + '%',))
    else:
        cursor.execute("SELECT * FROM products ORDER BY id")

    rows = cursor.fetchall()
    conn.close()
    return rows


def get_product_name(product_id):
    """Tovar nomini olish"""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT name FROM products WHERE id=?", (product_id,))
    row = cursor.fetchone()
    conn.close()
    return row[0] if row else ""


def update_magazine_quantity(product_id, new_quantity):
    """Do'kondagi miqdorni yangilash"""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("UPDATE products SET magazine_quantity=? WHERE id=?", (new_quantity, product_id))
    conn.commit()
    conn.close()


def update_sklad_quantity(product_id, new_quantity):
    """Omvordagi miqdorni yangilash"""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("UPDATE products SET sklad_quantity=? WHERE id=?", (new_quantity, product_id))
    conn.commit()
    conn.close()


def get_product_by_id(product_id):
    """Tovar ma'lumotlarini ID bo'yicha olish"""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM products WHERE id=?", (product_id,))
    row = cursor.fetchone()
    conn.close()
    return row


def transfer_sklad_to_magazin(product_id, quantity):
    """Tovarni omvordan do'konga o'tkazish"""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()

    try:
        cursor.execute("SELECT magazine_quantity, sklad_quantity FROM products WHERE id=?", (product_id,))
        row = cursor.fetchone()

        if not row:
            return False, "Товар не найден"

        magazine_qty, sklad_qty = row

        if quantity > 0:  # Omvordan do'konga
            if sklad_qty < quantity:
                return False, "Недостаточно товара на складе"
            new_mag_qty = magazine_qty + quantity
            new_skl_qty = sklad_qty - quantity
        else:  # Do'kondan omvorga
            if magazine_qty < abs(quantity):
                return False, "Недостаточно товара в магазине"
            new_mag_qty = magazine_qty + quantity  # quantity manfiy
            new_skl_qty = sklad_qty - quantity  # quantity manfiy

        cursor.execute("""
            UPDATE products 
            SET magazine_quantity=?, sklad_quantity=? 
            WHERE id=?
        """, (new_mag_qty, new_skl_qty, product_id))

        conn.commit()
        return True, "Товар успешно перенесен"
    except Exception as e:
        conn.rollback()
        return False, f"Ошибка при переносе: {str(e)}"
    finally:
        conn.close()


def delete_product(product_id):
    """Tovarni o'chirish"""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("DELETE FROM products WHERE id=?", (product_id,))
    conn.commit()
    conn.close()


def reorder_ids():
    """ID larni qayta tartiblash (1, 2, 3...)"""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()

    try:
        # Barcha tovarlarni vaqtinchalik jadvalga ko'chiramiz
        cursor.execute("CREATE TABLE temp_products AS SELECT * FROM products ORDER BY id")
        cursor.execute("DROP TABLE products")
        cursor.execute("""
            CREATE TABLE products (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL UNIQUE,
                price REAL NOT NULL,
                magazine_quantity INTEGER NOT NULL,
                magazine_shelf TEXT,
                sklad_quantity INTEGER NOT NULL,
                sklad_shelf TEXT,
                image_path TEXT
            )
        """)
        cursor.execute("""
            INSERT INTO products (name, price, magazine_quantity, magazine_shelf, 
                               sklad_quantity, sklad_shelf, image_path)
            SELECT name, price, magazine_quantity, magazine_shelf, 
                   sklad_quantity, sklad_shelf, image_path 
            FROM temp_products
        """)
        cursor.execute("DROP TABLE temp_products")
        conn.commit()
    except Exception as e:
        conn.rollback()
        raise e
    finally:
        conn.close()


def renumber_ids_fast():
    """Tezkor ID qayta tartiblash"""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()

    try:
        # 1. Yangi ID larni hisoblash uchun ro'yxat yaratamiz
        cursor.execute("SELECT id FROM products ORDER BY id")
        old_ids = [row[0] for row in cursor.fetchall()]

        # 2. Har bir eski ID uchun yangi ID ni belgilaymiz
        id_mapping = {old_id: new_id for new_id, old_id in enumerate(old_ids, 1)}

        # 3. Barcha referensiyalarni yangilaymiz
        # (agar boshqa jadvallarda referensiyalar bo'lsa, ularni ham yangilash kerak)

        # 4. Vaqtinchalik jadval yaratamiz
        cursor.execute("CREATE TABLE temp_products AS SELECT * FROM products ORDER BY id")
        cursor.execute("DROP TABLE products")

        # 5. Yangi jadvalni yaratamiz
        cursor.execute("""
            CREATE TABLE products (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL UNIQUE,
                price REAL NOT NULL,
                magazine_quantity INTEGER NOT NULL,
                magazine_shelf TEXT,
                sklad_quantity INTEGER NOT NULL,
                sklad_shelf TEXT,
                image_path TEXT,
                is_deleted BOOLEAN DEFAULT 0
            )
        """)

        # 6. Ma'lumotlarni yangi ID lar bilan qayta joylashtiramiz
        cursor.execute("SELECT * FROM temp_products ORDER BY id")
        rows = cursor.fetchall()

        for row in rows:
            new_id = id_mapping[row[0]]
            cursor.execute("""
                INSERT INTO products (id, name, price, magazine_quantity, magazine_shelf, 
                                   sklad_quantity, sklad_shelf, image_path, is_deleted)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (new_id, row[1], row[2], row[3], row[4], row[5], row[6], row[7], row[8]))

        # 7. Tozalash
        cursor.execute("DROP TABLE temp_products")
        cursor.execute("UPDATE sqlite_sequence SET seq = ? WHERE name = 'products'", (len(id_mapping),))

        conn.commit()
        print(f"{len(id_mapping)} ta yozuv ID lari qayta tartiblandi!")
        return True
    except Exception as e:
        conn.rollback()
        print(f"Xatolik yuz berdi: {str(e)}")
        return False
    finally:
        conn.close()
# Dastur birinchi marta ishga tushganda bazani yaratish
if __name__ == "__main__":
    init_db()
    print(f"Baza fayli muvaffaqiyatli yaratildi: {DB_NAME}")