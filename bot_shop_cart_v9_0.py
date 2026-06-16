import sqlite3
import os
from openpyxl import Workbook, load_workbook
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import Application, CommandHandler, CallbackQueryHandler, ContextTypes
from telegram.ext import MessageHandler, filters
from datetime import datetime
import shutil

TOKEN = "8849847673:AAEzsqgAd48a4PMno7rX-Gg3AHmlmw9_WiU"
ADMIN_ID = 8623490412
DB_FILE = "shop.db"

print("DB =", os.path.abspath(DB_FILE))

IMAGES_DIR = r"C:\Users\User\CSC_shop\images"

carts = {}
user_states = {}
admin_states = {}
edit_states = {}
edit_name_states = {}
edit_photo_states = {}
edit_category_states = {}
edit_stock_states = {}
excel_import_states = {}
restore_states = {}
order_search_states = {}
product_edit_menu = {}

def get_connection():
    conn = sqlite3.connect(DB_FILE)
    conn.row_factory = sqlite3.Row
    return conn

def init_orders_db():

    conn = get_connection()

    conn.execute("""
    CREATE TABLE IF NOT EXISTS orders (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER,
        username TEXT,
        total INTEGER,
        created_at TEXT,
        status TEXT DEFAULT '🆕 Нове'
    )
    """)

    conn.execute("""
    CREATE TABLE IF NOT EXISTS order_items (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        order_id INTEGER,
        product_name TEXT,
        qty INTEGER,
        price INTEGER
    )
    """)

    conn.execute("""
    CREATE TABLE IF NOT EXISTS favorites (
        user_id INTEGER,
        product_id INTEGER,
        UNIQUE(user_id, product_id)
    )
    """)

    conn.execute("""
    CREATE TABLE IF NOT EXISTS customers (
        user_id INTEGER PRIMARY KEY,
        full_name TEXT,
        phone TEXT,
        city TEXT,
        post_office TEXT
    )
    """)

    try:
        conn.execute(
            "ALTER TABLE orders ADD COLUMN status TEXT DEFAULT '🆕 Нове'"
        )
    except:
        pass

    try:
        conn.execute(
            """
            ALTER TABLE products
            ADD COLUMN stock INTEGER DEFAULT 100
            """
        )
    except:
        pass

    conn.commit()
    conn.close()

def get_categories():
    conn = get_connection()
    rows = conn.execute("SELECT DISTINCT category FROM products ORDER BY category").fetchall()
    conn.close()
    return [r["category"] for r in rows]

def get_subcategories(category):
    conn = get_connection()
    rows = conn.execute(
        "SELECT DISTINCT subcategory FROM products WHERE category=? ORDER BY subcategory",
        (category,)
    ).fetchall()
    conn.close()
    return [r["subcategory"] for r in rows]

def get_products(category, subcategory):
    conn = get_connection()
    rows = conn.execute(
        "SELECT * FROM products WHERE category=? AND subcategory=? ORDER BY name",
        (category, subcategory)
    ).fetchall()
    conn.close()
    return rows

def get_product(product_id):
    conn = get_connection()
    row = conn.execute("SELECT * FROM products WHERE id=?", (product_id,)).fetchone()
    conn.close()
    return row

def add_product_to_db(
    name,
    price,
    category,
    subcategory
):

    conn = get_connection()

    conn.execute(
        """
        INSERT INTO products
        (
            name,
            price,
            category,
            subcategory,
            image,
            stock
        )
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        (
            name,
            price,
            category,
            subcategory,
            "",
            100
        )
    )

    conn.commit()
    conn.close()

def add_product_with_image(
    name,
    price,
    category,
    subcategory,
    image
):

    conn = get_connection()

    conn.execute(
        """
        INSERT INTO products
        (
            category,
            subcategory,
            name,
            price,
            image,
            stock
        )
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        (
            category,
            subcategory,
            name,
            price,
            image,
            100
        )
    )

    conn.commit()
    conn.close()

def delete_product_from_db(product_id):

    conn = get_connection()

    conn.execute(
        "DELETE FROM products WHERE id=?",
        (product_id,)
    )

    conn.commit()
    conn.close()

def update_product_price(
    product_id,
    new_price
):

    conn = get_connection()

    conn.execute(
        """
        UPDATE products
        SET price=?
        WHERE id=?
        """,
        (
            new_price,
            product_id
        )
    )

    conn.commit()
    conn.close()

def update_product_stock(
    product_id,
    stock
):

    conn = get_connection()

    conn.execute(
        """
        UPDATE products
        SET stock=?
        WHERE id=?
        """,
        (
            stock,
            product_id
        )
    )

    conn.commit()
    conn.close()

def update_product_name(
    product_id,
    new_name
):

    conn = get_connection()

    conn.execute(
        """
        UPDATE products
        SET name=?
        WHERE id=?
        """,
        (
            new_name,
            product_id
        )
    )

    conn.commit()
    conn.close()

def update_product_image(
    product_id,
    image_name
):

    conn = get_connection()

    conn.execute(
        """
        UPDATE products
        SET image=?
        WHERE id=?
        """,
        (
            image_name,
            product_id
        )
    )

    conn.commit()
    conn.close()

def update_product_category(
    product_id,
    category,
    subcategory
):

    conn = get_connection()

    conn.execute(
        """
        UPDATE products
        SET category=?,
            subcategory=?
        WHERE id=?
        """,
        (
            category,
            subcategory,
            product_id
        )
    )

    conn.commit()
    conn.close()

def import_products_from_excel(filepath):

    wb = load_workbook(filepath)

    ws = wb.active

    added = 0
    updated = 0

    conn = get_connection()

    for row in ws.iter_rows(
        min_row=2,
        values_only=True
    ):

        product_id = row[0]
        category = row[1]
        subcategory = row[2]
        name = row[3]
        price = row[4]
        stock = 100

        if len(row) > 6 and row[6]:
            stock = row[6]

        image = ""

        if len(row) > 5 and row[5]:
            image = row[5]

        if not name:
            continue

        existing = None

        if product_id:

            existing = conn.execute(
                """
                SELECT id
                FROM products
                WHERE id=?
                """,
                (product_id,)
            ).fetchone()

        if existing:

            conn.execute(
                """
                UPDATE products
                SET
                    category=?,
                    subcategory=?,
                    name=?,
                    price=?,
                    image=?,
                    stock=?
                WHERE id=?
                """,
                (
                    category,
                    subcategory,
                    name,
                    price,
                    image,
                    stock,
                    product_id
                )
            )

            updated += 1

        else:

            conn.execute(
                """
                INSERT INTO products
                (
                    category,
                    subcategory,
                    name,
                    price,
                    image,
                    stock
                )
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (
                    category,
                    subcategory,
                    name,
                    price,
                    image,
                    stock
                )
            )

            added += 1

    conn.commit()
    conn.close()

    return added, updated

def add_favorite(user_id, product_id):

    conn = get_connection()

    conn.execute(
        """
        INSERT OR IGNORE INTO favorites
        (user_id, product_id)
        VALUES (?, ?)
        """,
        (user_id, product_id)
    )

    conn.commit()
    conn.close()


def get_favorites(user_id):

    conn = get_connection()

    cursor = conn.cursor()

    cursor.execute(
        """
        SELECT product_id
        FROM favorites
        WHERE user_id = ?
        """,
        (user_id,)
    )

    rows = cursor.fetchall()

    conn.close()

    return rows

def save_customer(
    user_id,
    full_name,
    phone,
    city,
    post_office
):

    conn = get_connection()

    conn.execute(
        """
        INSERT OR REPLACE INTO customers
        (
            user_id,
            full_name,
            phone,
            city,
            post_office
        )
        VALUES (?, ?, ?, ?, ?)
        """,
        (
            user_id,
            full_name,
            phone,
            city,
            post_office
        )
    )

    conn.commit()
    conn.close()


def get_customer(user_id):

    conn = get_connection()

    row = conn.execute(
        """
        SELECT *
        FROM customers
        WHERE user_id=?
        """,
        (user_id,)
    ).fetchone()

    conn.close()

    return row

def remove_favorite(user_id, product_id):

    conn = get_connection()

    conn.execute(
        """
        DELETE FROM favorites
        WHERE user_id=? AND product_id=?
        """,
        (user_id, product_id)
    )

    conn.commit()
    conn.close()

def search_products(search_text):

    conn = get_connection()

    cursor = conn.cursor()

    cursor.execute(
        """
        SELECT *
        FROM products
        ORDER BY name
        """
    )

    rows = cursor.fetchall()

    conn.close()

    search = search_text.lower()

    result = []

    for row in rows:

        name = row["name"].lower()
        category = row["category"].lower()
        subcategory = row["subcategory"].lower()

        if (
            search in name
            or search in category
            or search in subcategory
        ):
            result.append(row)

    return result

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    kb = [
        [InlineKeyboardButton("🛍 Каталог", callback_data="catalog")],
        [InlineKeyboardButton("❤️ Обране", callback_data="favorites")],
        [InlineKeyboardButton("🛒 Кошик", callback_data="basket")],
        [InlineKeyboardButton("👤 Кабінет", callback_data="profile")]
    ]
    await update.message.reply_text("CSC Shop V8.6 Audited+", reply_markup=InlineKeyboardMarkup(kb))

async def show_basket(query, user_id):
    basket = carts.get(user_id, {})

    if not basket:
        await query.message.reply_text("🛒 Кошик порожній")
        return

    text = "🛒 КОШИК\n\n"
    total = 0
    kb = []

    for pid, qty in basket.items():
        p = get_product(pid)

        if not p:
            continue

        subtotal = int(p["price"]) * qty
        total += subtotal

        text += f"📦 {p['name']} x{qty} = {subtotal} грн\n"

        kb.append([
            InlineKeyboardButton("➕", callback_data=f"plus:{pid}"),
            InlineKeyboardButton("➖", callback_data=f"minus:{pid}")
        ])

    text += f"\n💰 Разом: {total} грн"

    kb.append([InlineKeyboardButton("✅ Оформити", callback_data="confirm_order")])
    kb.append([InlineKeyboardButton("🧹 Очистити кошик", callback_data="clear_basket")])
    kb.append([InlineKeyboardButton("🏠 Каталог", callback_data="catalog")])

    await query.message.reply_text(text, reply_markup=InlineKeyboardMarkup(kb))

async def buttons(update: Update, context: ContextTypes.DEFAULT_TYPE):

    query = update.callback_query
    await query.answer()

    data = query.data
    user_id = query.from_user.id

    if data == "catalog":

        kb = [[InlineKeyboardButton(c, callback_data=f"cat:{c}")] for c in get_categories()]
        kb.append([InlineKeyboardButton("🛒 Кошик", callback_data="basket")])

        await query.message.reply_text("Категорії", reply_markup=InlineKeyboardMarkup(kb))

    elif data.startswith("cat:"):

        category = data.split(":", 1)[1]

        kb = [[InlineKeyboardButton(s, callback_data=f"sub:{category}:{s}")] for s in get_subcategories(category)]
        kb.append([InlineKeyboardButton("🏠 Каталог", callback_data="catalog")])

        await query.message.reply_text(category, reply_markup=InlineKeyboardMarkup(kb))

    elif data.startswith("sub:"):

        _, category, sub = data.split(":", 2)

        kb = [[InlineKeyboardButton(p["name"], callback_data=f"product:{p['id']}")] for p in get_products(category, sub)]
        kb.append([InlineKeyboardButton("⬅️ Назад", callback_data=f"cat:{category}")])

        await query.message.reply_text(sub, reply_markup=InlineKeyboardMarkup(kb))

    elif data.startswith("product:"):

        pid = int(data.split(":")[1])
        p = get_product(pid)

        if not p:
            return

        kb = [
            [InlineKeyboardButton("🛒 Додати в кошик", callback_data=f"cart:{pid}")],
            [InlineKeyboardButton("⚡ Купити зараз", callback_data=f"buy_now:{pid}")],
            [InlineKeyboardButton("❤️ В обране", callback_data=f"fav:{pid}")],
            [InlineKeyboardButton("🛍 Кошик", callback_data="basket")],
            [InlineKeyboardButton("⬅️ Назад", callback_data=f"sub:{p['category']}:{p['subcategory']}")],
            [InlineKeyboardButton("🏠 Каталог", callback_data="catalog")]
        ]

        img = os.path.join(IMAGES_DIR, p["image"]) if p["image"] else ""

        if img and os.path.exists(img):

            with open(img, "rb") as photo:
                await context.bot.send_photo(
                    chat_id=query.message.chat.id,
                    photo=photo,
                    caption=(f"📦 {p['name']}\n💰 {p['price']} грн\n📦 Залишок: {p['stock']} шт"),
                    reply_markup=InlineKeyboardMarkup(kb)
                )
        else:
            await query.message.reply_text(
                f"📦 {p['name']}\n"
                f"💰 {p['price']} грн\n"
                f"📦 Залишок: {p['stock']} шт",
                reply_markup=InlineKeyboardMarkup(kb)
            )

    elif data.startswith("buy_now:"):

        pid = int(data.split(":")[1])

        p = get_product(pid)

        if not p:

            await query.message.reply_text(
                "❌ Товар не знайдено"
            )

            return

        if p["stock"] <= 0:

            await query.message.reply_text(
                "❌ Товар відсутній"
            )

            return

        customer = get_customer(user_id)

        if customer:

            txt = (
                
                f"👤 {customer['full_name']}\n"
                f"📱 {customer['phone']}\n"
                f"🏙 {customer['city']}\n"
                f"📦 {customer['post_office']}\n\n"
                f"{p['name']} x1\n\n"
                f"💰 {p['price']} грн"
            )

        else:

            txt = (
                
                f"{p['name']} x1\n\n"
                f"💰 {p['price']} грн"
            )

        conn = get_connection()

        cursor = conn.cursor()

        cursor.execute(
            """
            INSERT INTO orders
            (
                user_id,
                username,
                total,
                created_at,
                status
            )
            VALUES (?, ?, ?, ?, ?)
            """,
            (
                user_id,
                query.from_user.full_name,
                p["price"],
                datetime.now().strftime(
                    "%Y-%m-%d %H:%M:%S"
                ),
                "🆕 Нове"
            )
        )

        order_id = cursor.lastrowid

        txt = f"🔔 НОВЕ ЗАМОВЛЕННЯ #{order_id}\n\n" + txt

        cursor.execute(
            """
            INSERT INTO order_items
            (
                order_id,
                product_name,
                qty,
                price
            )
            VALUES (?, ?, ?, ?)
            """,
            (
                order_id,
                p["name"],
                1,
                p["price"]
            )
        )

        cursor.execute(
            """
            UPDATE products
            SET stock = stock - 1
            WHERE id=?
            """,
            (pid,)
        )

        kb = [[
            InlineKeyboardButton(
                f"🔍 Відкрити замовлення #{order_id}",
                callback_data=f"orderstatus:{order_id}"
            )
        ]]

        await context.bot.send_message(
            chat_id=ADMIN_ID,
            text=txt,
            reply_markup=InlineKeyboardMarkup(kb)
        )        

        conn.commit()
        conn.close()

        await query.message.reply_text(
            "✅ Швидке замовлення відправлено"
        )

    elif data.startswith("cart:"):

        pid = int(data.split(":")[1])

        p = get_product(pid)

        carts.setdefault(user_id, {})

        current_qty = carts[user_id].get(pid, 0)

        if current_qty >= p["stock"]:

            await query.answer(
                "❌ Недостатньо товару"
            )

            return

        carts[user_id][pid] = current_qty + 1

        await query.answer("Додано")
   
    elif data.startswith("fav:"):

        pid = int(data.split(":")[1])

        add_favorite(user_id, pid)

        await query.answer(
            "❤️ Додано в обране"
        )  

    elif data == "basket":

        await show_basket(query, user_id)

    elif data == "favorites":

        favs = get_favorites(user_id)

        if not favs:

            await query.message.reply_text(
                "❤️ Обране порожнє"
            )
            return

        keyboard = []

        for row in favs:

            p = get_product(row["product_id"])

            if p:
                keyboard.append([
                    InlineKeyboardButton(
                        p["name"],
                        callback_data=f"product:{p['id']}"
                    ),
                    InlineKeyboardButton(
                        "🗑",
                        callback_data=f"removefav:{p['id']}"
                    )
                ])

        keyboard.append([
            InlineKeyboardButton(
                "🏠 Каталог",
                callback_data="catalog"
            )
        ])

        await query.message.reply_text(
            "❤️ Ваше обране",
            reply_markup=InlineKeyboardMarkup(keyboard)
        )

    elif data == "profile":

        kb = [
            [InlineKeyboardButton("📦 Мої замовлення", callback_data="my_orders")],
            [InlineKeyboardButton("👤 Мої дані", callback_data="profile_data")],
            [InlineKeyboardButton("❤️ Обране", callback_data="favorites")],
            [InlineKeyboardButton("💳 Оплата", callback_data="payment")],
            [InlineKeyboardButton("☎️ Контакти", callback_data="contacts")],
            [InlineKeyboardButton("🚚 Доставка", callback_data="delivery")],
            [InlineKeyboardButton("🏠 Каталог", callback_data="catalog")]
        ]

        await query.message.reply_text(
            "👤 Особистий кабінет",
            reply_markup=InlineKeyboardMarkup(kb)
        )

    elif data == "my_orders":

        conn = get_connection()

        orders = conn.execute(
            """
            SELECT *
            FROM orders
            WHERE user_id=?
            ORDER BY id DESC
            """,
            (user_id,)
        ).fetchall()

        conn.close()

        if not orders:

            await query.message.reply_text(
                "📭 У вас ще немає замовлень"
            )

            return

        kb = []

        for order in orders:

            kb.append([
                InlineKeyboardButton(
                    f"{order['status']} #{order['id']} | {order['total']} грн",
                    callback_data=f"myorder:{order['id']}"
                )
            ])

        await query.message.reply_text(
            "📦 Ваші замовлення",
            reply_markup=InlineKeyboardMarkup(kb)
        )
    
    elif data == "payment":

        await query.message.reply_text(
            "💳 Оплата\n\n"
            "Способи оплати:\n"
            "• Банківська карта\n"
            "• Переказ на IBAN\n"
            "• Післяплата Нова Пошта"
        )
    
    elif data == "profile_data":

        customer = get_customer(user_id)

        if not customer:

            kb = [[
                InlineKeyboardButton(
                    "✏️ Заповнити дані",
                    callback_data="edit_profile"
                )
            ]]

            await query.message.reply_text(
                "👤 Дані не заповнені",
                reply_markup=InlineKeyboardMarkup(kb)
            )

            return

        kb = [[
            InlineKeyboardButton(
                "✏️ Редагувати",
                callback_data="edit_profile"
            )
        ]]

        await query.message.reply_text(
            f"👤 {customer['full_name']}\n"
            f"📱 {customer['phone']}\n"
            f"🏙 {customer['city']}\n"
            f"📦 {customer['post_office']}",
            reply_markup=InlineKeyboardMarkup(kb)
        )

    elif data == "contacts":

        await query.message.reply_text(
            "☎️ Контакти\n\n"
            "Telegram: @yourshop\n"
            "Телефон: +380XXXXXXXXX"
        )

    elif data == "delivery":

        await query.message.reply_text(
            "🚚 Доставка\n\n"
            "Нова Пошта\n"
            "Укрпошта\n"
            "Самовивіз"
        )
    
    elif data.startswith("removefav:"):

        pid = int(data.split(":")[1])

        remove_favorite(
            user_id,
            pid
        )

        await query.answer(
            "🗑 Видалено"
        )

        await query.message.reply_text(
            "Товар видалено з обраного"
        )

    elif data == "import_excel":

        if user_id != ADMIN_ID:
            return

        excel_import_states[user_id] = True

        await query.message.reply_text(
            "📥 Надішліть файл Excel (.xlsx)"
        )

    elif data == "restore_db":

        if user_id != ADMIN_ID:
            return

        restore_states[user_id] = True

        await query.message.reply_text(
            "♻️ Надішліть файл backup (.db)"
        )

    elif data == "backup_db":

        if user_id != ADMIN_ID:
            return

        backup_name = (
            "shop_backup_"
            + datetime.now().strftime("%Y_%m_%d_%H_%M")
            + ".db"
        )

        import shutil

        shutil.copy(
            DB_FILE,
            backup_name
        )

        await context.bot.send_document(
            chat_id=user_id,
            document=open(backup_name, "rb"),
            filename=backup_name
        )

        if os.path.exists("catalog.xlsx"):

            await context.bot.send_document(
                chat_id=user_id,
                document=open("catalog.xlsx", "rb"),
                filename="catalog.xlsx"
            )

        await query.message.reply_text(
            "✅ Backup БД створено"
        )

    elif data == "export_excel":

        if user_id != ADMIN_ID:
            return

        conn = get_connection()

        rows = conn.execute(
            """
            SELECT *
            FROM products
            ORDER BY category, subcategory, name
            """
        ).fetchall()

        conn.close()

        wb = Workbook()
        ws = wb.active

        ws.title = "Products"

        ws.append([
            "ID",
            "Категорія",
            "Підкатегорія",
            "Назва",
            "Ціна",
            "Фото",
            "Залишок"
        ])

        for row in rows:

            ws.append([
                row["id"],
                row["category"],
                row["subcategory"],
                row["name"],
                row["price"],
                row["image"],
                row["stock"]
            ])

        filename = "catalog.xlsx"

        wb.save(filename)

        await context.bot.send_document(
            chat_id=user_id,
            document=open(filename, "rb"),
            filename=filename
        )

        await query.message.reply_text(
            "✅ Excel сформовано"
        )
    
    elif data == "admin_stats":

        if user_id != ADMIN_ID:
            return
        
        conn = get_connection()

        cursor = conn.cursor()

        cursor.execute(
            "SELECT COUNT(*) FROM orders"
        )
        orders_count = cursor.fetchone()[0]

        cursor.execute(
            "SELECT COALESCE(SUM(total),0) FROM orders"
        )
        total_sales = cursor.fetchone()[0]

        cursor.execute(
            "SELECT COUNT(DISTINCT user_id) FROM orders"
        )
        customers = cursor.fetchone()[0]

        conn.close()

        await query.message.reply_text(
            f"📊 Статистика магазину\n\n"
            f"📦 Замовлень: {orders_count}\n"
            f"👥 Клієнтів: {customers}\n"
            f"💰 Продажів: {total_sales} грн"
        )
    
    elif data == "admin_orders":

        if user_id != ADMIN_ID:
            return

        kb = [
            [InlineKeyboardButton("📦 Усі", callback_data="orders_all")],
            [InlineKeyboardButton("🆕 Нові", callback_data="orders_🆕 Нове")],
            [InlineKeyboardButton("⚙️ В обробці", callback_data="orders_⚙️ В обробці")],
            [InlineKeyboardButton("🚚 Відправлено", callback_data="orders_🚚 Відправлено")],
            [InlineKeyboardButton("✅ Завершено", callback_data="orders_✅ Завершено")],
            [InlineKeyboardButton("❌ Скасовано", callback_data="orders_❌ Скасовано")]
        ]

        await query.message.reply_text(
            "📦 Фільтр замовлень",
            reply_markup=InlineKeyboardMarkup(kb)
        )

        return

        kb = []

        for row in rows:

            kb.append([
                InlineKeyboardButton(
                    f"{row['status']} #{row['id']} | {row['username']}",
                    callback_data=f"orderstatus:{row['id']}"
                )
            ])

        await query.message.reply_text(
            "📦 Оберіть замовлення:",
            reply_markup=InlineKeyboardMarkup(kb)
        )

        return
 
    elif data.startswith("orders_"):

        if user_id != ADMIN_ID:
            return

        status = data.replace("orders_", "")

        conn = get_connection()

        if status == "all":

            rows = conn.execute(
                """
                SELECT *
                FROM orders
                ORDER BY id DESC
                LIMIT 50
                """
            ).fetchall()

        else:

            rows = conn.execute(
                """
                SELECT *
                FROM orders
                WHERE status=?
                ORDER BY id DESC
                LIMIT 50
                """,
                (status,)
            ).fetchall()

        conn.close()

        if not rows:

            await query.message.reply_text(
                "📭 Замовлень немає"
            )

            return

        kb = []

        for row in rows:

            kb.append([
                InlineKeyboardButton(
                    f"{row['status']} #{row['id']} | {row['total']} грн",
                    callback_data=f"orderstatus:{row['id']}"
                )
            ])

        await query.message.reply_text(
            "📦 Замовлення",
            reply_markup=InlineKeyboardMarkup(kb)
        )

        return
     
    elif data == "find_order":

        if user_id != ADMIN_ID:
            return

        order_search_states[user_id] = True

        await query.message.reply_text(
            "🔎 Введіть номер замовлення:"
        )

        return
    
    elif data == "top_products":

        if user_id != ADMIN_ID:
            return

        conn = get_connection()

        cursor = conn.cursor()

        cursor.execute(
            """
            SELECT
                product_name,
                SUM(qty) as total_qty
            FROM order_items
            GROUP BY product_name
            ORDER BY total_qty DESC
            LIMIT 10
            """
        )

        rows = cursor.fetchall()

        conn.close()

        if not rows:

            await query.message.reply_text(
                "📭 Продажів ще немає"
            )
            return

        text = "🏆 ТОП ТОВАРІВ\n\n"

        place = 1

        for row in rows:

            text += (
                f"{place}. "
                f"{row['product_name']} — "
                f"{row['total_qty']} шт\n"
            )

            place += 1

        await query.message.reply_text(text)

    elif data == "edit_profile":

        user_states[user_id] = {
            "step": "name"
        }

        await query.message.reply_text(
            "👤 Введіть ваше ім'я:"
        )

    elif data == "add_product":

        if user_id != ADMIN_ID:
            return

        admin_states[user_id] = {
            "step": "name"
        }

        await query.message.reply_text(
            "📦 Введіть назву товару:"
        )

    elif data == "product_editor":

        if user_id != ADMIN_ID:
            return

        conn = get_connection()

        rows = conn.execute(
            """
            SELECT id, name
            FROM products
            ORDER BY name
            LIMIT 100
            """
        ).fetchall()

        conn.close()

        kb = []

        for row in rows:

            kb.append([
                InlineKeyboardButton(
                    row["name"],
                    callback_data=f"editor:{row['id']}"
                )
            ])

        await query.message.reply_text(
            "⚙️ Оберіть товар:",
            reply_markup=InlineKeyboardMarkup(kb)
        )

    elif data.startswith("editor:"):

        pid = int(data.split(":")[1])

        product_edit_menu[user_id] = pid

        kb = [
            [InlineKeyboardButton("📝 Назва", callback_data=f"renameprod:{pid}")],
            [InlineKeyboardButton("💰 Ціна", callback_data=f"editprod:{pid}")],
            [InlineKeyboardButton("📦 Залишок", callback_data=f"stockprod:{pid}")],
            [InlineKeyboardButton("🖼 Фото", callback_data=f"photoprod:{pid}")],
            [InlineKeyboardButton("📂 Категорія", callback_data=f"catprod:{pid}")],
            [InlineKeyboardButton("🗑 Видалити", callback_data=f"delprod:{pid}")]
        ]

        p = get_product(pid)

        await query.message.reply_text(
            f"⚙️ {p['name']}",
            reply_markup=InlineKeyboardMarkup(kb)
        )

    elif data == "edit_product":

        if user_id != ADMIN_ID:
            return

        conn = get_connection()

        rows = conn.execute(
            """
            SELECT id, name, price
            FROM products
            ORDER BY name
            LIMIT 50
            """
        ).fetchall()

        conn.close()

        kb = []

        for row in rows:

            kb.append([
                InlineKeyboardButton(
                    f"{row['name']} ({row['price']} грн)",
                    callback_data=f"editprod:{row['id']}"
                )
            ])

        await query.message.reply_text(
            "Оберіть товар:",
            reply_markup=InlineKeyboardMarkup(kb)
        )

    elif data == "edit_name":

        if user_id != ADMIN_ID:
            return

        conn = get_connection()

        rows = conn.execute(
            """
            SELECT id, name
            FROM products
            ORDER BY name
            LIMIT 50
            """
        ).fetchall()

        conn.close()

        kb = []

        for row in rows:

            kb.append([
                InlineKeyboardButton(
                    row["name"],
                    callback_data=f"renameprod:{row['id']}"
                )
            ])

        await query.message.reply_text(
            "Оберіть товар:",
            reply_markup=InlineKeyboardMarkup(kb)
        )

    elif data == "edit_photo":

        if user_id != ADMIN_ID:
            return

        conn = get_connection()

        rows = conn.execute(
            """
            SELECT id, name
            FROM products
            ORDER BY name
            LIMIT 50
            """
        ).fetchall()

        conn.close()

        kb = []

        for row in rows:

            kb.append([
                InlineKeyboardButton(
                    row["name"],
                    callback_data=f"photoprod:{row['id']}"
                )
            ])

        await query.message.reply_text(
            "Оберіть товар:",
            reply_markup=InlineKeyboardMarkup(kb)
        )

    elif data.startswith("photoprod:"):

        pid = int(data.split(":")[1])

        edit_photo_states[user_id] = {
            "product_id": pid
        }

        await query.message.reply_text(
            "🖼 Надішліть нове фото"
        )

    elif data == "edit_category":

        if user_id != ADMIN_ID:
            return

        conn = get_connection()

        rows = conn.execute(
            """
            SELECT id, name
            FROM products
            ORDER BY name
            LIMIT 50
            """
        ).fetchall()

        conn.close()

        kb = []

        for row in rows:

            kb.append([
                InlineKeyboardButton(
                    row["name"],
                    callback_data=f"catprod:{row['id']}"
                )
            ])

        await query.message.reply_text(
            "Оберіть товар:",
            reply_markup=InlineKeyboardMarkup(kb)
        )

    elif data.startswith("catprod:"):

        pid = int(data.split(":")[1])

        edit_category_states[user_id] = {
            "product_id": pid,
            "step": "category"
        }

        await query.message.reply_text(
            "📂 Введіть нову категорію:"
        )

    elif data.startswith("renameprod:"):

        pid = int(data.split(":")[1])

        edit_name_states[user_id] = {
            "product_id": pid
        }

        await query.message.reply_text(
            "📝 Введіть нову назву:"
        )

    elif data.startswith("editprod:"):

        pid = int(data.split(":")[1])

        edit_states[user_id] = {
            "product_id": pid
        }

        await query.message.reply_text(
            "💰 Введіть нову ціну:"
        )

    elif data.startswith("stockprod:"):

        pid = int(data.split(":")[1])

        edit_stock_states[user_id] = {
            "product_id": pid
        }

        p = get_product(pid)

        await query.message.reply_text(
            f"📦 Поточний залишок: {p['stock']} шт\n\n"
            f"Введіть новий залишок:"
        )
  
    elif data == "delete_product":

        if user_id != ADMIN_ID:
            return

        conn = get_connection()

        rows = conn.execute(
            """
            SELECT id, name
            FROM products
            ORDER BY name
            LIMIT 50
            """
        ).fetchall()

        conn.close()

        if not rows:

            await query.message.reply_text(
                "📭 Товарів немає"
            )
            return

        kb = []

        for row in rows:

            kb.append([
                InlineKeyboardButton(
                    f"🗑 {row['name']}",
                    callback_data=f"delprod:{row['id']}"
                )
            ])

        await query.message.reply_text(
            "Оберіть товар для видалення:",
            reply_markup=InlineKeyboardMarkup(kb)
        )

    elif data.startswith("delprod:"):

        if user_id != ADMIN_ID:
            return

        pid = int(data.split(":")[1])

        p = get_product(pid)

        if not p:

            await query.message.reply_text(
                "❌ Товар не знайдено"
            )
            return

        kb = [[
            InlineKeyboardButton(
                "✅ Так, видалити",
                callback_data=f"confirmdel:{pid}"
            )
        ]]

        await query.message.reply_text(
            f"Видалити товар?\n\n{p['name']}",
            reply_markup=InlineKeyboardMarkup(kb)
        )

    elif data.startswith("confirmdel:"):

        if user_id != ADMIN_ID:
            return

        pid = int(data.split(":")[1])

        p = get_product(pid)

        if not p:

            await query.message.reply_text(
                "❌ Товар не знайдено"
            )

            return

        conn = get_connection()

        used = conn.execute(
            """
            SELECT COUNT(*)
            FROM order_items
            WHERE product_name=?
            """,
            (p["name"],)
        ).fetchone()[0]

        conn.close()

        if used > 0:

            await query.message.reply_text(
                "❌ Товар є в замовленнях і не може бути видалений"
            )

            return

        delete_product_from_db(pid)

        await query.message.reply_text(
            "✅ Товар видалено"
        )

    elif data.startswith("myorder:"):

        order_id = int(data.split(":")[1])

        conn = get_connection()

        order = conn.execute(
            """
            SELECT *
            FROM orders
            WHERE id=? AND user_id=?
            """,
            (
                order_id,
                user_id
            )
        ).fetchone()

        if not order:

            conn.close()

            await query.message.reply_text(
                "❌ Замовлення не знайдено"
            )

            return

        items = conn.execute(
            """
            SELECT *
            FROM order_items
            WHERE order_id=?
            """,
            (order_id,)
        ).fetchall()

        conn.close()

        text = (
            f"📦 Замовлення #{order['id']}\n\n"
            f"📊 Статус: {order['status']}\n\n"
        )

        for item in items:

            text += (
                f"• {item['product_name']} "
                f"x{item['qty']}\n"
            )

        text += (
            f"\n💰 {order['total']} грн\n"
            f"📅 {order['created_at']}"
        )

        await query.message.reply_text(text)

    elif data.startswith("orderstatus:"):

        if user_id != ADMIN_ID:
            return

        order_id = int(data.split(":")[1])
        
        conn = get_connection()

        order = conn.execute(
            """
            SELECT *
            FROM orders
            WHERE id=?
            """,
            (order_id,)
        ).fetchone()

        if not order:

            conn.close()

            await query.message.reply_text(
                "❌ Замовлення не знайдено"
            )

            return

        customer = conn.execute(
            """
            SELECT *
            FROM customers
            WHERE user_id=?
            """,
            (order["user_id"],)
        ).fetchone()

        items = conn.execute(
            """
            SELECT *
            FROM order_items
            WHERE order_id=?
            """,
            (order_id,)
        ).fetchall()

        conn.close()

        kb = [
            [InlineKeyboardButton("🆕 Нове", callback_data=f"setstatus:{order_id}:🆕 Нове")],
            [InlineKeyboardButton("⚙️ В обробці", callback_data=f"setstatus:{order_id}:⚙️ В обробці")],
            [InlineKeyboardButton("🚚 Відправлено", callback_data=f"setstatus:{order_id}:🚚 Відправлено")],
            [InlineKeyboardButton("✅ Завершено", callback_data=f"setstatus:{order_id}:✅ Завершено")],
            [InlineKeyboardButton("❌ Скасовано", callback_data=f"setstatus:{order_id}:❌ Скасовано")]
        ]

        if customer:

            text = (
                f"📦 Замовлення #{order_id}\n\n"
                f"👤 {customer['full_name']}\n"
                f"📱 {customer['phone']}\n"
                f"🏙 {customer['city']}\n"
                f"📦 {customer['post_office']}\n\n"
                f"📊 Статус: {order['status']}\n"
                f"💰 {order['total']} грн\n"
                f"📅 {order['created_at']}\n\n"
            )

        else:

            text = (
                f"📦 Замовлення #{order_id}\n\n"
                f"👤 {order['username']}\n"
                f"📊 Статус: {order['status']}\n"
                f"💰 {order['total']} грн\n"
                f"📅 {order['created_at']}\n\n"
            )

        for item in items:

            text += (
                f"• {item['product_name']} "
                f"x{item['qty']}\n"
            )

        await query.message.reply_text(
            text,
            reply_markup=InlineKeyboardMarkup(kb)
        )

    elif data.startswith("setstatus:"):

        if user_id != ADMIN_ID:
            return

        _, order_id, status = data.split(":", 2)

        conn = get_connection()

        order = conn.execute(
            """
            SELECT user_id
            FROM orders
            WHERE id=?
            """,
            (order_id,)
        ).fetchone()
        
        old_order = conn.execute(
            """
            SELECT status
            FROM orders
            WHERE id=?
            """,
            (order_id,)
        ).fetchone()

        conn.execute(
            """
            UPDATE orders
            SET status=?
            WHERE id=?
            """,
            (
                status,
                order_id
             )
        )

        if (
            status == "❌ Скасовано"
            and old_order
            and old_order["status"] != "❌ Скасовано"
        ):

            items = conn.execute(
                """
                SELECT *
                FROM order_items
                WHERE order_id=?
                """,
                (order_id,)
            ).fetchall()

            for item in items:

                product = conn.execute(
                    """
                    SELECT id
                    FROM products
                    WHERE name=?
                    """,
                    (item["product_name"],)
                ).fetchone()

                if product:

                    conn.execute(
                        """
                        UPDATE products
                        SET stock = stock + ?
                        WHERE id=?
                        """,
                        (
                            item["qty"],
                            product["id"]
                        )
                    )

        conn.commit()
        conn.close()

        if order:

            await context.bot.send_message(
                chat_id=order["user_id"],
                text=
                f"📦 Ваше замовлення #{order_id}\n\n"
                f"Статус змінено:\n"
                f"{status}"
            )

        await query.message.reply_text(
            f"✅ Статус змінено:\n{status}"
        )

    elif data.startswith("plus:"):

        pid = int(data.split(":")[1])

        p = get_product(pid)

        if not p:

            await query.answer(
                "❌ Товар видалено"
            )

            return

        current_qty = carts[user_id].get(pid, 0)

        if current_qty >= p["stock"]:
            await query.answer("❌ Недостатньо товару")
            return

        carts[user_id][pid] += 1

        await query.answer("➕")

        await show_basket(query, user_id)

    elif data.startswith("minus:"):

        pid = int(data.split(":")[1])

        if pid in carts.get(user_id, {}):

            carts[user_id][pid] -= 1

            if carts[user_id][pid] <= 0:
                del carts[user_id][pid]

        await query.answer("➖")

        await show_basket(query, user_id)

    elif data == "clear_basket":

        carts[user_id] = {}

        await query.message.reply_text("🧹 Кошик очищено")

    elif data == "confirm_order":

        basket = carts.get(user_id, {})

        if not basket:
            return

        total = 0
        customer = get_customer(user_id)

        if customer:

            txt = (
                f"🛒 Замовлення\n\n"
                f"👤 {customer['full_name']}\n"
                f"📱 {customer['phone']}\n"
                f"🏙 {customer['city']}\n"
                f"📦 {customer['post_office']}\n\n"
            )

        else:

            txt = (
                f"🛒 Замовлення\n"
                f"Клієнт: {query.from_user.full_name}\n\n"
            )

        for pid, qty in basket.items():
            
            p = get_product(pid)

            if not p:

                await query.message.reply_text(
                    "❌ Один із товарів видалено"
                )

                return

            if p["stock"] < qty:

                await query.message.reply_text(
                    f"❌ Недостатньо товару:\n{p['name']}\n\n"
                    f"На складі: {p['stock']} шт"
                )

                return

            subtotal = int(p["price"]) * qty
            total += subtotal

            txt += f"{p['name']} x{qty}\n"

        txt += f"\nРазом: {total} грн"

        conn = get_connection()

        cursor = conn.cursor()

        cursor.execute(
            """
            INSERT INTO orders
            (
                user_id,
                username,
                total,
                created_at,
                status
            )
            VALUES (?, ?, ?, ?, ?)
            """,
            (
                user_id,
                query.from_user.full_name,
                total,
                datetime.now().strftime(
                    "%Y-%m-%d %H:%M:%S"
                ),
                "🆕 Нове"
            )
        )

        order_id = cursor.lastrowid

        for pid, qty in basket.items():

            p = get_product(pid)

            cursor.execute(
                """
                INSERT INTO order_items
                (
                    order_id,
                    product_name,
                    qty,
                    price
                )
                VALUES (?, ?, ?, ?)
                """,
                (
                    order_id,
                    p["name"],
                    qty,
                    p["price"]
                )
            )

            cursor.execute(
                """
                UPDATE products
                SET stock = stock - ?
                WHERE id=?
                """,
                (
                    qty,
                    pid
                )
            )

        kb = [[
            InlineKeyboardButton(
                f"🔍 Відкрити замовлення #{order_id}",
                callback_data=f"orderstatus:{order_id}"
            )
        ]]

        await context.bot.send_message(
            chat_id=ADMIN_ID,
            text=txt,
            reply_markup=InlineKeyboardMarkup(kb)
        )

        conn.commit()
        conn.close()

        carts[user_id] = {}

        await query.message.reply_text("✅ Замовлення оформлено")

init_orders_db()
async def orders_command(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE
):

    if update.effective_user.id != ADMIN_ID:

        await update.message.reply_text(
            "⛔ Доступ заборонено"
        )
        return

    conn = get_connection()

    cursor = conn.cursor()

    cursor.execute(
        """
        SELECT
            id,
            username,
            total,
            created_at
        FROM orders
        ORDER BY id DESC
        LIMIT 20
        """
    )

    orders = cursor.fetchall()

    conn.close()

    if not orders:

        await update.message.reply_text(
            "📭 Замовлень немає"
        )
        return

    text = "📦 Останні замовлення\n\n"

    for order in orders:

        text += (
            f"#{order['id']}\n"
            f"👤 {order['username']}\n"
            f"💰 {order['total']} грн\n"
            f"📅 {order['created_at']}\n\n"
        )

    await update.message.reply_text(text)

async def admin_command(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE
):

    if update.effective_user.id != ADMIN_ID:

        await update.message.reply_text(
            "⛔ Доступ заборонено"
        )
        return

    kb = [
        [InlineKeyboardButton("📊 Статистика", callback_data="admin_stats")],
        [InlineKeyboardButton("💾 Backup", callback_data="backup_db")],
        [InlineKeyboardButton("♻️ Restore Backup", callback_data="restore_db")],
        [InlineKeyboardButton("📊 Експорт Excel", callback_data="export_excel")],
        [InlineKeyboardButton("📥 Імпорт Excel", callback_data="import_excel")],
        [InlineKeyboardButton("📦 Замовлення", callback_data="admin_orders")],
        [InlineKeyboardButton("🔎 Пошук замовлення", callback_data="find_order")],
        [InlineKeyboardButton("🏆 Топ товарів", callback_data="top_products")],
        [InlineKeyboardButton("➕ Додати товар", callback_data="add_product")],
        [InlineKeyboardButton("🗑 Видалити товар", callback_data="delete_product")],
        [InlineKeyboardButton("⚙️ Редагувати товар", callback_data="product_editor")],
        [InlineKeyboardButton("📝 Змінити назву", callback_data="edit_name")],
        [InlineKeyboardButton("🖼 Змінити фото", callback_data="edit_photo")],
        [InlineKeyboardButton("📂 Змінити категорію", callback_data="edit_category")]
    ]

    await update.message.reply_text(
        "⚙️ Адмін-панель",
        reply_markup=InlineKeyboardMarkup(kb)
    )

async def favorites_command(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE
):

    favs = get_favorites(
        update.effective_user.id
    )

    if not favs:

        await update.message.reply_text(
            "❤️ Обране порожнє"
        )
        return

    keyboard = []

    for row in favs:

        p = get_product(
            row["product_id"]
        )

        if p:
            keyboard.append([
                InlineKeyboardButton(
                    p["name"],
                    callback_data=f"product:{p['id']}"
                )
            ])

    await update.message.reply_text(
        "❤️ Ваше обране",
        reply_markup=InlineKeyboardMarkup(keyboard)
    )

async def search_message(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE
):

    text = update.message.text.strip()
    user_id = update.effective_user.id

    if user_id in order_search_states:

        order_id = text.replace("#", "").strip()

        if not order_id.isdigit():

            await update.message.reply_text(
                "❌ Введіть номер замовлення"
            )

            return

        conn = get_connection()

        order = conn.execute(
            """
            SELECT *
            FROM orders
            WHERE id=?
            """,
            (int(order_id),)
        ).fetchone()

        if order:

            customer = conn.execute(
                """
                SELECT *
                FROM customers
                WHERE user_id=?
                """,
                (order["user_id"],)
            ).fetchone()

            items = conn.execute(
                """
                SELECT *
                FROM order_items
                WHERE order_id=?
                """,
                (order["id"],)
            ).fetchall()

        else:

            customer = None

        conn.close()

        del order_search_states[user_id]

        if not order:

            await update.message.reply_text(
                "❌ Замовлення не знайдено"
            )
  
            return

        if customer:

            text_order = (
                f"📦 Замовлення #{order['id']}\n\n"
                f"👤 {customer['full_name']}\n"
                f"📱 {customer['phone']}\n"
                f"🏙 {customer['city']}\n"
                f"📦 {customer['post_office']}\n\n"
                f"📊 Статус: {order['status']}\n\n"
            )

            for item in items:

                text_order += (
                    f"• {item['product_name']} "
                    f"x{item['qty']}\n"
                )

            text_order += (
                f"\n💰 {order['total']} грн\n"
                f"📅 {order['created_at']}"
            )

            await update.message.reply_text(
                text_order
            )

        else:

            text_order = (
                f"📦 Замовлення #{order['id']}\n\n"
                f"👤 {order['username']}\n"
                f"📊 Статус: {order['status']}\n\n"
            )

            for item in items:

                text_order += (
                    f"• {item['product_name']} "
                    f"x{item['qty']}\n"
                )

            text_order += (
                f"\n💰 {order['total']} грн\n"
                f"📅 {order['created_at']}"
            )

            await update.message.reply_text(
                text_order
            )

        return

    if user_id in edit_stock_states:

        if not text.isdigit():

            await update.message.reply_text(
                "❌ Введіть число"
            )

            return

        update_product_stock(
            edit_stock_states[user_id]["product_id"],
            int(text)
        )

        del edit_stock_states[user_id]

        await update.message.reply_text(
            "✅ Залишок оновлено"
        )

        return

    if user_id in edit_states:

        if not text.isdigit():

            await update.message.reply_text(
                "❌ Введіть число"
            )
            return

        update_product_price(
            edit_states[user_id]["product_id"],
            int(text)
        )

        del edit_states[user_id]

        await update.message.reply_text(
            "✅ Ціну оновлено"
        )

        return

    if user_id in edit_name_states:

        update_product_name(
            edit_name_states[user_id]["product_id"],
            text
        )

        del edit_name_states[user_id]

        await update.message.reply_text(
            "✅ Назву оновлено"
        )

        return

    if user_id in edit_category_states:

        state = edit_category_states[user_id]

        if state["step"] == "category":

            state["category"] = text
            state["step"] = "subcategory"

            await update.message.reply_text(
                "📁 Введіть нову підкатегорію:"
            )

            return

        elif state["step"] == "subcategory":

            update_product_category(
                state["product_id"],
                state["category"],
                text
            )

            del edit_category_states[user_id]

            await update.message.reply_text(
                "✅ Категорію та підкатегорію оновлено"
            )

            return

    if user_id in admin_states:

        state = admin_states[user_id]

        if state["step"] == "name":
            state["name"] = text
            state["step"] = "price"
            await update.message.reply_text("💰 Введіть ціну:")
            return

        elif state["step"] == "price":
            if not text.isdigit():
                await update.message.reply_text("❌ Ціна повинна бути числом")
                return
            state["price"] = text
            state["step"] = "category"
            await update.message.reply_text("📂 Введіть категорію:")
            return

        elif state["step"] == "category":
            state["category"] = text
            state["step"] = "subcategory"
            await update.message.reply_text("📁 Введіть підкатегорію:")
            return

        elif state["step"] == "subcategory":
            state["subcategory"] = text
            state["step"] = "photo"
            await update.message.reply_text("🖼 Надішліть фото товару")
            return

    if user_id in user_states:

        state = user_states[user_id]

        if state["step"] == "name":
            state["name"] = text
            state["step"] = "phone"
            await update.message.reply_text("📱 Введіть телефон:")
            return

        elif state["step"] == "phone":
            state["phone"] = text
            state["step"] = "city"
            await update.message.reply_text("🏙 Введіть місто:")
            return

        elif state["step"] == "city":
            state["city"] = text
            state["step"] = "post"
            await update.message.reply_text("📦 Введіть відділення Нової Пошти:")
            return

        elif state["step"] == "post":
            save_customer(user_id, state["name"], state["phone"], state["city"], text)
            del user_states[user_id]
            await update.message.reply_text("✅ Дані збережено")
            return

    if text.startswith("/"):
        return

    products = search_products(text)
    if not products:
        return

    keyboard = []
    for product in products[:20]:
        keyboard.append([InlineKeyboardButton(product["name"], callback_data=f"product:{product['id']}")])

    await update.message.reply_text(
        f"🔍 Знайдено: {len(products)}",
        reply_markup=InlineKeyboardMarkup(keyboard)
    )

async def photo_message(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE
):

    user_id = update.effective_user.id

    if user_id in edit_photo_states:

        photo = update.message.photo[-1]

        tg_file = await photo.get_file()

        pid = edit_photo_states[user_id]["product_id"]

        product = get_product(pid)
 
        filename = (
            product["name"]
            .replace(" ", "_")
            .replace("/", "_")
            + ".jpg"
        )

        save_path = os.path.join(
            IMAGES_DIR,
            filename
        )

        await tg_file.download_to_drive(
            save_path
        )

        update_product_image(
            pid,
            filename
        )

        del edit_photo_states[user_id]

        await update.message.reply_text(
            "✅ Фото оновлено"
        )

        return

    if user_id not in admin_states:
        return

    state = admin_states[user_id]

    if state.get("step") != "photo":
        return

    photo = update.message.photo[-1]
    tg_file = await photo.get_file()

    filename = state["name"].replace(" ", "_").replace("/", "_") + ".jpg"
    save_path = os.path.join(IMAGES_DIR, filename)

    await tg_file.download_to_drive(save_path)

    add_product_with_image(
        state["name"],
        state["price"],
        state["category"],
        state["subcategory"],
        filename
    )

    del admin_states[user_id]
    await update.message.reply_text("✅ Товар створено з фото")

async def document_message(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE
):

    user_id = update.effective_user.id

    if user_id in restore_states:

        document = update.message.document

        if not document.file_name.endswith(".db"):

            await update.message.reply_text(
                "❌ Потрібен файл .db"
            )
            return

        tg_file = await document.get_file()

        restore_file = "restore.db"

        await tg_file.download_to_drive(
            restore_file
        )

        import shutil

        auto_backup = (
            "auto_backup_before_restore_"
            + datetime.now().strftime(
                "%Y_%m_%d_%H_%M"
            )
            + ".db"
        )

        shutil.copy(
            DB_FILE,
            auto_backup
        )

        shutil.copy(
            restore_file,
            DB_FILE
        )

        del restore_states[user_id]

        await update.message.reply_text(
            f"✅ Базу даних відновлено\n\n"
            f"💾 Створено backup:\n"
            f"{auto_backup}"
        )

        return

    if user_id not in excel_import_states:
        return

    document = update.message.document

    if not document.file_name.endswith(".xlsx"):

        await update.message.reply_text(
            "❌ Потрібен файл .xlsx"
        )
        return

    tg_file = await document.get_file()

    filename = "import.xlsx"

    await tg_file.download_to_drive(
        filename
    )

    added, updated = import_products_from_excel(
        filename
    )

    del excel_import_states[user_id]

    await update.message.reply_text(
        f"✅ Імпорт завершено\n\n"
        f"➕ Додано: {added}\n"
        f"🔄 Оновлено: {updated}"
    )

try:

    backup_name = (
        "auto_backup_"
        + datetime.now().strftime(
            "%Y_%m_%d_%H_%M_%S"
        )
        + ".db"
    )

    shutil.copy(
        DB_FILE,
        backup_name
    )

    print(
        f"✅ Автобекап створено: {backup_name}"
    )

except Exception as e:

    print(
        f"❌ Помилка автобекапу: {e}"
    )

app = Application.builder().token(TOKEN).build()
app.add_handler(CommandHandler("start", start))
app.add_handler(CommandHandler("orders", orders_command))

app.add_handler(
    CommandHandler(
        "admin",
        admin_command
    )
)

app.add_handler(
    CommandHandler(
        "favorites",
        favorites_command
    )
)

app.add_handler(CallbackQueryHandler(buttons))
app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, search_message))
app.add_handler(MessageHandler(filters.PHOTO, photo_message))
app.add_handler(
    MessageHandler(
        filters.Document.ALL,
        document_message
    )
)

print("CSC Shop V8.6 Audited+ запущено...")
app.run_polling()
