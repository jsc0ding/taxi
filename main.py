import logging
import re
import os
from typing import Optional, Dict, Any
from datetime import datetime, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
import io

from telegram import (
    Update,
    ReplyKeyboardMarkup,
    ReplyKeyboardRemove,
    KeyboardButton,
    InlineKeyboardMarkup,
    InlineKeyboardButton
)
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    CallbackQueryHandler,
    filters,
    ContextTypes
)
from telegram.request import HTTPXRequest
import psycopg2
from psycopg2.extras import RealDictCursor
from dotenv import load_dotenv

# ===========================
# LOGGER
# ===========================
logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

# ===========================
# LOAD ENV
# ===========================
load_dotenv()

TOKEN = os.getenv("TELEGRAM_TOKEN")
ADMIN_CHAT_ID = int(os.getenv("ADMIN_CHAT_ID"))
DATABASE_URL = os.getenv("DATABASE_URL")

# Admin ID lar ro'yxati
ADMIN_IDS = [7526096200, 7953772228, 8009041536]

# PostgreSQL connection pool
from psycopg2 import pool

# Connection pool yaratish
try:
    connection_pool = pool.SimpleConnectionPool(
        1,  # minimum connections
        20,  # maximum connections
        DATABASE_URL
    )
    logger.info("✅ PostgreSQL connection pool yaratildi!")
except Exception as e:
    logger.error(f"❌ Connection pool yaratishda xato: {e}")
    connection_pool = None

def get_db():
    """PostgreSQL ga ulanish (pool dan)"""
    try:
        if connection_pool:
            return connection_pool.getconn()
        return None
    except Exception as e:
        logger.error(f"PostgreSQL ga ulanishda xato: {e}")
        return None

def return_db(conn):
    """Connection ni pool ga qaytarish"""
    try:
        if connection_pool and conn:
            connection_pool.putconn(conn)
    except Exception as e:
        logger.error(f"Connection qaytarishda xato: {e}")

# ===========================
# POSTGRESQL CONNECTION
# ===========================
try:
    conn = get_db()
    if conn:
        cur = conn.cursor()
        cur.execute("SELECT version();")
        version = cur.fetchone()
        cur.close()
        return_db(conn)
        logger.info("✅ PostgreSQL ga muvaffaqiyatli ulandi!")
        db_connected = True
    else:
        raise Exception("Connection failed")
except Exception as e:
    logger.error(f"❌ PostgreSQL ga ulanishda xato: {e}")
    logger.info("⚠️ Bot xotirada ishlaydi (ma'lumotlar saqlanmaydi)")
    db_connected = False

# ===========================
# GLOBAL STATE (MongoDB dan yuklanadi)
# ===========================
BUYURTMA_ID = 1
SHOFYORLAR: Dict[int, Dict[str, Any]] = {}
BUYURTMALAR: Dict[int, Dict[str, Any]] = {}
USERS = set()
POCHTA_LOG = []

# ===========================
# DATABASE HELPERS
# ===========================
def load_data_from_db():
    """PostgreSQL dan ma'lumotlarni yuklash"""
    global BUYURTMA_ID, SHOFYORLAR, BUYURTMALAR, USERS, POCHTA_LOG
    
    if not db_connected:
        logger.warning("PostgreSQL ulanmagan - ma'lumotlar yuklanmadi")
        return
    
    conn = get_db()
    if not conn:
        return
    
    try:
        cur = conn.cursor(cursor_factory=RealDictCursor)
        
        # Shofyorlarni yuklash
        cur.execute("SELECT * FROM shofyorlar")
        for row in cur.fetchall():
            SHOFYORLAR[row['chat_id']] = {
                "name": row['name'],
                "raqam": row['raqam'],
                "mashina": row.get('mashina', '—'),
                "mashina_raqam": row.get('mashina_raqam', '—')
            }
        
        # Buyurtmalarni yuklash
        cur.execute("SELECT * FROM buyurtmalar ORDER BY buyurtma_id")
        for row in cur.fetchall():
            BUYURTMALAR[row['buyurtma_id']] = dict(row)
        
        # Userlarni yuklash
        cur.execute("SELECT user_id FROM users")
        for row in cur.fetchall():
            USERS.add(row['user_id'])
        
        # Buyurtma ID ni yangilash
        cur.execute("SELECT MAX(buyurtma_id) as max_id FROM buyurtmalar")
        result = cur.fetchone()
        if result and result['max_id']:
            BUYURTMA_ID = result['max_id'] + 1
        
        cur.close()
        return_db(conn)
        
        logger.info(f"Ma'lumotlar yuklandi: {len(SHOFYORLAR)} shofyor, {len(BUYURTMALAR)} buyurtma, {len(USERS)} user")
    except Exception as e:
        logger.error(f"Ma'lumotlarni yuklashda xato: {e}")
        if conn:
            return_db(conn)

def save_shofyor(chat_id: int, name: str, raqam: str, mashina: str = None, mashina_raqam: str = None):
    """Shofyorni saqlash"""
    if not db_connected:
        return
    conn = get_db()
    if not conn:
        return
    try:
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO shofyorlar (chat_id, name, raqam, mashina, mashina_raqam)
            VALUES (%s, %s, %s, %s, %s)
            ON CONFLICT (chat_id) 
            DO UPDATE SET name = %s, raqam = %s, mashina = %s, mashina_raqam = %s
        """, (chat_id, name, raqam, mashina, mashina_raqam, name, raqam, mashina, mashina_raqam))
        conn.commit()
        cur.close()
        return_db(conn)
    except Exception as e:
        logger.error(f"Shofyorni saqlashda xato: {e}")
        if conn:
            return_db(conn)

def delete_shofyor(chat_id: int):
    """Shofyorni o'chirish"""
    if not db_connected:
        return
    conn = get_db()
    if not conn:
        return
    try:
        cur = conn.cursor()
        cur.execute("DELETE FROM shofyorlar WHERE chat_id = %s", (chat_id,))
        conn.commit()
        cur.close()
        return_db(conn)
    except Exception as e:
        logger.error(f"Shofyorni o'chirishda xato: {e}")
        if conn:
            return_db(conn)

def save_buyurtma(buyurtma_id: int, data: dict):
    """Buyurtmani saqlash"""
    if not db_connected:
        return
    conn = get_db()
    if not conn:
        return
    try:
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO buyurtmalar (
                buyurtma_id, type, matn, time, user_id, user_name, 
                yonalish, odam_soni, telefon, status, taken, shofyor_name, taken_time
            ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
            ON CONFLICT (buyurtma_id) 
            DO UPDATE SET 
                type = %s, matn = %s, status = %s, taken = %s, 
                shofyor_name = %s, taken_time = %s
        """, (
            buyurtma_id, data.get('type'), data.get('matn'), data.get('time'),
            data.get('user_id'), data.get('user_name'), data.get('yonalish'),
            data.get('odam_soni'), data.get('telefon'), data.get('status'),
            data.get('taken'), data.get('shofyor_name'), data.get('taken_time'),
            data.get('type'), data.get('matn'), data.get('status'), data.get('taken'),
            data.get('shofyor_name'), data.get('taken_time')
        ))
        conn.commit()
        cur.close()
        return_db(conn)
    except Exception as e:
        logger.error(f"Buyurtmani saqlashda xato: {e}")
        if conn:
            return_db(conn)

def save_user(user_id: int):
    """Userni saqlash"""
    if not db_connected:
        return
    conn = get_db()
    if not conn:
        return
    try:
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO users (user_id) VALUES (%s)
            ON CONFLICT (user_id) DO NOTHING
        """, (user_id,))
        conn.commit()
        cur.close()
        return_db(conn)
    except Exception as e:
        logger.error(f"Userni saqlashda xato: {e}")
        if conn:
            return_db(conn)

def save_pochta_log(buyurtma_id: int, user_id: int, matn: str, time: str):
    """Pochta logni saqlash"""
    if not db_connected:
        return
    conn = get_db()
    if not conn:
        return
    try:
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO pochta_log (buyurtma_id, user_id, matn, time)
            VALUES (%s, %s, %s, %s)
        """, (buyurtma_id, user_id, matn, time))
        conn.commit()
        cur.close()
        return_db(conn)
    except Exception as e:
        logger.error(f"Pochta logni saqlashda xato: {e}")
        if conn:
            return_db(conn)

def save_buyurtma_tarix(user_id: int, buyurtma_id: int, data: dict):
    """Buyurtma tarixini saqlash"""
    if not db_connected:
        return
    conn = get_db()
    if not conn:
        return
    try:
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO buyurtma_tarixi (
                user_id, buyurtma_id, type, yonalish, odam_soni, telefon, status, time
            ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
        """, (
            user_id, buyurtma_id, data.get("type"), data.get("yonalish"),
            data.get("odam_soni"), data.get("telefon"), 
            data.get("status", "yangi"), data.get("time")
        ))
        conn.commit()
        cur.close()
        return_db(conn)
    except Exception as e:
        logger.error(f"Buyurtma tarixini saqlashda xato: {e}")
        if conn:
            return_db(conn)

# ===========================
# HELPERS
# ===========================
def raqam_tekshir(raqam: str) -> bool:
    return bool(re.match(r"^\+998\d{9}$", raqam))


def asosiy_menyu():
    return ReplyKeyboardMarkup(
        [
            ["🚗 Haydovchi", "👥 Yo'lovchi"],
            ["📦 Pochta", "📝 Mening buyurtmalarim"],
            ["📞 Bog'lanish", "🏠 Asosiy menyu"]
        ],
        resize_keyboard=True
    )

# ===========================
# HANDLERS
# ===========================

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    user_id = update.effective_user.id
    USERS.add(user_id)
    save_user(user_id)
    await update.message.reply_text(
        "👋 Assalomu alaykum!\nKerakli bo'limni tanlang 👇",
        reply_markup=asosiy_menyu()
    )

async def myid(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(f"📌 Sizning ID: {update.effective_user.id}")

async def haydovchi(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["state"] = "haydovchi_ism"
    markup = ReplyKeyboardMarkup([["🔙 Ortga"]], resize_keyboard=True)
    await update.message.reply_text(
        "👤 Ism va familiyangizni kiriting:\n\nNamuna: Alisher Valiyev",
        reply_markup=markup
    )

async def haydovchi_ism_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Haydovchi ism-familyasini qabul qilish"""
    state = context.user_data.get("state")
    
    if state != "haydovchi_ism":
        return
    
    ism = update.message.text.strip()
    if len(ism) < 3:
        return await update.message.reply_text("❌ Iltimos, to'liq ism va familiyangizni kiriting!")
    
    context.user_data["haydovchi_ism"] = ism
    context.user_data["state"] = "haydovchi_mashina"
    
    # Mashinalar ro'yxati
    mashinalar = [
        ["🚗 Chevrolet Lacetti", "🚗 Chevrolet Nexia"],
        ["🚗 Chevrolet Cobalt", "🚗 Chevrolet Spark"],
        ["🚙 Damas", "🚙 Labo"],
        ["🚕 Gentra", "🚕 Malibu"],
        ["🚗 Matiz", "🚗 Nexia 3"],
        ["🚙 Tracker", "🚙 Captiva"],
        ["🚗 Lacetti 2", "🚗 Epica"],
        ["🚙 Orlando"],
        ["🔙 Ortga"]
    ]
    
    markup = ReplyKeyboardMarkup(mashinalar, resize_keyboard=True)
    await update.message.reply_text(
        f"✅ Ism: {ism}\n\n🚗 Avtomobilingizni tanlang:",
        reply_markup=markup
    )

async def haydovchi_mashina_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Haydovchi mashinasini qabul qilish"""
    state = context.user_data.get("state")
    
    if state != "haydovchi_mashina":
        return
    
    mashina = update.message.text.strip()
    
    # Mashina ro'yxatida borligini tekshirish
    mashinalar_list = [
        "🚗 Chevrolet Lacetti", "🚗 Chevrolet Nexia", "🚗 Chevrolet Cobalt", 
        "🚗 Chevrolet Spark", "🚙 Damas", "🚙 Labo", "🚕 Gentra", "🚕 Malibu",
        "🚗 Matiz", "🚗 Nexia 3", "🚙 Tracker", "🚙 Captiva", "🚗 Lacetti 2",
        "🚗 Epica", "🚙 Orlando"
    ]
    
    if mashina not in mashinalar_list:
        return await update.message.reply_text("❌ Iltimos, ro'yxatdan mashina tanlang!")
    
    context.user_data["haydovchi_mashina"] = mashina
    context.user_data["state"] = "haydovchi_raqam_mashina"
    
    markup = ReplyKeyboardMarkup([["🔙 Ortga"]], resize_keyboard=True)
    await update.message.reply_text(
        f"✅ Mashina: {mashina}\n\n🔢 Mashina raqamini kiriting:\n\nNamuna: 01 A 777 AA",
        reply_markup=markup
    )

async def haydovchi_raqam_mashina_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Haydovchi mashina raqamini qabul qilish"""
    state = context.user_data.get("state")
    
    if state != "haydovchi_raqam_mashina":
        return
    
    raqam_mashina = update.message.text.strip()
    if len(raqam_mashina) < 5:
        return await update.message.reply_text("❌ Iltimos, to'g'ri mashina raqamini kiriting!")
    
    context.user_data["haydovchi_raqam_mashina"] = raqam_mashina
    context.user_data["state"] = "haydovchi_telefon"
    
    markup = ReplyKeyboardMarkup(
        [[KeyboardButton("📞 Raqamimni ulashish", request_contact=True)], ["🔙 Ortga"]],
        resize_keyboard=True
    )
    await update.message.reply_text(
        f"✅ Mashina raqami: {raqam_mashina}\n\n"
        f"📞 Telefon raqamingizni yuboring:\n\n"
        f"• Tugmani bosib ulashing\n"
        f"• Yoki qo'lda kiriting\n\n"
        f"Format: +998901234567",
        reply_markup=markup
    )

async def yolovchi(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["state"] = "yolovchi_1"
    markup = ReplyKeyboardMarkup(
        [["Beshariqdan Toshkentga", "Toshkentdan Beshariqga"], ["🔙 Ortga"]],
        resize_keyboard=True
    )
    await update.message.reply_text("📍 Qayerdan – qayerga?", reply_markup=markup)

async def yonalish(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text

    if text not in ["Beshariqdan Toshkentga", "Toshkentdan Beshariqga"]:
        return await unknown_message(update, context)

    context.user_data["yonalish"] = text
    context.user_data["state"] = "yolovchi_2"

    markup = ReplyKeyboardMarkup(
        [["1 kishi", "2 kishi"], ["3 kishi", "4 kishi"], ["🔙 Ortga"]],
        resize_keyboard=True
    )
    await update.message.reply_text("👥 Necha kishi?", reply_markup=markup)

async def odam_soni(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text

    if text not in ["1 kishi", "2 kishi", "3 kishi", "4 kishi"]:
        return await unknown_message(update, context)

    context.user_data["odam_soni"] = text
    context.user_data["state"] = "yolovchi_tel"

    markup = ReplyKeyboardMarkup(
        [[KeyboardButton("📞 Raqamimni ulashish", request_contact=True)], ["🔙 Ortga"]],
        resize_keyboard=True
    )
    await update.message.reply_text(
        "📞 Telefon raqamingizni yuboring:\n\n"
        "• Tugmani bosib ulashing\n"
        "• Yoki qo'lda kiriting\n\n"
        "Namuna:\n"
        "+998901234567\n"
        "998901234567\n"
        "901234567",
        reply_markup=markup
    )

async def pochta(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["state"] = "pochta"
    markup = ReplyKeyboardMarkup([["🔙 Ortga"]], resize_keyboard=True)

    await update.message.reply_text(
        "📦 Pochta haqida ma'lumot yuboring.\n\nNamuna:\n"
        "Toshkentdan Beshariqga 20:00 da pochta bor.\nTel: +998786640555",
        reply_markup=markup
    )

async def kontakt_qabul(update: Update, context: ContextTypes.DEFAULT_TYPE):
    global BUYURTMA_ID

    state = context.user_data.get("state")
    name = update.effective_user.full_name
    user_id = update.effective_user.id
    USERS.add(user_id)
    save_user(user_id)

    if update.message.contact:
        raqam = update.message.contact.phone_number
        if not raqam.startswith("+"):
            raqam = "+998" + raqam[-9:]
    else:
        raqam = (update.message.text or "").strip()
        # Agar raqam + bilan boshlanmasa va faqat raqamlardan iborat bo'lsa, +998 qo'shamiz
        if not raqam.startswith("+") and raqam.replace(" ", "").isdigit():
            # Agar 9 ta raqam bo'lsa (masalan: 901234567)
            clean_raqam = raqam.replace(" ", "")
            if len(clean_raqam) == 9:
                raqam = "+998" + clean_raqam
            # Agar 12 ta raqam bo'lsa (masalan: 998901234567)
            elif len(clean_raqam) == 12 and clean_raqam.startswith("998"):
                raqam = "+" + clean_raqam

    # Haydovchi uchun qattiq tekshiruv
    if state == "haydovchi_telefon" and not raqam_tekshir(raqam):
        return await update.message.reply_text("❌ Raqam noto'g'ri!\nTo'g'ri format: +998901234567")
    
    # Yo'lovchi uchun yumshoq tekshiruv - kamida 9 ta raqam bo'lishi kerak
    if state == "yolovchi_tel":
        clean = raqam.replace("+", "").replace(" ", "").replace("-", "")
        if len(clean) < 9 or not clean.isdigit():
            return await update.message.reply_text(
                "❌ Raqam noto'g'ri!\n\n"
                "Namuna:\n"
                "+998901234567\n"
                "998901234567\n"
                "901234567"
            )

    if state == "haydovchi_telefon":
        # Haydovchi ma'lumotlarini to'plash
        ism = context.user_data.get("haydovchi_ism", "—")
        mashina = context.user_data.get("haydovchi_mashina", "—")
        raqam_mashina = context.user_data.get("haydovchi_raqam_mashina", "—")
        
        # MongoDB ga saqlash
        haydovchi_data = {
            "name": ism,
            "raqam": raqam,
            "mashina": mashina,
            "mashina_raqam": raqam_mashina
        }
        
        SHOFYORLAR[user_id] = haydovchi_data
        
        # PostgreSQL ga saqlash
        save_shofyor(user_id, ism, raqam, mashina, raqam_mashina)
        
        context.user_data.clear()
        
        xabar = (
            f"✅ Ro'yxatdan o'tdingiz!\n\n"
            f"👤 Ism: {ism}\n"
            f"🚗 Mashina: {mashina}\n"
            f"🔢 Raqam: {raqam_mashina}\n"
            f"📞 Telefon: {raqam}"
        )
        
        return await update.message.reply_text(xabar, reply_markup=asosiy_menyu())

    if state == "yolovchi_tel":
        yon = context.user_data.get("yonalish", "—")
        odam = context.user_data.get("odam_soni", "—")

        matn = (
            f"👤 Mijoz:\nIsm: {name}\n"
            f"Yo'nalish: {yon}\n"
            f"Odamlar: {odam}\n"
            f"📞 {raqam}"
        )

        current_time = datetime.now().strftime("%Y-%m-%d %H:%M")
        
        buyurtma_data = {
            "type": "taksi",
            "matn": matn,
            "time": current_time,
            "user_id": user_id,
            "user_name": name,
            "yonalish": yon,
            "odam_soni": odam,
            "telefon": raqam,
            "status": "yangi"
        }
        
        BUYURTMALAR[BUYURTMA_ID] = buyurtma_data
        save_buyurtma(BUYURTMA_ID, buyurtma_data)
        
        # Buyurtma tarixiga saqlash
        save_buyurtma_tarix(user_id, BUYURTMA_ID, buyurtma_data)

        # Shofyorlarga yuborish va bildirishnoma
        await yubor_shofyorlarga(context, BUYURTMA_ID, matn)
        
        # Yo'lovchiga tasdiqlash xabari
        await update.message.reply_text(
            f"✅ Buyurtma #{BUYURTMA_ID} yuborildi!\n\n"
            f"📍 {yon}\n"
            f"👥 {odam}\n\n"
            f"⏳ Shofyorlar ko'rib chiqmoqda...\n"
            f"Tez orada siz bilan bog'lanishadi!",
            reply_markup=asosiy_menyu()
        )
        
        BUYURTMA_ID += 1
        context.user_data.clear()
        return

    return await update.message.reply_text(
        "❌ Bu yerga faqat telefon raqamlarini yuboring yoki menyudan tanlang.",
        reply_markup=asosiy_menyu()
    )

async def text_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Universal text handler - barcha text xabarlarni boshqaradi"""
    global BUYURTMA_ID

    state = context.user_data.get("state")
    user_id = update.effective_user.id
    text = update.message.text
    
    USERS.add(user_id)
    save_user(user_id)

    # Haydovchi ism
    if state == "haydovchi_ism":
        return await haydovchi_ism_handler(update, context)
    
    # Haydovchi mashina
    elif state == "haydovchi_mashina":
        return await haydovchi_mashina_handler(update, context)
    
    # Haydovchi mashina raqami
    elif state == "haydovchi_raqam_mashina":
        return await haydovchi_raqam_mashina_handler(update, context)
    
    # Pochta
    elif state == "pochta":
        matn = (text or "").strip()
        if not matn:
            return await update.message.reply_text("📦 Iltimos, pochta ma'lumotini kiriting.")

        current_time = datetime.now().strftime("%Y-%m-%d %H:%M")
        user_name = update.effective_user.full_name
        
        buyurtma_data = {
            "type": "pochta",
            "matn": matn,
            "time": current_time,
            "user_id": user_id,
            "user_name": user_name,
            "status": "yangi"
        }
        
        BUYURTMALAR[BUYURTMA_ID] = buyurtma_data
        save_buyurtma(BUYURTMA_ID, buyurtma_data)

        POCHTA_LOG.append({
            "id": BUYURTMA_ID,
            "user": user_id,
            "user_name": user_name,
            "matn": matn,
            "time": current_time
        })
        save_pochta_log(BUYURTMA_ID, user_id, matn, current_time)

        await yubor_shofyorlarga(context, BUYURTMA_ID, matn)
        BUYURTMA_ID += 1
        context.user_data.clear()

        return await update.message.reply_text(
            f"📦 Pochta #{BUYURTMA_ID} yuborildi!\n\n"
            f"⏳ Shofyorlar ko'rib chiqmoqda...\n"
            f"Tez orada siz bilan bog'lanishadi!",
            reply_markup=asosiy_menyu()
        )

    # Agar hech qanday state bo'lmasa - keraksiz xabar
    return await update.message.reply_text(
        "❌ Noto'g'ri xabar!\n\n"
        "Iltimos, menyudan xizmat tanlang 👇",
        reply_markup=asosiy_menyu()
    )

async def yubor_shofyorlarga(context, buyurtma_id, matn):
    if not SHOFYORLAR:
        return await context.bot.send_message(ADMIN_CHAT_ID, "⚠ Shofyor yo'q — pochta yetkazib bo'lmayapti!")

    inline = InlineKeyboardMarkup(
        [[InlineKeyboardButton("🚗 Qabul qildim", callback_data=f"ok_{buyurtma_id}")]]
    )

    for chat_id, info in SHOFYORLAR.items():
        try:
            await context.bot.send_message(
                chat_id,
                f"📢 Buyurtma #{buyurtma_id}\n\n{matn}",
                reply_markup=inline
            )
        except Exception as e:
            logger.warning(f"Shofyor {chat_id} ga yuborishda xato: {e}")

async def shofyor_ok(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    buyurtma_id = int(query.data.replace("ok_", ""))

    if buyurtma_id not in BUYURTMALAR:
        return await query.edit_message_text("❌ Buyurtma topilmadi")

    if BUYURTMALAR[buyurtma_id].get("taken"):
        return await query.edit_message_text("❌ Bu buyurtma allaqachon olingan")

    taken_time = datetime.now().strftime("%Y-%m-%d %H:%M")
    shofyor_id = query.from_user.id
    shofyor_name = query.from_user.full_name
    
    BUYURTMALAR[buyurtma_id]["taken"] = shofyor_id
    BUYURTMALAR[buyurtma_id]["taken_time"] = taken_time
    BUYURTMALAR[buyurtma_id]["shofyor_name"] = shofyor_name
    BUYURTMALAR[buyurtma_id]["status"] = "qabul_qilindi"
    
    save_buyurtma(buyurtma_id, BUYURTMALAR[buyurtma_id])

    # Shofyor ma'lumotlarini olish
    shofyor_info = SHOFYORLAR.get(shofyor_id, {})
    shofyor_tel = shofyor_info.get("raqam", "—")
    shofyor_mashina = shofyor_info.get("mashina", "—")
    
    await query.edit_message_text(
        f"✅ Buyurtma qabul qilindi!\n\n"
        f"Mijoz bilan bog'laning:\n"
        f"📞 {BUYURTMALAR[buyurtma_id].get('telefon', '—')}"
    )

    # Yo'lovchiga bildirishnoma yuborish
    user_id = BUYURTMALAR[buyurtma_id].get("user_id")
    if user_id:
        try:
            await context.bot.send_message(
                user_id,
                f"🚗 Buyurtma #{buyurtma_id} qabul qilindi!\n\n"
                f"👤 Shofyor: {shofyor_name}\n"
                f"🚗 Mashina: {shofyor_mashina}\n"
                f"📞 Telefon: {shofyor_tel}\n\n"
                f"Shofyor siz bilan bog'lanadi!"
            )
        except Exception as e:
            logger.error(f"Yo'lovchiga xabar yuborishda xato: {e}")

    # Adminga xabar
    await context.bot.send_message(
        ADMIN_CHAT_ID,
        f"🚗 Buyurtma #{buyurtma_id} qabul qilindi!\n"
        f"Shofyor: {shofyor_name} (ID: {shofyor_id})"
    )

async def noto_gri_buyruq(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Noto'g'ri buyruqlar uchun javob"""
    try:
        await update.message.reply_text(
            "❌ Noto'g'ri xabar!\n\n"
            "Iltimos, menyudan xizmat tanlang 👇",
            reply_markup=asosiy_menyu()
        )
    except Exception:
        try:
            await context.bot.send_message(
                update.effective_chat.id, 
                "❌ Noto'g'ri xabar!\n\nIltimos, menyudan xizmat tanlang 👇"
            )
        except Exception:
            logger.exception("Fallback noto_gri_buyruq yuborishda xato")

async def ortga(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    await start(update, context)

async def boglanish(update: Update, context: ContextTypes.DEFAULT_TYPE):
    markup = ReplyKeyboardMarkup([["🔙 Ortga"]], resize_keyboard=True)

    await update.message.reply_text(
        "📞 Admin:\n📱 +998886307778\n🟦 @Taksi0070",
        reply_markup=markup
    )

async def unknown_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Keraksiz xabarlar uchun javob"""
    try:
        await update.message.reply_text(
            "❌ Noto'g'ri xabar!\n\n"
            "Iltimos, menyudan xizmat tanlang 👇",
            reply_markup=asosiy_menyu()
        )
    except Exception:
        try:
            await context.bot.send_message(
                update.effective_chat.id, 
                "❌ Noto'g'ri xabar!\n\nIltimos, menyudan xizmat tanlang 👇"
            )
        except Exception:
            logger.exception("unknown_message yuborishda xato")

# ==========================================================
# ADMIN PANEL
# ==========================================================

def admin_menyu():
    return ReplyKeyboardMarkup(
        [
            ["🚗 Shofyorlar", "➖ Shofyor o'chirish"],
            ["📦 Buyurtmalar", "👥 Userlar"],
            ["📮 Pochta loglar", "📊 Statistika"],
            ["📈 Haftalik Excel", "🗄 MongoDB Stats"],
            ["🗑 MongoDB Tozalash", "⬅ Ortga"]
        ],
        resize_keyboard=True
    )

async def adminpanel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    
    # Faqat 3 ta admin uchun
    if user_id not in ADMIN_IDS:
        return await update.message.reply_text("❌ Sizda admin huquqi yo'q!")
    
    await update.message.reply_text("🛠 Admin panel:", reply_markup=admin_menyu())

async def shofyor_ochirish(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not SHOFYORLAR:
        return await update.message.reply_text("🚗 Shofyor yo'q!")

    btns = []

    for cid, info in SHOFYORLAR.items():
        mashina = info.get('mashina', '—')
        btns.append([
            InlineKeyboardButton(
                f"{info['name']} – {mashina}",
                callback_data=f"del_{cid}"
            )
        ])

    await update.message.reply_text(
        "O'chirmoqchi bo'lgan shofyorni tanlang:",
        reply_markup=InlineKeyboardMarkup(btns)
    )

async def shofyor_del_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    cid = int(query.data.replace("del_", ""))

    if cid in SHOFYORLAR:
        del SHOFYORLAR[cid]
        delete_shofyor(cid)
        await query.edit_message_text("🗑 Shofyor o'chirildi!")
    else:
        await query.edit_message_text("❌ Shofyor topilmadi!")

async def drivers(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not SHOFYORLAR:
        return await update.message.reply_text("Shofyor yo'q!")

    msg = "🚗 Shofyorlar:\n\n"

    for cid, info in SHOFYORLAR.items():
        mashina = info.get('mashina', '—')
        mashina_raqam = info.get('mashina_raqam', '—')
        msg += (
            f"👤 {info['name']}\n"
            f"🚗 {mashina} ({mashina_raqam})\n"
            f"📞 {info['raqam']}\n"
            f"🆔 ID: {cid}\n\n"
        )

    await update.message.reply_text(msg)

async def orders(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not BUYURTMALAR:
        return await update.message.reply_text("Buyurtma yo'q!")

    msg = "📦 *Buyurtmalar:*\n\n"

    for id_, info in BUYURTMALAR.items():
        status = '✅ Olingan' if info.get('taken') else '⏳ Kutmoqda'
        time = info.get('time', '—')
        user_name = info.get('user_name', '—')
        buyurtma_type = info.get('type', '—')

        msg += f"#{id_} – {buyurtma_type}\n"
        msg += f"👤 Mijoz: {user_name}\n"
        
        # Agar taksi bo'lsa
        if buyurtma_type == 'taksi':
            yonalish = info.get('yonalish', '—')
            odam = info.get('odam_soni', '—')
            msg += f"📍 {yonalish} – {odam}\n"
        
        msg += f"📅 {time}\n"
        msg += f"📊 {status}\n"
        
        # Agar olingan bo'lsa - shofyor
        if info.get('taken'):
            shofyor_name = info.get('shofyor_name', '—')
            msg += f"🚗 Shofyor: {shofyor_name}\n"
        
        msg += "\n"

    await update.message.reply_text(msg)

async def statistikasi(update: Update, context: ContextTypes.DEFAULT_TYPE):
    total_users = len(USERS)
    total_shofyor = len(SHOFYORLAR)
    total_buyurtma = len(BUYURTMALAR)
    pochta_count = sum(1 for v in BUYURTMALAR.values() if v.get("type") == "pochta")

    recent = POCHTA_LOG[-5:][::-1]
    recent_text = ""

    if recent:
        for p in recent:
            uid = p["user"]
            t = p["time"]
            snippet = p["matn"].replace("\n", " ")[:80]

            recent_text += f"- ID:{p['id']} User:{uid} ({t})\n {snippet}\n"
    else:
        recent_text = "Hech qanday pochta yo'q."

    text = (
        f"📊 Statistika:\n\n"
        f"👤 Foydalanuvchilar: {total_users} ta\n"
        f"🚗 Shofyorlar ro'yxati: {total_shofyor} ta\n"
        f"📦 Umumiy buyurtmalar: {total_buyurtma} ta\n"
        f"✉️ Pochta: {pochta_count} ta\n\n"
        f"Oxirgi pochta (so'nggi 5):\n{recent_text}"
    )

    await update.message.reply_text(text)

async def db_shofyorlar(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """PostgreSQL dan shofyorlar ro'yxatini ko'rsatish"""
    # Vaqtincha admin tekshiruvi o'chirilgan - test uchun
    # if update.effective_user.id != ADMIN_CHAT_ID:
    #     return
    
    if not db_connected:
        return await update.message.reply_text("❌ Database ulanmagan!")
    
    try:
        conn = get_db()
        if not conn:
            return await update.message.reply_text("❌ Database ulanmagan!")
        
        cur = conn.cursor(cursor_factory=RealDictCursor)
        cur.execute("SELECT * FROM shofyorlar")
        shofyorlar = cur.fetchall()
        cur.close()
        return_db(conn)
        
        if not shofyorlar:
            return await update.message.reply_text("📂 Database da shofyorlar yo'q!")
        
        msg = f"🗄 PostgreSQL - Shofyorlar ({len(shofyorlar)} ta)\n\n"
        
        for shofyor in shofyorlar:
            msg += (
                f"👤 {shofyor.get('name', '—')}\n"
                f"🚗 {shofyor.get('mashina', '—')}\n"
                f"🔢 {shofyor.get('mashina_raqam', '—')}\n"
                f"📞 {shofyor.get('raqam', '—')}\n"
                f"🆔 Chat ID: {shofyor.get('chat_id', '—')}\n\n"
            )
        
        # Telegram xabar limiti 4096 belgi
        if len(msg) > 4000:
            chunks = [msg[i:i+4000] for i in range(0, len(msg), 4000)]
            for chunk in chunks:
                await update.message.reply_text(chunk)
        else:
            await update.message.reply_text(msg)
            
    except Exception as e:
        logger.error(f"MongoDB dan shofyorlarni olishda xato: {e}")
        await update.message.reply_text(f"❌ Xato: {e}")

async def db_buyurtmalar(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """PostgreSQL dan buyurtmalar ro'yxatini ko'rsatish"""
    # Vaqtincha admin tekshiruvi o'chirilgan - test uchun
    # if update.effective_user.id != ADMIN_CHAT_ID:
    #     return
    
    if not db_connected:
        return await update.message.reply_text("❌ Database ulanmagan!")
    
    try:
        conn = get_db()
        if not conn:
            return await update.message.reply_text("❌ Database ulanmagan!")
        
        cur = conn.cursor(cursor_factory=RealDictCursor)
        cur.execute("SELECT * FROM buyurtmalar ORDER BY buyurtma_id DESC LIMIT 20")
        buyurtmalar = cur.fetchall()
        cur.close()
        return_db(conn)
        
        if not buyurtmalar:
            return await update.message.reply_text("📂 Database da buyurtmalar yo'q!")
        
        msg = f"🗄 PostgreSQL - Buyurtmalar (oxirgi 20 ta)\n\n"
        
        for buyurtma in buyurtmalar:
            status = "✅ Olingan" if buyurtma.get('taken') else "⏳ Kutmoqda"
            buyurtma_type = buyurtma.get('type', '—')
            
            msg += f"📦 Buyurtma #{buyurtma.get('buyurtma_id', '—')}\n"
            msg += f"📋 Turi: {buyurtma_type}\n"
            
            # Foydalanuvchi ismi
            user_name = buyurtma.get('user_name', '—')
            msg += f"👤 Mijoz: {user_name}\n"
            
            # Agar taksi bo'lsa - yo'nalish va odamlar
            if buyurtma_type == 'taksi':
                yonalish = buyurtma.get('yonalish', '—')
                odam = buyurtma.get('odam_soni', '—')
                msg += f"📍 Yo'nalish: {yonalish}\n"
                msg += f"👥 Odamlar: {odam}\n"
            
            msg += f"📅 Vaqt: {buyurtma.get('time', '—')}\n"
            msg += f"📊 Status: {status}\n"
            
            # Agar olingan bo'lsa - shofyor ma'lumotlari
            if buyurtma.get('taken'):
                shofyor_name = buyurtma.get('shofyor_name', '—')
                msg += f"🚗 Shofyor: {shofyor_name}\n"
                msg += f"⏰ Qabul vaqti: {buyurtma.get('taken_time', '—')}\n"
            
            msg += "\n"
        
        if len(msg) > 4000:
            chunks = [msg[i:i+4000] for i in range(0, len(msg), 4000)]
            for chunk in chunks:
                await update.message.reply_text(chunk)
        else:
            await update.message.reply_text(msg)
            
    except Exception as e:
        logger.error(f"MongoDB dan buyurtmalarni olishda xato: {e}")
        await update.message.reply_text(f"❌ Xato: {e}")

async def db_users(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """MongoDB dan foydalanuvchilar ro'yxatini ko'rsatish"""
    # Vaqtincha admin tekshiruvi o'chirilgan - test uchun
    # if update.effective_user.id != ADMIN_CHAT_ID:
    #     return
    
    if not db_connected:
        return await update.message.reply_text("❌ Database ulanmagan!")
    
    try:
        conn = get_db()
        if not conn:
            return await update.message.reply_text("❌ Database ulanmagan!")
        
        cur = conn.cursor(cursor_factory=RealDictCursor)
        cur.execute("SELECT * FROM users")
        users = cur.fetchall()
        cur.close()
        return_db(conn)
        
        if not users:
            return await update.message.reply_text("📂 Database da foydalanuvchilar yo'q!")
        
        msg = f"🗄 PostgreSQL - Foydalanuvchilar ({len(users)} ta)\n\n"
        
        for i, user in enumerate(users, 1):
            msg += f"{i}. User ID: {user.get('user_id', '—')}\n"
        
        if len(msg) > 4000:
            chunks = [msg[i:i+4000] for i in range(0, len(msg), 4000)]
            for chunk in chunks:
                await update.message.reply_text(chunk)
        else:
            await update.message.reply_text(msg)
            
    except Exception as e:
        logger.error(f"MongoDB dan userlarni olishda xato: {e}")
        await update.message.reply_text(f"❌ Xato: {e}")

async def db_pochta(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """PostgreSQL dan pochta loglarini ko'rsatish"""
    # Vaqtincha admin tekshiruvi o'chirilgan - test uchun
    # if update.effective_user.id != ADMIN_CHAT_ID:
    #     return
    
    if not db_connected:
        return await update.message.reply_text("❌ Database ulanmagan!")
    
    try:
        conn = get_db()
        if not conn:
            return await update.message.reply_text("❌ Database ulanmagan!")
        
        cur = conn.cursor(cursor_factory=RealDictCursor)
        cur.execute("SELECT * FROM pochta_log ORDER BY buyurtma_id DESC LIMIT 10")
        pochta_logs = cur.fetchall()
        cur.close()
        return_db(conn)
        
        if not pochta_logs:
            return await update.message.reply_text("📂 Database da pochta loglar yo'q!")
        
        msg = f"🗄 PostgreSQL - Pochta Loglar (oxirgi 10 ta)\n\n"
        
        for pochta in pochta_logs:
            matn_snippet = pochta.get('matn', '—')[:100]
            user_name = pochta.get('user_name', '—')
            
            # Pochta buyurtmasini topish (shofyor ismini olish uchun)
            buyurtma_id = pochta.get('buyurtma_id')
            conn2 = get_db()
            buyurtma = None
            if conn2:
                cur2 = conn2.cursor(cursor_factory=RealDictCursor)
                cur2.execute("SELECT * FROM buyurtmalar WHERE buyurtma_id = %s", (buyurtma_id,))
                buyurtma = cur2.fetchone()
                cur2.close()
                return_db(conn2)
            
            msg += f"📦 Buyurtma #{buyurtma_id}\n"
            msg += f"👤 Mijoz: {user_name}\n"
            msg += f"📅 Vaqt: {pochta.get('time', '—')}\n"
            msg += f"📝 Matn: {matn_snippet}...\n"
            
            # Agar shofyor qabul qilgan bo'lsa
            if buyurtma and buyurtma.get('taken'):
                shofyor_name = buyurtma.get('shofyor_name', '—')
                msg += f"🚗 Shofyor: {shofyor_name}\n"
            
            msg += "\n"
        
        if len(msg) > 4000:
            chunks = [msg[i:i+4000] for i in range(0, len(msg), 4000)]
            for chunk in chunks:
                await update.message.reply_text(chunk)
        else:
            await update.message.reply_text(msg)
            
    except Exception as e:
        logger.error(f"MongoDB dan pochta loglarni olishda xato: {e}")
        await update.message.reply_text(f"❌ Xato: {e}")

async def db_stats(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """MongoDB statistikasi"""
    # Vaqtincha admin tekshiruvi o'chirilgan - test uchun
    # if update.effective_user.id != ADMIN_CHAT_ID:
    #     return
    
    if not db_connected:
        return await update.message.reply_text("❌ Database ulanmagan!")
    
    try:
        conn = get_db()
        if not conn:
            return await update.message.reply_text("❌ Database ulanmagan!")
        
        cur = conn.cursor()
        
        cur.execute("SELECT COUNT(*) FROM shofyorlar")
        shofyorlar_count = cur.fetchone()[0]
        
        cur.execute("SELECT COUNT(*) FROM buyurtmalar")
        buyurtmalar_count = cur.fetchone()[0]
        
        cur.execute("SELECT COUNT(*) FROM users")
        users_count = cur.fetchone()[0]
        
        cur.execute("SELECT COUNT(*) FROM pochta_log")
        pochta_count = cur.fetchone()[0]
        
        cur.execute("SELECT COUNT(*) FROM buyurtmalar WHERE taken IS NOT NULL")
        olingan = cur.fetchone()[0]
        kutayotgan = buyurtmalar_count - olingan
        
        cur.close()
        return_db(conn)
        
        msg = (
            f"📊 PostgreSQL Statistika\n\n"
            f"🗄 Database: neondb\n\n"
            f"📁 Jadvallar:\n"
            f"🚗 Shofyorlar: {shofyorlar_count} ta\n"
            f"📦 Buyurtmalar: {buyurtmalar_count} ta\n"
            f"   ├ ✅ Olingan: {olingan} ta\n"
            f"   └ ⏳ Kutayotgan: {kutayotgan} ta\n"
            f"👥 Users: {users_count} ta\n"
            f"📮 Pochta loglar: {pochta_count} ta\n"
        )
        
        await update.message.reply_text(msg)
            
    except Exception as e:
        logger.error(f"MongoDB statistikasini olishda xato: {e}")
        await update.message.reply_text(f"❌ Xato: {e}")

async def db_clear_all(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """PostgreSQL dagi BARCHA ma'lumotlarni o'chirish"""
    if not db_connected:
        return await update.message.reply_text("❌ Database ulanmagan!")
    
    # Tasdiqlash uchun inline keyboard
    keyboard = [
        [
            InlineKeyboardButton("✅ Ha, barchasini o'chir", callback_data="clear_all_confirm"),
            InlineKeyboardButton("❌ Yo'q, bekor qil", callback_data="clear_all_cancel")
        ]
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await update.message.reply_text(
        "⚠️ DIQQAT!\n\n"
        "Siz PostgreSQL dagi BARCHA ma'lumotlarni o'chirmoqchisiz:\n"
        "🚗 Shofyorlar\n"
        "📦 Buyurtmalar\n"
        "👥 Userlar\n"
        "📮 Pochta loglar\n\n"
        "Bu amalni qaytarib bo'lmaydi!\n"
        "Davom etasizmi?",
        reply_markup=reply_markup
    )

async def db_clear_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """PostgreSQL tozalash callback handler"""
    query = update.callback_query
    await query.answer()
    
    if query.data == "clear_all_cancel":
        await query.edit_message_text("❌ Bekor qilindi. Ma'lumotlar saqlanib qoldi.")
        return
    
    if query.data == "clear_all_confirm":
        if not db_connected:
            return await query.edit_message_text("❌ Database ulanmagan!")
        
        try:
            conn = get_db()
            if not conn:
                return await query.edit_message_text("❌ Database ulanmagan!")
            
            cur = conn.cursor()
            
            # Barcha jadvallarni tozalash
            cur.execute("SELECT COUNT(*) FROM shofyorlar")
            shofyorlar_count = cur.fetchone()[0]
            
            cur.execute("SELECT COUNT(*) FROM buyurtmalar")
            buyurtmalar_count = cur.fetchone()[0]
            
            cur.execute("SELECT COUNT(*) FROM users")
            users_count = cur.fetchone()[0]
            
            cur.execute("SELECT COUNT(*) FROM pochta_log")
            pochta_count = cur.fetchone()[0]
            
            # O'chirish
            cur.execute("DELETE FROM buyurtma_tarixi")
            cur.execute("DELETE FROM pochta_log")
            cur.execute("DELETE FROM buyurtmalar")
            cur.execute("DELETE FROM shofyorlar")
            cur.execute("DELETE FROM users")
            
            conn.commit()
            cur.close()
            return_db(conn)
            
            # Global o'zgaruvchilarni ham tozalash
            global SHOFYORLAR, BUYURTMALAR, USERS, POCHTA_LOG, BUYURTMA_ID
            SHOFYORLAR.clear()
            BUYURTMALAR.clear()
            USERS.clear()
            POCHTA_LOG.clear()
            BUYURTMA_ID = 1
            
            msg = (
                f"✅ PostgreSQL tozalandi!\n\n"
                f"🗑 O'chirilgan ma'lumotlar:\n"
                f"🚗 Shofyorlar: {shofyorlar_count} ta\n"
                f"📦 Buyurtmalar: {buyurtmalar_count} ta\n"
                f"👥 Userlar: {users_count} ta\n"
                f"📮 Pochta loglar: {pochta_count} ta\n"
            )
            
            await query.edit_message_text(msg)
            logger.info(f"PostgreSQL tozalandi: {shofyorlar_count} shofyor, {buyurtmalar_count} buyurtma")
            
        except Exception as e:
            logger.error(f"PostgreSQL ni tozalashda xato: {e}")
            await query.edit_message_text(f"❌ Xato: {e}")

async def db_clear_shofyorlar(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Faqat shofyorlarni o'chirish"""
    if not db_connected:
        return await update.message.reply_text("❌ Database ulanmagan!")
    
    try:
        conn = get_db()
        if not conn:
            return await update.message.reply_text("❌ Database ulanmagan!")
        
        cur = conn.cursor()
        cur.execute("SELECT COUNT(*) FROM shofyorlar")
        count = cur.fetchone()[0]
        
        cur.execute("DELETE FROM shofyorlar")
        conn.commit()
        cur.close()
        return_db(conn)
        
        SHOFYORLAR.clear()
        
        await update.message.reply_text(
            f"✅ Shofyorlar o'chirildi!\n"
            f"🗑 O'chirilgan: {count} ta"
        )
        logger.info(f"Shofyorlar o'chirildi: {count} ta")
        
    except Exception as e:
        logger.error(f"Shofyorlarni o'chirishda xato: {e}")
        await update.message.reply_text(f"❌ Xato: {e}")

async def db_clear_buyurtmalar(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Faqat buyurtmalarni o'chirish"""
    if not db_connected:
        return await update.message.reply_text("❌ Database ulanmagan!")
    
    try:
        conn = get_db()
        if not conn:
            return await update.message.reply_text("❌ Database ulanmagan!")
        
        cur = conn.cursor()
        cur.execute("SELECT COUNT(*) FROM buyurtmalar")
        count = cur.fetchone()[0]
        
        cur.execute("DELETE FROM buyurtma_tarixi")
        cur.execute("DELETE FROM buyurtmalar")
        conn.commit()
        cur.close()
        return_db(conn)
        
        BUYURTMALAR.clear()
        
        await update.message.reply_text(
            f"✅ Buyurtmalar o'chirildi!\n"
            f"🗑 O'chirilgan: {count} ta"
        )
        logger.info(f"Buyurtmalar o'chirildi: {count} ta")
        
    except Exception as e:
        logger.error(f"Buyurtmalarni o'chirishda xato: {e}")
        await update.message.reply_text(f"❌ Xato: {e}")

async def mening_buyurtmalarim(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Foydalanuvchining buyurtmalar tarixi"""
    user_id = update.effective_user.id
    
    if not db_connected:
        return await update.message.reply_text("❌ Database ulanmagan!")
    
    try:
        conn = get_db()
        if not conn:
            return await update.message.reply_text("❌ Database ulanmagan!")
        
        cur = conn.cursor(cursor_factory=RealDictCursor)
        cur.execute("""
            SELECT * FROM buyurtma_tarixi 
            WHERE user_id = %s 
            ORDER BY buyurtma_id DESC 
            LIMIT 10
        """, (user_id,))
        buyurtmalar = cur.fetchall()
        cur.close()
        return_db(conn)
        
        if not buyurtmalar:
            return await update.message.reply_text(
                "📝 Sizda hali buyurtmalar yo'q.\n\n"
                "Buyurtma berish uchun 👥 Yo'lovchi tugmasini bosing."
            )
        
        msg = f"📝 Mening buyurtmalarim (oxirgi 10 ta)\n\n"
        
        for buyurtma in buyurtmalar:
            buyurtma_id = buyurtma.get('buyurtma_id', '—')
            yonalish = buyurtma.get('yonalish', '—')
            odam = buyurtma.get('odam_soni', '—')
            status = buyurtma.get('status', 'yangi')
            time = buyurtma.get('time', '—')
            
            status_emoji = "✅" if status == "qabul_qilindi" else "⏳"
            
            msg += (
                f"{status_emoji} Buyurtma #{buyurtma_id}\n"
                f"📍 {yonalish}\n"
                f"👥 {odam}\n"
                f"📅 {time}\n\n"
            )
        
        await update.message.reply_text(msg)
            
    except Exception as e:
        logger.error(f"Buyurtmalar tarixini olishda xato: {e}")
        await update.message.reply_text(f"❌ Xato: {e}")

async def haftalik_statistika(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Haftalik statistikani Excel faylda yuborish"""
    user_id = update.effective_user.id
    
    # Faqat adminlar uchun (vaqtincha o'chirilgan - test uchun)
    # if user_id not in ADMIN_IDS:
    #     return await update.message.reply_text("❌ Bu funksiya faqat adminlar uchun!")
    
    if not db_connected:
        return await update.message.reply_text("❌ Database ulanmagan!")
    
    await update.message.reply_text("📊 Haftalik statistika tayyorlanmoqda...")
    
    try:
        # Oxirgi 7 kun
        bugun = datetime.now()
        hafta_oldin = bugun - timedelta(days=7)
        hafta_oldin_str = hafta_oldin.strftime("%Y-%m-%d")
        
        # Ma'lumotlarni yig'ish
        conn = get_db()
        if not conn:
            return await update.message.reply_text("❌ Database ulanmagan!")
        
        cur = conn.cursor(cursor_factory=RealDictCursor)
        
        # Buyurtmalar
        cur.execute("""
            SELECT * FROM buyurtmalar 
            WHERE time >= %s 
            ORDER BY buyurtma_id
        """, (hafta_oldin_str,))
        buyurtmalar = cur.fetchall()
        
        # Shofyorlar
        cur.execute("SELECT * FROM shofyorlar")
        yangi_shofyorlar = cur.fetchall()
        
        # Users
        cur.execute("SELECT * FROM users")
        yangi_users = cur.fetchall()
        
        cur.close()
        return_db(conn)
        
        # Excel yaratish
        wb = Workbook()
        
        # 1. Umumiy statistika
        ws1 = wb.active
        ws1.title = "Umumiy"
        
        # Sarlavha
        ws1['A1'] = "HAFTALIK STATISTIKA"
        ws1['A1'].font = Font(size=16, bold=True)
        ws1['A1'].alignment = Alignment(horizontal='center')
        ws1.merge_cells('A1:D1')
        
        ws1['A2'] = f"Davr: {hafta_oldin.strftime('%d.%m.%Y')} - {bugun.strftime('%d.%m.%Y')}"
        ws1['A2'].alignment = Alignment(horizontal='center')
        ws1.merge_cells('A2:D2')
        
        # Ma'lumotlar
        ws1['A4'] = "Ko'rsatkich"
        ws1['B4'] = "Soni"
        ws1['A4'].font = Font(bold=True)
        ws1['B4'].font = Font(bold=True)
        
        ws1['A5'] = "Jami buyurtmalar"
        ws1['B5'] = len(buyurtmalar)
        
        olingan = sum(1 for b in buyurtmalar if b.get('taken'))
        ws1['A6'] = "Qabul qilingan"
        ws1['B6'] = olingan
        
        ws1['A7'] = "Kutayotgan"
        ws1['B7'] = len(buyurtmalar) - olingan
        
        ws1['A8'] = "Jami shofyorlar"
        ws1['B8'] = len(yangi_shofyorlar)
        
        ws1['A9'] = "Jami foydalanuvchilar"
        ws1['B9'] = len(yangi_users)
        
        # 2. Buyurtmalar
        ws2 = wb.create_sheet("Buyurtmalar")
        
        headers = ["№", "ID", "Turi", "Yo'nalish", "Odamlar", "Telefon", "Status", "Vaqt"]
        for col, header in enumerate(headers, 1):
            cell = ws2.cell(1, col, header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="CCE5FF", end_color="CCE5FF", fill_type="solid")
        
        for idx, buyurtma in enumerate(buyurtmalar, 2):
            ws2.cell(idx, 1, idx-1)
            ws2.cell(idx, 2, buyurtma.get('buyurtma_id', '—'))
            ws2.cell(idx, 3, buyurtma.get('type', '—'))
            ws2.cell(idx, 4, buyurtma.get('yonalish', '—'))
            ws2.cell(idx, 5, buyurtma.get('odam_soni', '—'))
            ws2.cell(idx, 6, buyurtma.get('telefon', '—'))
            status = "Qabul qilindi" if buyurtma.get('taken') else "Kutmoqda"
            ws2.cell(idx, 7, status)
            ws2.cell(idx, 8, buyurtma.get('time', '—'))
        
        # 3. Shofyorlar
        ws3 = wb.create_sheet("Shofyorlar")
        
        headers = ["№", "Ism", "Mashina", "Raqam", "Telefon"]
        for col, header in enumerate(headers, 1):
            cell = ws3.cell(1, col, header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="CCE5FF", end_color="CCE5FF", fill_type="solid")
        
        for idx, shofyor in enumerate(yangi_shofyorlar, 2):
            ws3.cell(idx, 1, idx-1)
            ws3.cell(idx, 2, shofyor.get('name', '—'))
            ws3.cell(idx, 3, shofyor.get('mashina', '—'))
            ws3.cell(idx, 4, shofyor.get('mashina_raqam', '—'))
            ws3.cell(idx, 5, shofyor.get('raqam', '—'))
        
        # 4. Shofyorlar bo'yicha buyurtmalar
        ws4 = wb.create_sheet("Shofyor Statistikasi")
        
        headers = ["№", "Shofyor", "Buyurtma ID", "Turi", "Yo'nalish", "Qabul vaqti"]
        for col, header in enumerate(headers, 1):
            cell = ws4.cell(1, col, header)
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="FFE5CC", end_color="FFE5CC", fill_type="solid")
        
        # Shofyorlar bo'yicha buyurtmalarni guruhlash
        row_idx = 2
        for shofyor in yangi_shofyorlar:
            shofyor_name = shofyor.get('name', '—')
            chat_id = shofyor.get('chat_id')
            
            # Shu shofyorning buyurtmalarini topish
            shofyor_buyurtmalar = [b for b in buyurtmalar if b.get('taken') == chat_id]
            
            if shofyor_buyurtmalar:
                for buyurtma in shofyor_buyurtmalar:
                    ws4.cell(row_idx, 1, row_idx - 1)
                    ws4.cell(row_idx, 2, shofyor_name)
                    ws4.cell(row_idx, 3, buyurtma.get('buyurtma_id', '—'))
                    ws4.cell(row_idx, 4, buyurtma.get('type', '—'))
                    ws4.cell(row_idx, 5, buyurtma.get('yonalish', '—'))
                    ws4.cell(row_idx, 6, buyurtma.get('taken_time', '—'))
                    row_idx += 1
            else:
                # Agar buyurtma bo'lmasa
                ws4.cell(row_idx, 1, row_idx - 1)
                ws4.cell(row_idx, 2, shofyor_name)
                ws4.cell(row_idx, 3, "—")
                ws4.cell(row_idx, 4, "Buyurtma yo'q")
                ws4.cell(row_idx, 5, "—")
                ws4.cell(row_idx, 6, "—")
                row_idx += 1
        
        # Ustunlar kengligini sozlash
        for ws in [ws1, ws2, ws3, ws4]:
            for col_idx, column in enumerate(ws.columns, 1):
                max_length = 0
                for cell in column:
                    try:
                        # MergedCell ni o'tkazib yuborish
                        if hasattr(cell, 'value') and cell.value:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                column_letter = get_column_letter(col_idx)
                ws.column_dimensions[column_letter].width = adjusted_width
        
        # Faylni saqlash
        file_stream = io.BytesIO()
        wb.save(file_stream)
        file_stream.seek(0)
        
        # Yuborish
        filename = f"statistika_{bugun.strftime('%Y-%m-%d')}.xlsx"
        await update.message.reply_document(
            document=file_stream,
            filename=filename,
            caption=f"📊 Haftalik statistika\n📅 {hafta_oldin.strftime('%d.%m.%Y')} - {bugun.strftime('%d.%m.%Y')}"
        )
        
        logger.info(f"Haftalik statistika yuborildi: {user_id}")
        
    except Exception as e:
        logger.error(f"Haftalik statistika yaratishda xato: {e}")
        await update.message.reply_text(f"❌ Xato: {e}")

# ==========================================================
# MAIN
# ==========================================================

def main():
    # MongoDB dan ma'lumotlarni yuklash
    load_data_from_db()
    
    # Telegram request pool ni oshirish - tezroq ishlaydi
    request = HTTPXRequest(
        connection_pool_size=100,  # 10 dan 100 ga oshirdik
        connect_timeout=10.0,
        read_timeout=10.0
    )
    app = Application.builder().token(TOKEN).request(request).build()

    # Commands
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("myid", myid))
    app.add_handler(CommandHandler("adminpanel", adminpanel))

    # Admin
    app.add_handler(CommandHandler("drivers", drivers))
    app.add_handler(CommandHandler("orders", orders))
    app.add_handler(MessageHandler(filters.Regex("^📊 Statistika$"), statistikasi))
    
    # MongoDB komandalar
    app.add_handler(CommandHandler("db_shofyorlar", db_shofyorlar))
    app.add_handler(CommandHandler("db_buyurtmalar", db_buyurtmalar))
    app.add_handler(CommandHandler("db_users", db_users))
    app.add_handler(CommandHandler("db_pochta", db_pochta))
    app.add_handler(CommandHandler("db_stats", db_stats))
    app.add_handler(CommandHandler("db_clear_all", db_clear_all))
    app.add_handler(CommandHandler("db_clear_shofyorlar", db_clear_shofyorlar))
    app.add_handler(CommandHandler("db_clear_buyurtmalar", db_clear_buyurtmalar))
    
    # Admin panel tugmalari
    app.add_handler(MessageHandler(filters.Regex("^👥 Userlar$"), db_users))
    app.add_handler(MessageHandler(filters.Regex("^📮 Pochta loglar$"), db_pochta))
    app.add_handler(MessageHandler(filters.Regex("^🗄 MongoDB Stats$"), db_stats))
    app.add_handler(MessageHandler(filters.Regex("^🗑 MongoDB Tozalash$"), db_clear_all))

    # Admin panel tugmalari (text_handler dan OLDIN bo'lishi kerak!)
    app.add_handler(MessageHandler(filters.Regex("^🚗 Shofyorlar$"), drivers))
    app.add_handler(MessageHandler(filters.Regex("^➖ Shofyor o'chirish$"), shofyor_ochirish))
    app.add_handler(MessageHandler(filters.Regex("^📦 Buyurtmalar$"), orders))
    app.add_handler(MessageHandler(filters.Regex("^📈 Haftalik Excel$"), haftalik_statistika))
    app.add_handler(MessageHandler(filters.Regex("^⬅ Ortga$"), start))

    # Menu
    app.add_handler(MessageHandler(filters.Regex("^🚗 Haydovchi$"), haydovchi))
    app.add_handler(MessageHandler(filters.Regex("^👥 Yo'lovchi$"), yolovchi))
    app.add_handler(MessageHandler(filters.Regex("^📦 Pochta$"), pochta))
    app.add_handler(MessageHandler(filters.Regex("^📝 Mening buyurtmalarim$"), mening_buyurtmalarim))
    app.add_handler(MessageHandler(filters.Regex("^📞 Bog'lanish$"), boglanish))
    app.add_handler(MessageHandler(filters.Regex("^🔙 Ortga$"), ortga))
    app.add_handler(MessageHandler(filters.Regex("^🏠 Asosiy menyu$"), start))
    
    # Buyurtma tarixi komandasi
    app.add_handler(CommandHandler("buyurtmalarim", mening_buyurtmalarim))
    
    # Haftalik statistika komanda
    app.add_handler(CommandHandler("haftalik", haftalik_statistika))

    # Yo'lovchi oqimi
    app.add_handler(MessageHandler(filters.Regex("^(Beshariqdan Toshkentga|Toshkentdan Beshariqga)$"), yonalish))
    app.add_handler(MessageHandler(filters.Regex("^(1 kishi|2 kishi|3 kishi|4 kishi)$"), odam_soni))

    # Telefon (kontakt)
    app.add_handler(MessageHandler(filters.CONTACT | filters.Regex(r"^\+?\d+$"), kontakt_qabul))

    # Universal text handler - barcha text xabarlar uchun (ENG OXIRIDA!)
    app.add_handler(MessageHandler(filters.TEXT & (~filters.COMMAND), text_handler))

    # Callbacks
    app.add_handler(CallbackQueryHandler(shofyor_ok, pattern=r"^ok_"))
    app.add_handler(CallbackQueryHandler(shofyor_del_callback, pattern=r"^del_"))
    app.add_handler(CallbackQueryHandler(db_clear_callback, pattern=r"^clear_all_"))

    # Fallback - faqat TEXT bo'lmagan xabarlar uchun (rasm, video, va h.k.)
    app.add_handler(MessageHandler(~filters.TEXT & (~filters.COMMAND), unknown_message))

    print("✅ Bot ishga tushdi... MongoDB ulangan!")
    app.run_polling()


if __name__ == "__main__":
    main()

