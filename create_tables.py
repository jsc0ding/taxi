import psycopg2
import os
from dotenv import load_dotenv

load_dotenv()
DATABASE_URL = os.getenv("DATABASE_URL")

conn = psycopg2.connect(DATABASE_URL)
cur = conn.cursor()

print("📊 Jadvallar yaratilmoqda...")

# 1. Shofyorlar jadvali
cur.execute("""
    CREATE TABLE IF NOT EXISTS shofyorlar (
        chat_id BIGINT PRIMARY KEY,
        name VARCHAR(255),
        raqam VARCHAR(20),
        mashina VARCHAR(100),
        mashina_raqam VARCHAR(20),
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
""")
print("✅ shofyorlar jadvali yaratildi")

# 2. Buyurtmalar jadvali
cur.execute("""
    CREATE TABLE IF NOT EXISTS buyurtmalar (
        buyurtma_id SERIAL PRIMARY KEY,
        type VARCHAR(20),
        matn TEXT,
        time VARCHAR(50),
        user_id BIGINT,
        user_name VARCHAR(255),
        yonalish VARCHAR(255),
        odam_soni VARCHAR(20),
        telefon VARCHAR(20),
        status VARCHAR(20),
        taken BIGINT,
        shofyor_name VARCHAR(255),
        taken_time VARCHAR(50)
    )
""")
print("✅ buyurtmalar jadvali yaratildi")

# 3. Users jadvali
cur.execute("""
    CREATE TABLE IF NOT EXISTS users (
        user_id BIGINT PRIMARY KEY,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
""")
print("✅ users jadvali yaratildi")

# 4. Pochta log jadvali
cur.execute("""
    CREATE TABLE IF NOT EXISTS pochta_log (
        id SERIAL PRIMARY KEY,
        buyurtma_id INTEGER,
        user_id BIGINT,
        user_name VARCHAR(255),
        matn TEXT,
        time VARCHAR(50)
    )
""")
print("✅ pochta_log jadvali yaratildi")

# 5. Buyurtma tarixi jadvali
cur.execute("""
    CREATE TABLE IF NOT EXISTS buyurtma_tarixi (
        id SERIAL PRIMARY KEY,
        user_id BIGINT,
        buyurtma_id INTEGER,
        type VARCHAR(20),
        yonalish VARCHAR(255),
        odam_soni VARCHAR(20),
        telefon VARCHAR(20),
        status VARCHAR(20),
        time VARCHAR(50)
    )
""")
print("✅ buyurtma_tarixi jadvali yaratildi")

conn.commit()
cur.close()
conn.close()

print("\n🎉 Barcha jadvallar muvaffaqiyatli yaratildi!")
