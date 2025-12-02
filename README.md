# 🚖 Toshkent-Beshariq Taksi Bot

Telegram bot taksi va pochta xizmatlari uchun.

## 📋 Xususiyatlar

### 👥 Foydalanuvchilar uchun:
- 🚗 **Haydovchi ro'yxatdan o'tish** - Mashina va telefon raqam bilan
- 👥 **Yo'lovchi buyurtma berish** - Yo'nalish va odamlar soni
- 📦 **Pochta yuborish** - Pochta ma'lumotlarini yuborish
- 📝 **Buyurtmalar tarixi** - O'z buyurtmalaringizni ko'rish

### 🛠 Admin panel:
- 📊 **Statistika** - Umumiy ma'lumotlar
- 🚗 **Shofyorlar** - Ro'yxat va boshqarish
- 📦 **Buyurtmalar** - Barcha buyurtmalar
- 👥 **Userlar** - Foydalanuvchilar ro'yxati
- 📮 **Pochta loglar** - Pochta tarixi
- 📈 **Haftalik Excel** - Excel formatda statistika
- 🗄 **Database statistika** - PostgreSQL ma'lumotlari
- 🗑 **Ma'lumotlarni tozalash** - Database tozalash

## 🚀 O'rnatish

### 1. Kutubxonalarni o'rnatish
```bash
pip install -r requirements.txt
```

### 2. .env faylini sozlash
```env
TELEGRAM_TOKEN=your_bot_token
ADMIN_CHAT_ID=your_admin_id
DATABASE_URL=your_postgresql_url
```

### 3. Database jadvallarini yaratish
```bash
python create_tables.py
```

### 4. Botni ishga tushirish
```bash
python main_with_mongodb.py
```

## 📊 Database

PostgreSQL (Neon) ishlatiladi:
- **shofyorlar** - Haydovchilar ma'lumotlari
- **buyurtmalar** - Barcha buyurtmalar
- **users** - Foydalanuvchilar
- **pochta_log** - Pochta tarixi
- **buyurtma_tarixi** - Buyurtmalar tarixi

## ⚡ Optimizatsiya

- **Connection Pool** - PostgreSQL connection pool (1-20 connections)
- **Telegram Pool** - 100 ta parallel connection
- **Tez ishlash** - 5-10x tezroq database operatsiyalar

## 📝 Buyruqlar

- `/start` - Botni boshlash
- `/myid` - O'z ID ingizni ko'rish
- `/adminpanel` - Admin panel (faqat adminlar uchun)

## 👨‍💻 Muallif

Telegram: @Taksi0070

## 📄 Litsenziya

MIT License
