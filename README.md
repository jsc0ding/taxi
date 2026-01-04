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

## 🚀 O'rnatish

### 1. Kutubxonalarni o'rnatish
```bash
pip install -r requirements.txt
```

### 2. Database jadvallarini yaratish
```bash
python create_tables.py
```

### 3. Botni ishga tushirish
```bash
python main.py
```

## 📊 Database

PostgreSQL (Neon) ishlatiladi:
- **shofyorlar** - Haydovchilar ma'lumotlari
- **buyurtmalar** - Barcha buyurtmalar
- **users** - Foydalanuvchilar
- **pochta_log** - Pochta tarixi
- **buyurtma_tarixi** - Buyurtmalar tarixi

## 📝 Buyruqlar

### Foydalanuvchilar uchun:
- `/start` - Botni boshlash
- `/myid` - O'z ID ingizni ko'rish
- `/buyurtmalarim` - Buyurtmalar tarixi

### Adminlar uchun:
- `/adminpanel` - Admin panel
- `/drivers` - Shofyorlar ro'yxati
- `/orders` - Buyurtmalar ro'yxati
- `/haftalik` - Haftalik statistika (Excel)

## 👨‍💻 Muallif

Telegram: @Taksi0070
