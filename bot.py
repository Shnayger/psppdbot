# bot_enterprise_final.py
import os
import asyncioimport math
import sys
import json
import logging
import glob
import openpyxl
import smtplib
import pandas as pd
from datetime import datetime, timedelta, date
from typing import Optional, Dict, List, Any, Tuple
import hashlib
import imaplib
import email
from email.header import decode_header
import time
import io
import aiofiles
import csv

# Основные библиотеки
import aiosqlite
from aiogram import Bot, Dispatcher, Router, types, F
from aiogram.filters import Command, StateFilter
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.context import FSMContext
from aiogram.fsm.storage.memory import MemoryStorage
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from aiogram.types import (
    BufferedInputFile, Message, CallbackQuery,
    InlineKeyboardMarkup, InlineKeyboardButton,
    ReplyKeyboardMarkup, ReplyKeyboardRemove,
    KeyboardButton
)
from aiogram.utils.keyboard import InlineKeyboardBuilder, ReplyKeyboardBuilder

# Для сканирования (опционально)
try:
    from pyzbar.pyzbar import decode
    from PIL import Image
    import cv2
    import numpy as np
    HAS_SCANNER = True
except ImportError:
    HAS_SCANNER = False

# Настройка логирования
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('bot.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# Константы
ROLES = {
    "marker": "Маркировщик",
    "specialist": "Специалист", 
    "admin": "Администратор"
}

ORGANIZATIONS = [
    "Евроторг",
    "Алгоритм", 
    "Неоальянс",
    "Паритет СВ"
]

SPECIALIST_PASSWORDS = ["harebovv", "mamchenkor"]
EMAIL_CHECK_TIME = "22:00"  # Время проверки почты для отчетов

# Настройки почты (заполни своими данными)
EMAIL_SETTINGS = {
    "imap_server": "imap.gmail.com",
    "email": "psppdbot@gmail.com",
    "password": "svrayxyskhfwojxx",
    "folder": "INBOX",
    "attachment_extensions": [".xls", ".xlsm", ".csv", ".xlsx"]
}

# Пути
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, 'users.db')
REPORTS_DIR = os.path.join(BASE_DIR, 'reports')
SPECS_DIR = os.path.join(BASE_DIR, 'specs_archive')
os.makedirs(REPORTS_DIR, exist_ok=True)
os.makedirs(SPECS_DIR, exist_ok=True)
REPORTS_DIR = os.path.join(BASE_DIR, 'reports')
SPECS_DIR = os.path.join(BASE_DIR, 'specs_archive')
os.makedirs(REPORTS_DIR, exist_ok=True)
os.makedirs(SPECS_DIR, exist_ok=True)

# ==================== КОНФИГУРАЦИЯ ====================

def load_config():
    """Загрузка конфигурации"""
    config_path = os.path.join(BASE_DIR, 'config.json')
    default_config = {
        "bot_token": "",
        #"admin_ids": [385691644],
        "email_check_time": "22:00",
        "cache_max_age_hours": 24,
        "auto_download_reports": True,
        "check_specs_interval": 300,  # Проверка характеристик каждые 5 минут
        "check_reports_interval": 86400,  # Проверка отчетов раз в день
        "email_settings": EMAIL_SETTINGS
    }
    
    try:
        if os.path.exists(config_path):
            with open(config_path, 'r', encoding='utf-8') as f:
                config = json.load(f)
                default_config.update(config)
    except Exception as e:
        logger.error(f"Ошибка загрузки конфигурации: {e}")
    
    return default_config

config = load_config()

# Инициализация бота
bot = Bot(token=config["bot_token"])
storage = MemoryStorage()
dp = Dispatcher(storage=storage)
router = Router()
dp.include_router(router)

# ==================== КЭШ ДАННЫХ ====================

class DataCache:
    """Кэш данных для быстрого доступа"""
    
    _instance = None
    _reports_cache = {
        "uch1": None,
        "uch2": None,
        "total": None,
        "last_update": None,
        "last_email_check": None,
        "email_status": "Не проверялась",
        "last_specs_check": None,
        "specs_status": "Не проверялась"
    }
    
    def __new__(cls):
        if cls._instance is None:
            cls._instance = super().__new__(cls)
        return cls._instance
    
    @classmethod
    def get_report(cls, section: str) -> Optional[Dict]:
        """Получение отчета из кэша"""
        return cls._reports_cache.get(section)
    
    @classmethod
    def set_report(cls, section: str, data: Dict):
        """Сохранение отчета в кэш"""
        cls._reports_cache[section] = data
        cls._reports_cache["last_update"] = datetime.now()
    
    @classmethod
    def get_total_report(cls) -> Optional[Dict]:
        """Получение сводного отчета из кэш"""
        return cls._reports_cache.get("total")
    
    @classmethod
    def set_total_report(cls, data: Dict):
        """Сохранение сводного отчета в кэш"""
        cls._reports_cache["total"] = data
    
    @classmethod
    def is_cache_stale(cls, hours: int = 24) -> bool:
        """Проверка устаревания кэша"""
        if not cls._reports_cache["last_update"]:
            return True
        
        time_diff = (datetime.now() - cls._reports_cache["last_update"]).total_seconds()
        return time_diff > (hours * 3600)
    
    @classmethod
    def update_email_status(cls, status: str, check_time: datetime = None, check_type: str = "reports"):
        """Обновление статуса проверки почты"""
        if check_type == "reports":
            cls._reports_cache["email_status"] = status
            if check_time:
                cls._reports_cache["last_email_check"] = check_time
        else:
            cls._reports_cache["specs_status"] = status
            if check_time:
                cls._reports_cache["last_specs_check"] = check_time
    
    @classmethod
    def get_email_status(cls) -> str:
        """Получение статуса почты"""
        return cls._reports_cache.get("email_status", "Не проверялась")
    
    @classmethod
    def get_specs_status(cls) -> str:
        """Получение статуса характеристик"""
        return cls._reports_cache.get("specs_status", "Не проверялась")
    
    @classmethod
    def get_last_email_check(cls) -> Optional[datetime]:
        """Получение времени последней проверки почты"""
        return cls._reports_cache.get("last_email_check")

# ==================== БАЗА ДАННЫХ ====================

class Database:
    """Менеджер базы данных"""
    
    _connection = None
    
    @classmethod
    async def get_connection(cls):
        """Получение соединения с БД"""
        if cls._connection is None:
            cls._connection = await aiosqlite.connect(DB_PATH)
            await cls._initialize_db()
        return cls._connection
    
    @staticmethod
    async def _initialize_db():
        """Инициализация структуры БД"""
        conn = await Database.get_connection()
    
        # Таблица пользователей
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                telegram_id INTEGER UNIQUE NOT NULL,
                username TEXT,
                first_name TEXT NOT NULL,
                last_name TEXT NOT NULL,
                middle_name TEXT NOT NULL,
                organization TEXT NOT NULL,
                role TEXT NOT NULL,
                permissions TEXT DEFAULT '{}',
                registered_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                last_activity DATETIME DEFAULT CURRENT_TIMESTAMP
            )
        ''')
    
        # Таблица сканирований
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS scans (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                code_type TEXT NOT NULL,
                code_value TEXT NOT NULL,
                scanned_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (user_id) REFERENCES users (id) ON DELETE CASCADE
            )
        ''')
    
        # Таблица характеристик товаров
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS product_properties (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                product_code TEXT NOT NULL UNIQUE,
                name TEXT NOT NULL,
                quantity INTEGER DEFAULT 0,
                unit_weight REAL DEFAULT 0.0,
                secondary_packing TEXT,
                sticker_35_plus TEXT,
                sticker_35_minus_or_ukz TEXT,
                aggregation TEXT,
                flowers TEXT,
                coefficient REAL DEFAULT 1.0,
                alcohol BOOLEAN DEFAULT FALSE,
                ukz TEXT,
                only_ukz BOOLEAN DEFAULT FALSE,
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
            )
        ''')
    
        # Таблица кодов сборок
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS assembly_codes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                assembly_code TEXT NOT NULL,
                product_code TEXT NOT NULL,
                product_name TEXT NOT NULL,
                quantity INTEGER DEFAULT 0,
                quantity_in_package INTEGER DEFAULT 1,
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (product_code) REFERENCES product_properties (product_code) ON DELETE CASCADE
            )
        ''')
    
        # Таблица истории загрузки характеристик
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS specs_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                file_name TEXT NOT NULL,
                file_hash TEXT NOT NULL,
                processed_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                products_processed INTEGER DEFAULT 0,
                assemblies_processed INTEGER DEFAULT 0
            )
        ''')
    
        # Таблица для отчетов Участка 1
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS uch1_reports (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                product_code TEXT NOT NULL,
                product_name TEXT NOT NULL,
                quantity INTEGER DEFAULT 0,
                status TEXT NOT NULL,
                promo TEXT,
                received_date DATETIME DEFAULT CURRENT_TIMESTAMP,
                report_date TEXT
            )
        ''')
    
        # Таблица для отчетов Участка 2
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS uch2_reports (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                product_code TEXT NOT NULL,
                product_name TEXT NOT NULL,
                quantity INTEGER DEFAULT 0,
                status TEXT NOT NULL,
                promo TEXT,
                received_date DATETIME DEFAULT CURRENT_TIMESTAMP,
                report_date TEXT
            )
        ''')
    
        # Таблица истории загрузки отчетов
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS reports_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                section TEXT NOT NULL,
                file_name TEXT NOT NULL,
                file_hash TEXT NOT NULL,
                rows_processed INTEGER DEFAULT 0,
                processed_at DATETIME DEFAULT CURRENT_TIMESTAMP
            )
        ''')
    
        # Таблица операций маркировщиков
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS marker_operations (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                operation_date DATETIME DEFAULT CURRENT_TIMESTAMP,
                user_full_name TEXT NOT NULL,
                user_organization TEXT NOT NULL,
                product_code TEXT NOT NULL,
                product_name TEXT NOT NULL,
                product_quantity INTEGER DEFAULT 0,
                stickers_count INTEGER DEFAULT 0,
                marker_stickers_count INTEGER DEFAULT 0,
                assembly_code TEXT NOT NULL,
                telegram_id INTEGER NOT NULL,
                has_alcohol BOOLEAN DEFAULT FALSE,
                has_ukz BOOLEAN DEFAULT FALSE,
                only_ukz BOOLEAN DEFAULT FALSE,
                user_id INTEGER NOT NULL,
                FOREIGN KEY (user_id) REFERENCES users (id) ON DELETE CASCADE
            )
        ''')
    
        # Таблица почт пользователей
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS user_emails (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                telegram_id INTEGER UNIQUE NOT NULL,
                email TEXT NOT NULL,
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (telegram_id) REFERENCES users (telegram_id) ON DELETE CASCADE
            )
        ''')
        # Таблица заработной платы (только для Евроторг)        await conn.execute('''            CREATE TABLE IF NOT EXISTS salary_calculations (                id INTEGER PRIMARY KEY AUTOINCREMENT,                operation_id INTEGER NOT NULL,                calculation_date DATETIME DEFAULT CURRENT_TIMESTAMP,                user_full_name TEXT NOT NULL,                product_code TEXT NOT NULL,                product_name TEXT NOT NULL,                product_quantity INTEGER DEFAULT 0,                price_per_unit REAL DEFAULT 0.0,                product_payment REAL DEFAULT 0.0,                marker_stickers_count INTEGER DEFAULT 0,                marker_stickers_payment REAL DEFAULT 0.0,                total_payment REAL DEFAULT 0.0,                assembly_code TEXT NOT NULL,                operation_date DATETIME NOT NULL,                organization TEXT NOT NULL DEFAULT 'Евроторг',                FOREIGN KEY (operation_id) REFERENCES marker_operations (id) ON DELETE CASCADE            )        ''')    
        # Индексы для таблицы marker_operations
        await conn.execute('''
            CREATE UNIQUE INDEX IF NOT EXISTS idx_marker_operations_unique 
            ON marker_operations (assembly_code, product_code)
        ''')
    
        # Индекс для почт
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_user_emails_telegram ON user_emails (telegram_id)')
    
        # Остальные индексы
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_users_telegram_id ON users (telegram_id)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_users_role ON users (role)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_scans_user_date ON scans (user_id, scanned_at)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_product_properties_code ON product_properties (product_code)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_assembly_codes_assembly ON assembly_codes (assembly_code)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_assembly_codes_product ON assembly_codes (product_code)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_specs_history_hash ON specs_history (file_hash)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_marker_operations_date ON marker_operations (operation_date)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_marker_operations_user ON marker_operations (user_id)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_marker_operations_assembly ON marker_operations (assembly_code)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_marker_operations_product ON marker_operations (product_code)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_marker_operations_user_date ON marker_operations (user_id, operation_date)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_uch1_product_code ON uch1_reports (product_code)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_uch1_status ON uch1_reports (status)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_uch2_product_code ON uch2_reports (product_code)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_uch2_status ON uch2_reports (status)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_reports_history_section ON reports_history (section)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_reports_history_hash ON reports_history (file_hash)')
        # Индекс для таблицы зарплаты        await conn.execute('CREATE INDEX IF NOT EXISTS idx_salary_calculations_date ON salary_calculations (calculation_date)')        await conn.execute('CREATE INDEX IF NOT EXISTS idx_salary_calculations_user ON salary_calculations (user_full_name)')        await conn.execute('CREATE INDEX IF NOT EXISTS idx_salary_calculations_operation ON salary_calculations (operation_id)')        
        await conn.commit()
        logger.info("✅ База данных инициализирована")
    
    @staticmethod
    async def execute(query: str, params: tuple = ()):
        """Выполнение запроса"""
        conn = await Database.get_connection()
        async with conn.execute(query, params) as cursor:
            await conn.commit()
            return cursor
    
    @staticmethod
    async def fetch_one(query: str, params: tuple = ()):
        """Получение одной записи"""
        conn = await Database.get_connection()
        async with conn.execute(query, params) as cursor:
            return await cursor.fetchone()
    
    @staticmethod
    async def fetch_all(query: str, params: tuple = ()):
        """Получение всех записей"""
        conn = await Database.get_connection()
        async with conn.execute(query, params) as cursor:
            return await cursor.fetchall()
    
    @staticmethod
    async def close():
        """Закрытие соединения"""
        if Database._connection:
            await Database._connection.close()
            Database._connection = None


# ==================== УТИЛИТЫ ====================

def parse_sqlite_datetime(dt_str: str) -> datetime:
    """Парсинг datetime из SQLite"""
    if not dt_str:
        return datetime.now()
    
    try:
        formats = [
            '%Y-%m-%d %H:%M:%S.%f',
            '%Y-%m-%d %H:%M:%S',
            '%Y-%m-%d'
        ]
        
        for fmt in formats:
            try:
                return datetime.strptime(dt_str, fmt)
            except ValueError:
                continue
        
        return datetime.now()
    except Exception:
        return datetime.now()

def format_time_for_display(dt_str: str) -> str:
    """Форматирование времени для отображения"""
    if not dt_str:
        return "недавно"
    
    dt = parse_sqlite_datetime(dt_str)
    now = datetime.now()
    
    diff = (now - dt).total_seconds()
    
    if diff < 60:
        return "только что"
    elif diff < 3600:
        minutes = int(diff // 60)
        return f"{minutes} мин назад"
    elif diff < 86400:
        hours = int(diff // 3600)
        return f"{hours} ч назад"
    else:
        days = diff // 86400
        if days < 2:
            return "вчера"
        elif days < 7:
            return f"{int(days)} дн. назад"
        else:
            return dt.strftime('%d.%m.%Y %H:%M')

def format_time_short(dt: datetime) -> str:
    """Короткое форматирование времени"""
    return dt.strftime('%H:%M')

def calculate_file_hash(filepath: str) -> str:
    """Вычисление хеша файла для проверки дубликатов"""
    hash_md5 = hashlib.md5()
    with open(filepath, "rb") as f:
        for chunk in iter(lambda: f.read(4096), b""):
            hash_md5.update(chunk)
    return hash_md5.hexdigest()

# ==================== ОБРАБОТКА CSV ФАЙЛОВ ====================

class CSVProcessor:
    """Класс для обработки CSV файлов с характеристиками товаров"""
    
    @staticmethod
    def detect_delimiter(filepath: str) -> str:
        """Определение разделителя в CSV файле"""
        try:
            with open(filepath, 'r', encoding='utf-8-sig') as f:
                first_line = f.readline()
            
            # Подсчитываем разные разделители
            semicolon_count = first_line.count(';')
            comma_count = first_line.count(',')
            tab_count = first_line.count('\t')
            pipe_count = first_line.count('|')
            
            # Выбираем разделитель с максимальным количеством
            delimiters = {';': semicolon_count, ',': comma_count, '\t': tab_count, '|': pipe_count}
            max_delimiter = max(delimiters, key=delimiters.get)
            
            # Если нет разделителей, используем точку с запятой по умолчанию
            if delimiters[max_delimiter] == 0:
                return ';'
            
            return max_delimiter
        except:
            return ';'  # По умолчанию точка с запятой
    
    @staticmethod
    def detect_encoding(filepath: str) -> str:
        """Определение кодировки файла"""
        encodings = ['utf-8-sig', 'utf-8', 'cp1251', 'windows-1251', 'iso-8859-1']
        
        for encoding in encodings:
            try:
                with open(filepath, 'r', encoding=encoding) as f:
                    f.read(1024)
                return encoding
            except UnicodeDecodeError:
                continue
        
        return 'utf-8-sig'
    
    @staticmethod
    def clean_value(value, field_type: str = 'string'):
        """Очистка значения в зависимости от типа поля"""
        if pd.isna(value) or value is None:
            if field_type == 'int':
                return 0
            elif field_type == 'float':
                return 0.0
            elif field_type == 'bool':
                return False
            else:
                return None
        
        value_str = str(value).strip()
        
        # Убираем лишние кавычки
        value_str = value_str.strip('"').strip("'")
        
        if value_str in ["", "нет", "отсутствует", "-", "0", "null", "None"]:
            if field_type == 'int':
                return 0
            elif field_type == 'float':
                return 0.0
            elif field_type == 'bool':
                return False
            else:
                return None
        
        if field_type == 'int':
            try:
                # Удаляем все нецифровые символы
                cleaned = ''.join(c for c in value_str if c.isdigit() or c in ',.')
                if cleaned:
                    # Заменяем запятую на точку
                    cleaned = cleaned.replace(',', '.')
                    return int(float(cleaned))
            except:
                return 0
            return 0
        
        elif field_type == 'float':
            try:
                cleaned = ''.join(c for c in value_str if c.isdigit() or c in ',.-')
                if cleaned:
                    cleaned = cleaned.replace(',', '.')
                    return float(cleaned)
            except:
                return 0.0
            return 0.0
        
        elif field_type == 'bool':
            value_lower = value_str.lower()
            true_values = ['да', 'yes', 'true', '1', '✓', '+', 'д', 'y', 't', '+']
            return value_lower in true_values
        
        else:  # string
            return value_str if value_str else None

# ==================== МЕНЕДЖЕР ХАРАКТЕРИСТИК ТОВАРОВ ====================

class ProductManager:
    """Управление характеристиками товаров"""
    
    @staticmethod
    def normalize_columns(df: pd.DataFrame, sheet_type: str = 'products') -> pd.DataFrame:
        """Нормализация названий колонок"""
        if df.empty:
            return df
            
        column_mapping = {}
        
        for col in df.columns:
            if pd.isna(col):
                continue
                
            col_str = str(col).strip().lower()
            
            # ФИКС: заменяем некорректные символы
            col_str = ''.join(c for c in col_str if c.isprintable())
            
            if sheet_type == 'products':
                # Маппинг для товаров
                if any(x in col_str for x in ['код', 'code']) and any(x in col_str for x in ['товар', 'product']):
                    column_mapping[col] = 'Код товара'
                elif 'наимен' in col_str or 'name' in col_str:
                    column_mapping[col] = 'Наименование'
                elif 'кол-во' in col_str or 'количество' in col_str:
                    column_mapping[col] = 'Кол-во'
                elif any(x in col_str for x in ['вес', 'weight']) and any(x in col_str for x in ['ед', 'unit']):
                    column_mapping[col] = 'Вес ед.'
                elif any(x in col_str for x in ['упаковк', 'pack']) and any(x in col_str for x in ['2', 'second']):
                    column_mapping[col] = 'Гр. упаковка 2-го ур.'
                elif 'стикер' in col_str and '35+' in col_str:
                    column_mapping[col] = 'Стикер (35+)'
                elif 'стикер' in col_str and '35-' in col_str:
                    column_mapping[col] = 'Стикер (35-) или УКЗ'
                elif 'агрегац' in col_str or 'aggregat' in col_str:
                    column_mapping[col] = 'Агрегация'
                elif 'цвет' in col_str or 'flower' in col_str:
                    column_mapping[col] = 'Цветы'
                elif 'алкоголь' in col_str or 'alcohol' in col_str:
                    column_mapping[col] = 'Алкоголь'
                elif 'укз' in col_str and 'только' not in col_str:
                    column_mapping[col] = 'УКЗ'
                elif 'только' in col_str and 'укз' in col_str:
                    column_mapping[col] = 'Только УКЗ'
                elif 'коэф' in col_str or 'coeff' in col_str:
                    column_mapping[col] = 'Коэф.'
            
            else:  # assemblies
                # Маппинг для сборок
                if any(x in col_str for x in ['код', 'code']) and any(x in col_str for x in ['сборк', 'assembly']):
                    column_mapping[col] = 'Код сборки'
                elif any(x in col_str for x in ['код', 'code']) and any(x in col_str for x in ['товар', 'product']):
                    column_mapping[col] = 'Код товара'
                elif 'наимен' in col_str or 'name' in col_str:
                    column_mapping[col] = 'Наименование'
                elif 'кол-во' in col_str or 'количество' in col_str:
                    if any(x in col_str for x in ['упаковк', 'pack', 'package']):
                        column_mapping[col] = 'Кол-во в упаковке'
                    else:
                        column_mapping[col] = 'Кол-во'
        
        if column_mapping:
            df = df.rename(columns=column_mapping)
            # ФИКС: удаляем возможные дубликаты колонок после переименования
            df = df.loc[:, ~df.columns.duplicated()]
        
        return df
    
    @staticmethod
    async def process_products_csv(filepath: str, filename: str) -> Dict:
        """Обработка CSV файла с характеристиками товаров (Лист1.csv)"""
        try:
            # Проверяем хеш файла для избежания дубликатов
            file_hash = calculate_file_hash(filepath)
            
            # Проверяем, не обрабатывали ли мы уже этот файл
            existing = await Database.fetch_one(
                "SELECT id FROM specs_history WHERE file_hash = ?",
                (file_hash,)
            )
            
            if existing:
                logger.info(f"Файл {filename} (товары) уже был обработан ранее (дубликат)")
                return {
                    "status": "skipped",
                    "message": "Файл уже был обработан ранее",
                    "products_processed": 0,
                    "products_skipped": 0
                }
            
            # Читаем CSV файл с товарами
            encoding = CSVProcessor.detect_encoding(filepath)
            delimiter = CSVProcessor.detect_delimiter(filepath)
            
            logger.info(f"Чтение файла товаров: {filename}, кодировка: {encoding}, разделитель: {repr(delimiter)}")
            
            try:
                df = pd.read_csv(
                    filepath,
                    delimiter=delimiter,
                    encoding=encoding,
                    dtype=str,
                    on_bad_lines='skip',
                    engine='python',
                    skip_blank_lines=True,
                    quotechar='"'
                )
            except Exception as e:
                logger.error(f"Ошибка чтения CSV файла товаров: {e}")
                return {"status": "error", "message": f"Ошибка чтения файла: {str(e)}"}
            
            if df.empty:
                logger.warning(f"Файл товаров {filename} пуст или имеет неверный формат")
                return {"status": "error", "message": "Файл пуст или имеет неверный формат"}
            
            logger.info(f"Прочитано строк в файле товаров: {len(df)}")
            
            # Удаляем пустые строки
            df = df.dropna(how='all')
            logger.info(f"Строк после удаления пустых: {len(df)}")
            
            # Нормализуем названия колонок
            df = ProductManager.normalize_columns(df, 'products')
            logger.info(f"Колонки после нормализации: {list(df.columns)}")
            
            # Проверяем наличие обязательной колонки "Код товара"
            if 'Код товара' not in df.columns:
                logger.error(f"В файле {filename} отсутствует обязательная колонка 'Код товара'")
                logger.error(f"Доступные колонки: {list(df.columns)}")
                return {"status": "error", "message": "Отсутствует колонка 'Код товара'"}
            
            # Обрабатываем товары
            products_processed = 0
            products_skipped = 0
            
            for idx, row in df.iterrows():
                try:
                    # Получаем код товара
                    product_code = None
                    product_code_val = row.get('Код товара')
                    if product_code_val is not None and pd.notna(product_code_val):
                        product_code = CSVProcessor.clean_value(str(product_code_val), 'string')
                    
                    if not product_code or product_code == '' or product_code == ';':
                        products_skipped += 1
                        continue
                    
                    # Проверяем существование товара
                    existing_product = await Database.fetch_one(
                        "SELECT id FROM product_properties WHERE product_code = ?",
                        (product_code,)
                    )
                    
                    if existing_product:
                        # Пропускаем дубликат (не обновляем)
                        products_skipped += 1
                        continue
                    
                    # ФИКС: безопасный доступ к значениям с проверкой на None
                    def safe_get(row, column_name, default=None, value_type='string'):
                        if column_name in df.columns:
                            val = row.get(column_name)
                            if pd.isna(val) or val is None:
                                return default
                            return CSVProcessor.clean_value(str(val), value_type)
                        return default
                    
                    # Подготавливаем данные для нового товара
                    product_data = {
                        'product_code': product_code,
                        'name': safe_get(row, 'Наименование', 'Не указано', 'string'),
                        'quantity': safe_get(row, 'Кол-во', 0, 'int'),
                        'unit_weight': safe_get(row, 'Вес ед.', 0.0, 'float'),
                        'secondary_packing': safe_get(row, 'Гр. упаковка 2-го ур.', None, 'string'),
                        'sticker_35_plus': safe_get(row, 'Стикер (35+)', None, 'string'),
                        'sticker_35_minus_or_ukz': safe_get(row, 'Стикер (35-) или УКЗ', None, 'string'),
                        'aggregation': safe_get(row, 'Агрегация', None, 'string'),
                        'flowers': safe_get(row, 'Цветы', None, 'string'),
                        'alcohol': safe_get(row, 'Алкоголь', False, 'bool'),
                        'ukz': safe_get(row, 'УКЗ', None, 'string'),
                        'only_ukz': safe_get(row, 'Только УКЗ', False, 'bool'),
                        'coefficient': safe_get(row, 'Коэф.', 1.0, 'float')
                    }
                    
                    # Создаем новый товар
                    await Database.execute('''
                        INSERT INTO product_properties 
                        (product_code, name, quantity, unit_weight, secondary_packing,
                         sticker_35_plus, sticker_35_minus_or_ukz, aggregation, flowers,
                         alcohol, ukz, only_ukz, coefficient)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ''', (
                        product_data['product_code'],
                        product_data['name'],
                        product_data['quantity'],
                        product_data['unit_weight'],
                        product_data['secondary_packing'],
                        product_data['sticker_35_plus'],
                        product_data['sticker_35_minus_or_ukz'],
                        product_data['aggregation'],
                        product_data['flowers'],
                        product_data['alcohol'],
                        product_data['ukz'],
                        product_data['only_ukz'],
                        product_data['coefficient']
                    ))
                    
                    products_processed += 1
                    
                    if products_processed % 50 == 0:
                        logger.info(f"Обработано товаров: {products_processed}")
                    
                except Exception as e:
                    logger.error(f"Ошибка обработки товара на строке {idx}: {e}")
                    products_skipped += 1
                    continue
            
            # Сохраняем историю обработки
            await Database.execute('''
                INSERT INTO specs_history 
                (file_name, file_hash, products_processed, assemblies_processed)
                VALUES (?, ?, ?, ?)
            ''', (filename, file_hash, products_processed, 0))
            
            logger.info(f"✅ Обработан файл товаров {filename}: новых - {products_processed}, пропущено - {products_skipped}")
            
            return {
                "status": "success",
                "message": f"Добавлено новых товаров: {products_processed}, пропущено: {products_skipped}",
                "products_processed": products_processed,
                "products_skipped": products_skipped
            }
            
        except Exception as e:
            logger.error(f"Ошибка обработки CSV файла товаров: {e}", exc_info=True)
            return {
                "status": "error",
                "message": f"Ошибка обработки товаров: {str(e)}"
            }
    
    @staticmethod
    async def process_assemblies_csv(filepath: str, filename: str) -> Dict:
        """Обработка CSV файла с кодами сборок (Лист2.csv)"""
        try:
            # Проверяем хеш файла для избежания дубликатов
            file_hash = calculate_file_hash(filepath)
            
            # Проверяем, не обрабатывали ли мы уже этот файл
            existing = await Database.fetch_one(
                "SELECT id FROM specs_history WHERE file_hash = ?",
                (file_hash,)
            )
            
            if existing:
                logger.info(f"Файл {filename} (сборки) уже был обработан ранее (дубликат)")
                return {
                    "status": "skipped",
                    "message": "Файл уже был обработан ранее",
                    "assemblies_processed": 0,
                    "assemblies_skipped": 0
                }
            
            # Читаем CSV файл со сборками
            encoding = CSVProcessor.detect_encoding(filepath)
            delimiter = CSVProcessor.detect_delimiter(filepath)
            
            logger.info(f"Чтение файла сборок: {filename}, кодировка: {encoding}, разделитель: {repr(delimiter)}")
            
            try:
                df = pd.read_csv(
                    filepath,
                    delimiter=delimiter,
                    encoding=encoding,
                    dtype=str,
                    on_bad_lines='skip',
                    engine='python',
                    skip_blank_lines=True,
                    quotechar='"'
                )
            except Exception as e:
                logger.error(f"Ошибка чтения CSV файла сборок: {e}")
                return {"status": "error", "message": f"Ошибка чтения файла: {str(e)}"}
            
            if df.empty:
                logger.warning(f"Файл сборок {filename} пуст или имеет неверный формат")
                return {"status": "error", "message": "Файл пуст или имеет неверный формат"}
            
            logger.info(f"Прочитано строк в файле сборок: {len(df)}")
            
            # Удаляем пустые строки
            df = df.dropna(how='all')
            logger.info(f"Строк после удаления пустых: {len(df)}")
            
            # Нормализуем названия колонок
            df = ProductManager.normalize_columns(df, 'assemblies')
            logger.info(f"Колонки после нормализации: {list(df.columns)}")
            
            # Проверяем наличие обязательных колонок
            if 'Код сборки' not in df.columns or 'Код товара' not in df.columns:
                logger.error(f"В файле {filename} отсутствуют обязательные колонки")
                logger.error(f"Доступные колонки: {list(df.columns)}")
                return {"status": "error", "message": "Отсутствуют обязательные колонки 'Код сборки' или 'Код товара'"}
            
            # Обрабатываем сборки
            assemblies_processed = 0
            assemblies_skipped = 0
            
            for idx, row in df.iterrows():
                try:
                    # Получаем код сборки и код товара
                    assembly_code = None
                    product_code = None
                    
                    # Безопасный доступ через .get()
                    assembly_val = row.get('Код сборки')
                    if assembly_val is not None and pd.notna(assembly_val):
                        assembly_code = CSVProcessor.clean_value(str(assembly_val), 'string')
                    
                    product_val = row.get('Код товара')
                    if product_val is not None and pd.notna(product_val):
                        product_code = CSVProcessor.clean_value(str(product_val), 'string')
                    
                    # Пропускаем пустые строки
                    if not assembly_code or not product_code or assembly_code == '' or product_code == '' or assembly_code == ';':
                        assemblies_skipped += 1
                        continue
                    
                    # Проверяем существование сборки
                    existing_assembly = await Database.fetch_one(
                        "SELECT id FROM assembly_codes WHERE assembly_code = ? AND product_code = ?",
                        (assembly_code, product_code)
                    )
                    
                    if existing_assembly:
                        # Пропускаем дубликат
                        assemblies_skipped += 1
                        continue
                    
                    # ФИКС: безопасный доступ с проверкой колонок
                    def safe_get_assembly(row, column_name, default=None, value_type='string'):
                        if column_name in df.columns:
                            val = row.get(column_name)
                            if pd.isna(val) or val is None:
                                return default
                            return CSVProcessor.clean_value(str(val), value_type)
                        return default
                    
                    # Подготавливаем данные для новой сборки
                    assembly_data = {
                        'assembly_code': assembly_code,
                        'product_code': product_code,
                        'product_name': safe_get_assembly(row, 'Наименование', 'Не указано', 'string'),
                        'quantity': safe_get_assembly(row, 'Кол-во', 0, 'int'),
                        'quantity_in_package': safe_get_assembly(row, 'Кол-во в упаковке', 1, 'int')
                    }
                    
                    # Создаем новую сборку
                    await Database.execute('''
                        INSERT INTO assembly_codes 
                        (assembly_code, product_code, product_name, quantity, quantity_in_package)
                        VALUES (?, ?, ?, ?, ?)
                    ''', (
                        assembly_data['assembly_code'],
                        assembly_data['product_code'],
                        assembly_data['product_name'],
                        assembly_data['quantity'],
                        assembly_data['quantity_in_package']
                    ))
                    
                    assemblies_processed += 1
                    
                    if assemblies_processed % 50 == 0:
                        logger.info(f"Обработано сборок: {assemblies_processed}")
                    
                except Exception as e:
                    logger.error(f"Ошибка обработки сборки на строке {idx}: {e}")
                    assemblies_skipped += 1
                    continue
            
            # Сохраняем историю обработки
            await Database.execute('''
                INSERT INTO specs_history 
                (file_name, file_hash, products_processed, assemblies_processed)
                VALUES (?, ?, ?, ?)
            ''', (filename, file_hash, 0, assemblies_processed))
            
            logger.info(f"✅ Обработан файл сборок {filename}: новых - {assemblies_processed}, пропущено - {assemblies_skipped}")
            
            return {
                "status": "success",
                "message": f"Добавлено новых сборок: {assemblies_processed}, пропущено: {assemblies_skipped}",
                "assemblies_processed": assemblies_processed,
                "assemblies_skipped": assemblies_skipped
            }
            
        except Exception as e:
            logger.error(f"Ошибка обработки CSV файла сборок: {e}", exc_info=True)
            return {
                "status": "error",
                "message": f"Ошибка обработки сборок: {str(e)}"
            }
    
    @staticmethod
    async def process_csv_file(filepath: str, filename: str) -> Dict:
        """Обработка CSV файла (определяет тип автоматически)"""
        try:
            # Пытаемся определить тип файла по имени
            filename_lower = filename.lower()
            
            if "лист1" in filename_lower or "sheet1" in filename_lower or "товар" in filename_lower:
                return await ProductManager.process_products_csv(filepath, filename)
            elif "лист2" in filename_lower or "sheet2" in filename_lower or "сбор" in filename_lower:
                return await ProductManager.process_assemblies_csv(filepath, filename)
            else:
                # Пробуем определить по содержимому
                try:
                    # Читаем первые несколько строк
                    with open(filepath, 'r', encoding='utf-8-sig', errors='ignore') as f:
                        first_lines = f.read(5000)
                    
                    first_lines_lower = first_lines.lower()
                    
                    # Проверяем наличие ключевых слов
                    if "код сборки" in first_lines_lower and "код товара" in first_lines_lower:
                        return await ProductManager.process_assemblies_csv(filepath, filename)
                    elif "код товара" in first_lines_lower and "наименование" in first_lines_lower:
                        return await ProductManager.process_products_csv(filepath, filename)
                    else:
                        # По умолчанию считаем файлом товаров
                        return await ProductManager.process_products_csv(filepath, filename)
                        
                except Exception as read_error:
                    logger.error(f"Ошибка определения типа файла: {read_error}")
                    # По умолчанию считаем файлом товаров
                    return await ProductManager.process_products_csv(filepath, filename)
                    
        except Exception as e:
            logger.error(f"Ошибка определения типа файла: {e}", exc_info=True)
            return {"status": "error", "message": f"Не удалось определить тип файла: {str(e)}"}
    
    @staticmethod
    async def get_product_by_code(product_code: str) -> Optional[Dict]:
        """Получение товара по коду"""
        try:
            product = await Database.fetch_one('''
                SELECT * FROM product_properties WHERE product_code = ?
            ''', (product_code,))
            
            if product:
                columns = ['id', 'product_code', 'name', 'quantity', 'unit_weight',
                          'secondary_packing', 'sticker_35_plus', 'sticker_35_minus_or_ukz',
                          'aggregation', 'flowers', 'coefficient', 'alcohol', 'ukz',
                          'only_ukz', 'created_at', 'updated_at']
                
                product_dict = dict(zip(columns, product))
                
                # ПРЕОБРАЗУЕМ ЧИСЛА
                try:
                    product_dict['quantity'] = int(product_dict['quantity']) if product_dict['quantity'] is not None else 0
                except:
                    product_dict['quantity'] = 0
                
                try:
                    product_dict['unit_weight'] = float(product_dict['unit_weight']) if product_dict['unit_weight'] is not None else 0.0
                except:
                    product_dict['unit_weight'] = 0.0
                
                try:
                    product_dict['coefficient'] = float(product_dict['coefficient']) if product_dict['coefficient'] is not None else 1.0
                except:
                    product_dict['coefficient'] = 1.0
                
                # ПРЕОБРАЗУЕМ BOOLEAN
                if isinstance(product_dict['alcohol'], str):
                    product_dict['alcohol'] = product_dict['alcohol'].lower() in ['да', 'yes', 'true', '1', '+']
                
                if isinstance(product_dict['only_ukz'], str):
                    product_dict['only_ukz'] = product_dict['only_ukz'].lower() in ['да', 'yes', 'true', '1', '+']
                
                return product_dict
            
            return None
        except Exception as e:
            logger.error(f"Ошибка получения товара: {e}")
            return None
    
    @staticmethod
    async def search_products(search_term: str, limit: int = 20) -> List[Dict]:
        """Поиск товаров по названию или коду"""
        try:
            results = await Database.fetch_all('''
                SELECT product_code, name, quantity, unit_weight 
                FROM product_properties 
                WHERE name LIKE ? OR product_code LIKE ?
                ORDER BY name
                LIMIT ?
            ''', (f'%{search_term}%', f'%{search_term}%', limit))
            
            return [
                {
                    'product_code': row[0],
                    'name': row[1],
                    'quantity': row[2],
                    'unit_weight': row[3]
                }
                for row in results
            ]
        except Exception as e:
            logger.error(f"Ошибка поиска товаров: {e}")
            return []
    
    @staticmethod
    async def get_assembly_info(assembly_code: str) -> Optional[Dict]:
        """Получение информации о сборке"""
        try:
            logger.info(f"🔍 ПОИСК СБОРКИ: '{assembly_code}'")
            
            if not assembly_code:
                return None
            
            # Прямой поиск
            assemblies = await Database.fetch_all('''
                SELECT ac.*, pp.name as product_full_name, pp.unit_weight, pp.secondary_packing
                FROM assembly_codes ac
                LEFT JOIN product_properties pp ON ac.product_code = pp.product_code
                WHERE ac.assembly_code = ?
                ORDER BY ac.id
            ''', (assembly_code,))
            
            if not assemblies:
                logger.warning(f"❌ Сборка '{assembly_code}' не найдена")
                return None
            
            logger.info(f"✅ Найдено сборок: {len(assemblies)}")
            
            assembly_info = {
                'assembly_code': str(assemblies[0][1]),
                'products': [],
                'total_quantity': 0,
                'total_weight': 0.0
            }
            
            for assembly in assemblies:
                # ПРЕОБРАЗУЕМ В ЧИСЛА
                quantity = 0
                try:
                    quantity = int(assembly[4]) if assembly[4] is not None else 0
                except (ValueError, TypeError):
                    quantity = 0
                
                unit_weight = 0.0
                try:
                    unit_weight = float(assembly[7]) if assembly[7] is not None else 0.0
                except (ValueError, TypeError):
                    unit_weight = 0.0
                
                product_info = {
                    'product_code': assembly[2],
                    'product_name': assembly[3],
                    'quantity': quantity,
                    'quantity_in_package': int(assembly[5]) if assembly[5] is not None else 1,
                    'unit_weight': unit_weight,
                    'secondary_packing': assembly[8]
                }
                
                assembly_info['products'].append(product_info)
                assembly_info['total_quantity'] += quantity
                assembly_info['total_weight'] += quantity * unit_weight
            
            return assembly_info
            
        except Exception as e:
            logger.error(f"❌ Ошибка поиска сборки '{assembly_code}': {e}", exc_info=True)
            return None

    @staticmethod
    async def get_database_stats() -> Dict:
        """Получение статистики базы данных"""
        try:
            product_count = await Database.fetch_one("SELECT COUNT(*) FROM product_properties")
            assembly_count = await Database.fetch_one("SELECT COUNT(*) FROM assembly_codes")
            last_update = await Database.fetch_one(
                "SELECT updated_at FROM product_properties ORDER BY updated_at DESC LIMIT 1"
            )
            last_file = await Database.fetch_one(
                "SELECT file_name, processed_at FROM specs_history ORDER BY processed_at DESC LIMIT 1"
            )
            
            return {
                'product_count': product_count[0] if product_count else 0,
                'assembly_count': assembly_count[0] if assembly_count else 0,
                'last_update': last_update[0] if last_update else None,
                'last_file': {
                    'name': last_file[0] if last_file else None,
                    'date': last_file[1] if last_file else None
                }
            }
        except Exception as e:
            logger.error(f"Ошибка получения статистики БД: {e}")
            return {}

    @staticmethod
    def parse_assembly_code(scanned_code: str) -> Optional[str]:
        """Парсинг кода сборки из сканированного значения"""
        try:
            # Логируем исходный код
            logger.info(f"ПАРСИНГ НАЧАЛО: '{scanned_code}'")
            
            # Убираем все кроме цифр
            digits = ''.join(c for c in scanned_code if c.isdigit())
            
            if not digits:
                logger.warning(f"Нет цифр в коде: '{scanned_code}'")
                return None
            
            logger.info(f"После очистки цифр: '{digits}' (длина: {len(digits)})")
            
            # Если 8 цифр или меньше - возвращаем как есть
            if len(digits) <= 8:
                result = digits
                logger.info(f"Код <= 8 цифр, возвращаем: '{result}'")
                return result
            
            # Если больше 8 цифр, пробуем стандартные форматы
            
            # Формат 1: XX12345678X (11 цифр)
            if len(digits) == 11:
                result = digits[2:10]  # позиции 2-9
                logger.info(f"Формат 11 цифр, извлечено: '{result}'")
                return result
            
            # Формат 2: X12345678X (10 цифр)  
            if len(digits) == 10:
                result = digits[1:9]  # позиции 1-8
                logger.info(f"Формат 10 цифр, извлечено: '{result}'")
                return result
            
            # Формат 3: любые другие - пробуем найти 8 цифр подряд
            for i in range(len(digits) - 7):
                candidate = digits[i:i+8]
                # Проверяем что это разумный код (не начинается с многих нулей)
                if candidate.lstrip('0'):
                    logger.info(f"Найден 8-значный код в позиции {i}: '{candidate}'")
                    return candidate
            
            # Если не нашли 8 цифр подряд, берем первые 8
            result = digits[:8]
            logger.info(f"Взяты первые 8 цифр: '{result}'")
            return result
            
        except Exception as e:
            logger.error(f"ОШИБКА ПАРСИНГА кода '{scanned_code}': {e}")
            return None    @staticmethod    async def recalculate_marker_operations(product_code: str) -> bool:        """Перерасчет операций маркировщиков при изменении характеристик товара"""        try:            logger.info(f"🔁 Перерасчет операций для товара {product_code}")                        # Получаем обновленные характеристики товара            product = await ProductManager.get_product_by_code(product_code)            if not product:                logger.error(f"Товар {product_code} не найден")                return False                        # Получаем все операции с этим товаром            operations = await Database.fetch_all('''                SELECT id, product_quantity, product_name, assembly_code                FROM marker_operations                 WHERE product_code = ?            ''', (product_code,))                        if not operations:                logger.info(f"Нет операций для товара {product_code}")                return True                        updated_count = 0                        for op_id, old_quantity, old_name, assembly_code in operations:                try:                    # Рассчитываем новое количество стикеров                    coefficient = float(product.get('coefficient', 1.0))                    new_stickers_count = int(old_quantity * coefficient)                                        # Рассчитываем стикеры для маркировщика                    # Нужно получить количество в упаковке из assembly_codes                    assembly_info = await Database.fetch_one('''                        SELECT quantity_in_package                         FROM assembly_codes                         WHERE assembly_code = ? AND product_code = ?                    ''', (assembly_code, product_code))                                        quantity_in_package = 1                    if assembly_info and assembly_info[0]:                        quantity_in_package = assembly_info[0]                                        new_marker_stickers_count = int(old_quantity / quantity_in_package) if quantity_in_package > 0 else old_quantity                                        # Обновляем операцию                    await Database.execute('''                        UPDATE marker_operations                         SET stickers_count = ?,                            marker_stickers_count = ?,                            product_name = ?,                            has_alcohol = ?,                            has_ukz = ?,                            only_ukz = ?                        WHERE id = ?                    ''', (                        new_stickers_count,                        new_marker_stickers_count,                        product['name'],                        product['alcohol'],                        bool(product['ukz']),                        product['only_ukz'],                        op_id                    ))                                        updated_count += 1                                        if updated_count % 10 == 0:                        logger.info(f"Обновлено операций: {updated_count}")                                        except Exception as op_error:                    logger.error(f"Ошибка обновления операции {op_id}: {op_error}")                    continue                        logger.info(f"✅ Перерасчет завершен: обновлено {updated_count} операций для товара {product_code}")            return True                    except Exception as e:            logger.error(f"❌ Ошибка перерасчета операций для {product_code}: {e}")            return False            

async def generate_excel_report(start_date: date, end_date: date, organization: str = None, recipient: str = None) -> Tuple[str, Optional[bool]]:    """    Создает Excel-файл с данными.    Если organization = 'Евроторг', использует таблицу salary_calculations с расчетами зарплаты.    """    try:        # 1. Определяем какую таблицу использовать        if organization == "Евроторг":            # Используем таблицу зарплаты с полными расчетами            query = '''                SELECT calculation_date, user_full_name, product_code, product_name,                       product_quantity, price_per_unit, product_payment,                       marker_stickers_count, marker_stickers_payment, total_payment,                       assembly_code                FROM salary_calculations                WHERE DATE(calculation_date) >= ? AND DATE(calculation_date) <= ?                ORDER BY calculation_date DESC            '''            params = [start_date.isoformat(), end_date.isoformat()]                        headers = ["Дата расчета", "ФИО сотрудника", "Код товара",                       "Наименование товара", "Количество", "Расценка (руб/шт)",                       "Оплата за товар (руб)", "Стикеров маркировщика",                       "Оплата за стикеры (руб)", "ВСЕГО к оплате (руб)", "Код сборки"]        else:            # Используем обычную таблицу операций (для всех организаций)            query = '''                SELECT mo.operation_date, mo.user_full_name, mo.user_organization,                       mo.product_code, mo.product_name, mo.product_quantity,                       mo.stickers_count, mo.marker_stickers_count, mo.assembly_code                FROM marker_operations mo                WHERE DATE(mo.operation_date) >= ? AND DATE(mo.operation_date) <= ?            '''            params = [start_date.isoformat(), end_date.isoformat()]                        if organization and organization != "Все":                query += " AND mo.user_organization = ?"                params.append(organization)                        query += " ORDER BY mo.operation_date DESC"            headers = ["Дата и время", "ФИО сотрудника", "Организация", "Код товара",                      "Наименование товара", "Количество", "Стикеры",                       "Стикеры (Марк.)", "Код сборки"]
        params = [start_date.isoformat(), end_date.isoformat()]

        if organization and organization != "Все":
            query += " AND mo.user_organization = ?"
            params.append(organization)

        query += " ORDER BY mo.operation_date DESC"
        operations = await Database.fetch_all(query, tuple(params))
        
        # 2. Создание книги Excel
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Отчет по операциям"

        # Стили для заголовков
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center")
        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                             top=Side(style='thin'), bottom=Side(style='thin'))

        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border

        # 4. Заполнение данными или сообщением об отсутствии данных
        if operations:
            for row_num, op in enumerate(operations, 2):
                op_date = parse_sqlite_datetime(op[0]).strftime('%d.%m.%Y %H:%M') if op[0] else 'N/A'
                ws.cell(row=row_num, column=1, value=op_date)
                ws.cell(row=row_num, column=2, value=op[1])
                ws.cell(row=row_num, column=3, value=op[2])
                ws.cell(row=row_num, column=4, value=op[3])
                ws.cell(row=row_num, column=5, value=op[4])
                ws.cell(row=row_num, column=6, value=op[5])
                ws.cell(row=row_num, column=7, value=op[6])
                ws.cell(row=row_num, column=8, value=op[7])
                ws.cell(row=row_num, column=9, value=op[8])

            # 5. Добавление строки итогов
            total_row = len(operations) + 3
            ws.cell(row=total_row, column=5, value="ВСЕГО:").font = Font(bold=True)
            ws.cell(row=total_row, column=6, value=sum(op[5] for op in operations)).font = Font(bold=True)
            ws.cell(row=total_row, column=7, value=sum(op[6] for op in operations)).font = Font(bold=True)
            ws.cell(row=total_row, column=8, value=sum(op[7] for op in operations)).font = Font(bold=True)
        else:
            # Если нет данных - сообщение в отчете
            ws.cell(row=3, column=1, value="Нет данных за указанный период").font = Font(bold=True, color="FF0000")
            ws.merge_cells('A3:I3')
            cell = ws.cell(row=3, column=1)
            cell.alignment = Alignment(horizontal="center")

        # 6. Настройка ширины столбцов
        column_widths = [20, 25, 15, 12, 40, 12, 12, 18, 15]
        for i, width in enumerate(column_widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width

        # 7. Сохранение файла
        os.makedirs('excel_reports', exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"excel_reports/report_{start_date.strftime('%Y%m%d')}_{end_date.strftime('%Y%m%d')}_{timestamp}.xlsx"
        wb.save(filename)
        
        logger.info(f"✅ Отчет создан: {filename}")
        
        # 8. Если указан получатель - отправляем на почту
        if recipient:
            logger.info(f"📧 Отправка отчета на почту: {recipient}")
            success = await send_email_with_report(filename, recipient)
            return filename, success
        else:
            return filename, None
        
    except Exception as e:
        logger.error(f"❌ Ошибка создания отчета: {e}")
        raise
async def get_grouped_employee_stats(start_date: date, end_date: date, organization: str = None):    """Получение сгруппированной статистики по сотрудникам"""    try:        query = '''            SELECT                 DATE(operation_date) as stat_date,                user_full_name,                user_organization,                SUM(product_quantity) as total_products,                SUM(stickers_count) as total_stickers_count,                SUM(marker_stickers_count) as total_marker_stickers,                SUM(CASE WHEN has_alcohol = 1 THEN stickers_count ELSE 0 END) as alcohol_stickers_raw,                SUM(CASE WHEN has_ukz = 1 AND only_ukz = 0 THEN stickers_count ELSE 0 END) as ukz_stickers_raw,                SUM(CASE WHEN only_ukz = 1 THEN stickers_count ELSE 0 END) as only_ukz_stickers_raw            FROM marker_operations            WHERE DATE(operation_date) >= ? AND DATE(operation_date) <= ?        '''        params = [start_date.isoformat(), end_date.isoformat()]                if organization and organization != "Все":            query += " AND user_organization = ?"            params.append(organization)                query += '''            GROUP BY DATE(operation_date), user_full_name, user_organization            ORDER BY stat_date DESC, user_organization, user_full_name        '''                raw_data = await Database.fetch_all(query, tuple(params))                grouped_stats = []        for row in raw_data:            stat_date, user_name, user_org, total_products, stickers_count, marker_stickers, alcohol_raw, ukz_raw, only_ukz_raw = row                        # Преобразуем None в 0            total_products = total_products or 0            stickers_count = stickers_count or 0            marker_stickers = marker_stickers or 0            alcohol_raw = alcohol_raw or 0            ukz_raw = ukz_raw or 0            only_ukz_raw = only_ukz_raw or 0                        total_stickers = stickers_count + marker_stickers                        if user_org in ["Евроторг", "Алгоритм"]:                # Для Евроторг и Алгоритм все стикеры обычные                regular = total_stickers                alcohol = 0                ukz = 0                            elif user_org in ["Неоальянс", "Паритет СВ"]:                # Для Неоальянс и Паритет СВ сложный расчет                if only_ukz_raw > 0:                    # Только УКЗ                    ukz = only_ukz_raw                    regular = marker_stickers                    alcohol = 0                elif ukz_raw > 0:                    # УКЗ товар (делим пополам)                    ukz = ukz_raw / 2                    regular = (ukz_raw / 2) + marker_stickers                    alcohol = 0                elif alcohol_raw > 0:                    # Алкоголь                    alcohol = alcohol_raw                    regular = marker_stickers                    ukz = 0                else:                    # Обычный товар                    regular = total_stickers                    alcohol = 0                    ukz = 0            else:                # Для других организаций (если появятся)                regular = total_stickers                alcohol = 0                ukz = 0                        grouped_stats.append({                'stat_date': stat_date,                'user_name': user_name,                'organization': user_org,                'total_products': total_products,                'total_stickers': total_stickers,                'regular_stickers': regular,                'alcohol_stickers': alcohol,                'ukz_stickers': ukz            })                return grouped_stats            except Exception as e:        logger.error(f"❌ Ошибка получения статистики по сотрудникам: {e}")        return []async def generate_employee_excel_report(start_date: date, end_date: date, organization: str = None):    """Генерация Excel-отчета по сотрудникам"""    try:        # Получаем сгруппированные данные        stats = await get_grouped_employee_stats(start_date, end_date, organization)                if not stats:            raise ValueError("Нет данных за указанный период")                # Создаем Excel файл        wb = openpyxl.Workbook()        ws = wb.active        ws.title = "Отчет по сотрудникам"                # Стили        header_font = Font(bold=True, color="FFFFFF")        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")        header_alignment = Alignment(horizontal="center", vertical="center")                # Заголовки        headers = ["Дата", "ФИО сотрудника", "Организация", "Кол-во товара",                   "Всего стикеров", "Обычные стикеры", "Алкогольные стикеры", "УКЗ стикеры"]                for col_num, header in enumerate(headers, 1):            cell = ws.cell(row=1, column=col_num, value=header)            cell.font = header_font            cell.fill = header_fill            cell.alignment = header_alignment                # Данные        for row_num, stat in enumerate(stats, 2):            ws.cell(row=row_num, column=1, value=stat['stat_date'])            ws.cell(row=row_num, column=2, value=stat['user_name'])            ws.cell(row=row_num, column=3, value=stat['organization'])            ws.cell(row=row_num, column=4, value=stat['total_products'])            ws.cell(row=row_num, column=5, value=stat['total_stickers'])            ws.cell(row=row_num, column=6, value=stat['regular_stickers'])            ws.cell(row=row_num, column=7, value=stat['alcohol_stickers'])            ws.cell(row=row_num, column=8, value=stat['ukz_stickers'])                # Итоговая строка        total_row = len(stats) + 3        ws.cell(row=total_row, column=1, value="ИТОГО:").font = Font(bold=True)        ws.cell(row=total_row, column=4, value=sum(s['total_products'] for s in stats)).font = Font(bold=True)        ws.cell(row=total_row, column=5, value=sum(s['total_stickers'] for s in stats)).font = Font(bold=True)        ws.cell(row=total_row, column=6, value=sum(s['regular_stickers'] for s in stats)).font = Font(bold=True)        ws.cell(row=total_row, column=7, value=sum(s['alcohol_stickers'] for s in stats)).font = Font(bold=True)        ws.cell(row=total_row, column=8, value=sum(s['ukz_stickers'] for s in stats)).font = Font(bold=True)                # Автонастройка ширины колонок        column_widths = [12, 25, 15, 12, 12, 12, 12, 12]        for i, width in enumerate(column_widths, 1):            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width                # Сохранение файла        os.makedirs('employee_reports', exist_ok=True)        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")        filename = f"employee_reports/employees_{start_date.strftime('%Y%m%d')}_{end_date.strftime('%Y%m%d')}_{timestamp}.xlsx"                wb.save(filename)        logger.info(f"✅ Отчет по сотрудникам создан: {filename}")        return filename            except Exception as e:        logger.error(f"❌ Ошибка создания отчета по сотрудникам: {e}", exc_info=True)        raise
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

async def send_email_with_report(filepath: str, recipient: str) -> bool:    """Отправляет отчет по email"""    try:        logger.info(f"📧 НАЧАЛО отправки отчета: {filepath} на {recipient}")                # Проверяем существует ли файл        if not os.path.exists(filepath):            logger.error(f"❌ Файл не найден: {filepath}")            logger.error(f"❌ Текущая директория: {os.getcwd()}")            logger.error(f"❌ Файлы в uch_reports: {os.listdir('uch_reports')}")            return False                    email_settings = config.get("email_settings", EMAIL_SETTINGS)        sender_email = email_settings.get("email")        sender_password = email_settings.get("password")                if not sender_email or not sender_password:            logger.error("❌ Не указаны настройки почты в config.json")            return False                # Получаем имя файла        filename = os.path.basename(filepath)                # Определяем тип отчета        if "uch1" in filename.lower():            report_type = "Участок 1"        elif "uch2" in filename.lower():            report_type = "Участок 2"        elif "summary" in filename.lower():            report_type = "Сводный"        else:            report_type = "Отчет"                # Создаем письмо        msg = MIMEMultipart()        msg['From'] = sender_email        msg['To'] = recipient        msg['Subject'] = f"Отчет маркировки {report_type} от {datetime.now().strftime('%d.%m.%Y')}"                # Текст письма        body = f"""        <html>          <body>            <p>Добрый день!</p>            <p>Во вложении к этому письму находится детальный отчет по маркировке.</p>            <p><strong>Тип отчета:</strong> {report_type}</p>            <p><strong>Дата формирования:</strong> {datetime.now().strftime('%d.%m.%Y %H:%M')}</p>            <br>            <p><em>Это письмо сгенерировано автоматически системой учета маркировки.</em></p>            <p><em>Пожалуйста, не отвечайте на это письмо.</em></p>          </body>        </html>        """        msg.attach(MIMEText(body, 'html'))                # Прикрепление файла        logger.info(f"📧 Прикрепляю файл: {filename}")        with open(filepath, "rb") as attachment:            part = MIMEBase("application", "octet-stream")            part.set_payload(attachment.read())                encoders.encode_base64(part)                # Устанавливаем заголовки        part.add_header(            "Content-Disposition",            f"attachment; filename={filename}",        )        part.add_header(            "Content-Type",            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"        )                msg.attach(part)                # Отправка через SMTP        try:            # Способ 1: SMTP_SSL с портом 465            logger.info("📧 Пробую SMTP_SSL порт 465...")            with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30) as server:                logger.info("📧 Подключение успешно, авторизуюсь...")                server.login(sender_email, sender_password)                logger.info("📧 Авторизация успешна, отправляю письмо...")                server.send_message(msg)                logger.info(f"✅ Письмо успешно отправлено на {recipient}")                return True                        except Exception as e1:            logger.warning(f"⚠️ Способ 1 не сработал: {e1}")                        # Способ 2: STARTTLS с портом 587            logger.info("📧 Пробую STARTTLS порт 587...")            try:                with smtplib.SMTP("smtp.gmail.com", 587, timeout=30) as server:                    logger.info("📧 Подключение успешно, начинаю TLS...")                    server.starttls()                    logger.info("📧 TLS успешно, авторизуюсь...")                    server.login(sender_email, sender_password)                    logger.info("📧 Авторизация успешна, отправляю письмо...")                    server.send_message(msg)                    logger.info(f"✅ Письмо успешно отправлено на {recipient}")                    return True            except Exception as e2:                logger.error(f"❌ Способ 2 не сработал: {e2}")                return False            except Exception as e:        logger.error(f"❌ Критическая ошибка в send_email_with_report: {e}", exc_info=True)        return False

async def generate_marker_html_report(telegram_id: int, start_date: date, end_date: date) -> str:
    """
    Генерирует HTML-отчет по операциям маркировщика за период.
    Возвращает путь к созданному файлу.
    """
    try:
        # 1. Получаем пользователя
        user = await UserManager.get_user(telegram_id)
        if not user:
            raise ValueError("Пользователь не найден")
        
        # 2. Получаем данные операций за период
        operations = await Database.fetch_all('''
            SELECT operation_date, product_code, product_name, product_quantity,
                   stickers_count, marker_stickers_count, assembly_code
            FROM marker_operations
            WHERE telegram_id = ? 
              AND DATE(operation_date) >= ? 
              AND DATE(operation_date) <= ?
            ORDER BY operation_date DESC
        ''', (telegram_id, start_date.isoformat(), end_date.isoformat()))
        
        if not operations:
            raise ValueError("Нет операций за указанный период")
        
        # 3. Рассчет итогов
        total_operations = len(operations)
        total_quantity = sum(op[3] for op in operations)  # product_quantity
        total_stickers = sum(op[4] for op in operations)  # stickers_count
        total_marker_stickers = sum(op[5] for op in operations)  # marker_stickers_count
        
        # 4. Создание HTML-структуры
        user_name = f"{user['last_name']} {user['first_name']} {user['middle_name']}"
        
        html_content = f"""
        <!DOCTYPE html>
        <html>
        <head>
            <meta charset="UTF-8">
            <title>Отчет маркировщика</title>
            <style>
                body {{ font-family: Arial, sans-serif; margin: 20px; }}
                h1, h2 {{ color: #333; }}
                .period {{ color: #666; margin-bottom: 30px; }}
                table {{ border-collapse: collapse; width: 100%; margin: 20px 0; font-size: 14px; }}
                th {{ background-color: #4CAF50; color: white; padding: 12px; text-align: left; }}
                td {{ border: 1px solid #ddd; padding: 10px; }}
                tr:nth-child(even) {{ background-color: #f9f9f9; }}
                .totals {{ background-color: #e8f5e9; padding: 15px; border-radius: 5px; margin-top: 30px; font-weight: bold; }}
                .footer {{ margin-top: 40px; font-size: 12px; color: #888; text-align: center; }}
            </style>
        </head>
        <body>
            <h1>📊 Детальный отчет по операциям</h1>
            <div class="period">
                <strong>Маркировщик:</strong> {user_name}<br>
                <strong>Организация:</strong> {user['organization']}<br>
                <strong>Период:</strong> {start_date.strftime('%d.%m.%Y')} - {end_date.strftime('%d.%m.%Y')}<br>
                <strong>Всего операций:</strong> {total_operations}
            </div>

            <table>
                <thead>
                    <tr>
                        <th>Дата и время</th>
                        <th>Код товара</th>
                        <th>Наименование</th>
                        <th>Кол-во (шт)</th>
                        <th>Стикеры</th>
                        <th>Стикеры (Марк.)</th>
                        <th>Код сборки</th>
                    </tr>
                </thead>
                <tbody>
        """
        
        # 5. Заполнение таблицы данными
        for op in operations:
            op_date = parse_sqlite_datetime(op[0]).strftime('%d.%m.%Y %H:%M') if op[0] else 'N/A'
            product_name = op[2][:50] + '...' if len(op[2]) > 50 else op[2]
            
            html_content += f"""
                    <tr>
                        <td>{op_date}</td>
                        <td>{op[1]}</td>
                        <td>{product_name}</td>
                        <td style="text-align: right;">{op[3]:,}</td>
                        <td style="text-align: right;">{op[4]:,}</td>
                        <td style="text-align: right;">{op[5]:,}</td>
                        <td>{op[6]}</td>
                    </tr>
            """
        
        # 6. Добавление блока с итогами
        html_content += f"""
                </tbody>
            </table>

            <div class="totals">
                <h3>📈 ИТОГО ЗА ПЕРИОД:</h3>
                <p>• Общее количество товаров: <strong>{total_quantity:,} шт.</strong></p>
                <p>• Всего стикеров: <strong>{total_stickers:,} шт.</strong></p>
                <p>• Всего стикеров для маркировщика: <strong>{total_marker_stickers:,} шт.</strong></p>
                <p>• Среднее количество за операцию: <strong>{total_quantity/total_operations:.1f} шт.</strong></p>
            </div>

            <div class="footer">
                Отчет сгенерирован автоматически {datetime.now().strftime('%d.%m.%Y %H:%M')}<br>
                Система маркировки продукции
            </div>
        </body>
        </html>
        """
        
        # 7. Сохранение файла
        os.makedirs('reports/markers', exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"reports/markers/report_{telegram_id}_{start_date}_{end_date}_{timestamp}.html"
        
        with open(filename, 'w', encoding='utf-8') as f:
            f.write(html_content)
        
        logger.info(f"✅ HTML отчет создан: {filename}")
        return filename
        
    except Exception as e:
        logger.error(f"❌ Ошибка генерации HTML отчета: {e}", exc_info=True)
        raise
# ==================== МЕНЕДЖЕР ПОЧТ ПОЛЬЗОВАТЕЛЕЙ ====================

class UserEmailManager:
    """Управление почтами пользователей"""
    
    @staticmethod
    async def save_user_email(telegram_id: int, email: str) -> bool:
        """Сохранение почты пользователя"""
        try:
            await Database.execute('''
                INSERT OR REPLACE INTO user_emails (telegram_id, email)
                VALUES (?, ?)
            ''', (telegram_id, email.lower().strip()))
            logger.info(f"✅ Почта сохранена для пользователя {telegram_id}: {email}")
            return True
        except Exception as e:
            logger.error(f"Ошибка сохранения почты: {e}")
            return False
    
    @staticmethod
    async def get_user_email(telegram_id: int) -> Optional[str]:
        """Получение почты пользователя"""
        try:
            result = await Database.fetch_one(
                "SELECT email FROM user_emails WHERE telegram_id = ?",
                (telegram_id,)
            )
            return result[0] if result else None
        except Exception as e:
            logger.error(f"Ошибка получения почты: {e}")
            return None
    
    @staticmethod
    async def delete_user_email(telegram_id: int) -> bool:
        """Удаление почты пользователя"""
        try:
            await Database.execute(
                "DELETE FROM user_emails WHERE telegram_id = ?",
                (telegram_id,)
            )
            return True
        except Exception as e:
            logger.error(f"Ошибка удаления почты: {e}")
            return False

# ==================== МЕНЕДЖЕР ОТЧЕТОВ CSV ====================

class CSVReportManager:
    """Управление CSV отчетами с участков"""
    
    @staticmethod    async def process_uch1_csv(filepath: str, filename: str) -> Dict:        """Обработка CSV файла участка 1 - ВСТАВЛЯЕТ ВСЕ ЗАПИСИ"""        try:            logger.info(f"📁 Начало обработки файла uch1: {filename}")                        # Проверяем хеш файла            file_hash = CSVReportManager.calculate_file_hash(filepath)            logger.info(f"📁 Хеш файла: {file_hash}")                        # Проверяем дубликат файла            existing = await Database.fetch_one(                "SELECT id FROM reports_history WHERE file_hash = ? AND section = 'uch1'",                (file_hash,)            )                        if existing:                logger.info(f"📁 Файл {filename} уже был обработан ранее (дубликат)")                return {"status": "skipped", "message": "Файл уже обработан", "rows_processed": 0}                        # ОЧИСТКА ТАБЛИЦЫ ПЕРЕД ЗАГРУЗКОЙ            logger.info("🧹 Очищаю таблицу uch1_reports...")            await Database.execute("DELETE FROM uch1_reports")            logger.info("✅ Таблица uch1_reports очищена")                        # Проверяем, что файл существует            if not os.path.exists(filepath):                logger.error(f"❌ Файл не найден: {filepath}")                return {"status": "error", "message": "Файл не найден", "rows_processed": 0}                        # Обработка файла            encoding = CSVProcessor.detect_encoding(filepath)            delimiter = CSVProcessor.detect_delimiter(filepath)                        logger.info(f"📄 Чтение uch1 CSV: {filename}, кодировка: {encoding}, разделитель: {repr(delimiter)}")                        # Пробуем прочитать файл            try:                df = pd.read_csv(filepath,                                delimiter=delimiter,                                encoding=encoding,                                dtype=str,                               on_bad_lines='skip',                               engine='python')            except Exception as e:                logger.error(f"❌ Ошибка чтения CSV: {e}")                # Пробуем другие кодировки                for enc in ['utf-8', 'cp1251', 'windows-1251', 'latin1']:                    try:                        df = pd.read_csv(filepath,                                        delimiter=';',                                        encoding=enc,                                        dtype=str,                                       on_bad_lines='skip',                                       engine='python')                        encoding = enc                        delimiter = ';'                        logger.info(f"📄 Успешно прочитано с кодировкой {enc}, разделитель ';'")                        break                    except:                        continue                        logger.info(f"📊 uch1 CSV прочитано строк: {len(df)}")            logger.info(f"📋 uch1 CSV колонки: {list(df.columns)}")                        if df.empty:                logger.warning("❌ CSV файл пуст")                return {"status": "error", "message": "CSV файл пуст", "rows_processed": 0}                        # Удаляем полностью пустые строки            df = df.dropna(how='all')            logger.info(f"📊 Строк после удаления пустых: {len(df)}")                        # Преобразуем все значения в строки и очищаем их            for col in df.columns:                df[col] = df[col].astype(str).str.strip()                        # Нормализация колонок            column_mapping = {}            for col in df.columns:                if pd.isna(col):                    continue                                    col_str = str(col).strip().lower()                                # Код товара                if any(x in col_str for x in ['код', 'code', 'артикул', 'арт.', 'т.']):                    column_mapping[col] = 'product_code'                                # Наименование товара                elif any(x in col_str for x in ['наимен', 'name', 'товар', 'название', 'описание']):                    column_mapping[col] = 'product_name'                                # Количество                elif any(x in col_str for x in ['кол-во', 'количество', 'quantity', 'шт', 'штук', 'кол.', 'к-во']):                    column_mapping[col] = 'quantity'                                # Статус                elif any(x in col_str for x in ['состоян', 'status', 'статус']):                    column_mapping[col] = 'status'                                # Промо                elif 'промо' in col_str or 'promo' in col_str or 'акция' in col_str:                    column_mapping[col] = 'promo'                        if column_mapping:                logger.info(f"📋 Найдены соответствия колонок: {column_mapping}")                df = df.rename(columns=column_mapping)                # Удаляем возможные дубликаты колонок после переименования                df = df.loc[:, ~df.columns.duplicated()]            else:                logger.warning("❌ Не удалось определить колонки")                # Если колонок нет, создаем стандартные                if len(df.columns) >= 1:                    df = df.rename(columns={df.columns[0]: 'product_code'})                if len(df.columns) >= 2:                    df = df.rename(columns={df.columns[1]: 'product_name'})                if len(df.columns) >= 3:                    df = df.rename(columns={df.columns[2]: 'quantity'})                        logger.info(f"📋 uch1 CSV колонки после нормализации: {list(df.columns)}")                        rows_processed = 0            rows_skipped = 0            rows_duplicate_in_file = 0                        # Отслеживаем коды в текущем файле только для логирования            processed_codes_in_file = set()                        for idx, row in df.iterrows():                try:                    # Безопасно получаем значения                    product_code = None                    if 'product_code' in df.columns:                        val = row.get('product_code')                        if val is not None and pd.notna(val) and str(val).strip():                            product_code = str(val).strip()                                        product_name = None                    if 'product_name' in df.columns:                        val = row.get('product_name')                        if val is not None and pd.notna(val) and str(val).strip():                            product_name = str(val).strip()                                        # Если нет ни кода, ни названия - пропускаем строку                    if (not product_code or product_code == '') and (not product_name or product_name == ''):                        rows_skipped += 1                        continue                                        # Создаем значения по умолчанию                    if not product_code or product_code.lower() in ['null', 'nan', 'нет', 'отсутствует']:                        product_code = f"NO_CODE_{idx}"                                        if not product_name or product_name.lower() in ['null', 'nan', 'нет', 'отсутствует']:                        product_name = f"Товар без названия {idx}"                                        # Логируем дубликаты в файле                    if product_code in processed_codes_in_file:                        rows_duplicate_in_file += 1                        logger.warning(f"⚠️ Дубликат кода в файле uch1: {product_code} (строка {idx})")                                        processed_codes_in_file.add(product_code)                                        # Очищаем количество                    quantity = 0                    if 'quantity' in df.columns:                        qty_val = row.get('quantity')                        if qty_val is not None and pd.notna(qty_val):                            try:                                qty_str = str(qty_val).strip()                                qty_str = ''.join(c for c in qty_str if c.isdigit() or c in ',.')                                if qty_str:                                    qty_str = qty_str.replace(',', '.')                                    quantity = int(float(qty_str))                            except:                                quantity = 0                                        # Статус                    status = "Не указан"                    if 'status' in df.columns:                        status_val = row.get('status')                        if status_val is not None and pd.notna(status_val):                            status_str = str(status_val).strip()                            if status_str:                                status = status_str                                        # Промо                    promo = ""                    if 'promo' in df.columns:                        promo_val = row.get('promo')                        if promo_val is not None and pd.notna(promo_val):                            promo_str = str(promo_val).strip()                            if promo_str:                                promo = promo_str                                        # ВСТАВКА БЕЗ ПРОВЕРКИ ДУБЛИКАТОВ В БД                    await Database.execute('''                        INSERT INTO uch1_reports                         (product_code, product_name, quantity, status, promo)                        VALUES (?, ?, ?, ?, ?)                    ''', (product_code, product_name, quantity, status, promo))                                        rows_processed += 1                                        if rows_processed % 10 == 0:                        logger.info(f"📊 uch1 обработано записей: {rows_processed}")                                    except Exception as row_error:                    logger.error(f"❌ Ошибка обработки строки {idx} в uch1: {row_error}")                    rows_skipped += 1                    continue                        # Проверяем результат в БД            count_after = await Database.fetch_one("SELECT COUNT(*) FROM uch1_reports")            logger.info(f"✅ Проверка: записей в uch1_reports после обработки: {count_after[0]}")                        # Сохраняем историю обработки            await Database.execute('''                INSERT INTO reports_history                 (section, file_name, file_hash, rows_processed)                VALUES (?, ?, ?, ?)            ''', ('uch1', filename, file_hash, rows_processed))                        logger.info(f"✅ uch1 CSV обработан:")            logger.info(f"  • Всего строк в файле: {len(df)}")            logger.info(f"  • Успешно вставлено: {rows_processed}")            logger.info(f"  • Пропущено (пустые): {rows_skipped}")            logger.info(f"  • Дубликатов в файле: {rows_duplicate_in_file}")                        return {                "status": "success",                "message": f"Обработано {rows_processed} записей, пропущено {rows_skipped}",                "rows_processed": rows_processed,                "rows_skipped": rows_skipped            }                    except Exception as e:            logger.error(f"❌ Критическая ошибка обработки uch1 CSV: {e}", exc_info=True)            return {"status": "error", "message": str(e)}                @staticmethod    async def process_uch2_csv(filepath: str, filename: str) -> Dict:        """Обработка CSV файла участка 2 - ВСТАВЛЯЕТ ВСЕ ЗАПИСИ"""        try:            logger.info(f"📁 Начало обработки файла uch2: {filename}")                        # Проверяем хеш файла            file_hash = CSVReportManager.calculate_file_hash(filepath)            logger.info(f"📁 Хеш файла: {file_hash}")                        # Проверяем дубликат файла            existing = await Database.fetch_one(                "SELECT id FROM reports_history WHERE file_hash = ? AND section = 'uch2'",                (file_hash,)            )                        if existing:                logger.info(f"📁 Файл {filename} уже был обработан ранее (дубликат)")                return {"status": "skipped", "message": "Файл уже обработан", "rows_processed": 0}                        # ОЧИСТКА ТАБЛИЦЫ ПЕРЕД ЗАГРУЗКОЙ            logger.info("🧹 Очищаю таблицу uch2_reports...")            await Database.execute("DELETE FROM uch2_reports")            logger.info("✅ Таблица uch2_reports очищена")                        # Проверяем, что файл существует            if not os.path.exists(filepath):                logger.error(f"❌ Файл не найден: {filepath}")                return {"status": "error", "message": "Файл не найден", "rows_processed": 0}                        # Обработка файла            encoding = CSVProcessor.detect_encoding(filepath)            delimiter = CSVProcessor.detect_delimiter(filepath)                        logger.info(f"📄 Чтение uch2 CSV: {filename}, кодировка: {encoding}, разделитель: {repr(delimiter)}")                        # Пробуем прочитать файл            try:                df = pd.read_csv(filepath,                                delimiter=delimiter,                                encoding=encoding,                                dtype=str,                               on_bad_lines='skip',                               engine='python')            except Exception as e:                logger.error(f"❌ Ошибка чтения CSV: {e}")                # Пробуем другие кодировки                for enc in ['utf-8', 'cp1251', 'windows-1251', 'latin1']:                    try:                        df = pd.read_csv(filepath,                                        delimiter=';',                                        encoding=enc,                                        dtype=str,                                       on_bad_lines='skip',                                       engine='python')                        encoding = enc                        delimiter = ';'                        logger.info(f"📄 Успешно прочитано с кодировкой {enc}, разделитель ';'")                        break                    except:                        continue                        logger.info(f"📊 uch2 CSV прочитано строк: {len(df)}")            logger.info(f"📋 uch2 CSV колонки: {list(df.columns)}")                        if df.empty:                logger.warning("❌ CSV файл пуст")                return {"status": "error", "message": "CSV файл пуст", "rows_processed": 0}                        # Удаляем полностью пустые строки            df = df.dropna(how='all')            logger.info(f"📊 Строк после удаления пустых: {len(df)}")                        # Преобразуем все значения в строки и очищаем их            for col in df.columns:                df[col] = df[col].astype(str).str.strip()                        # Нормализация колонок            column_mapping = {}            for col in df.columns:                if pd.isna(col):                    continue                                    col_str = str(col).strip().lower()                                # Код товара                if any(x in col_str for x in ['код', 'code', 'артикул', 'арт.', 'т.']):                    column_mapping[col] = 'product_code'                                # Наименование товара                elif any(x in col_str for x in ['наимен', 'name', 'товар', 'название', 'описание']):                    column_mapping[col] = 'product_name'                                # Количество                elif any(x in col_str for x in ['кол-во', 'количество', 'quantity', 'шт', 'штук', 'кол.', 'к-во']):                    column_mapping[col] = 'quantity'                                # Статус                elif any(x in col_str for x in ['состоян', 'status', 'статус']):                    column_mapping[col] = 'status'                                # Промо                elif 'промо' in col_str or 'promo' in col_str or 'акция' in col_str:                    column_mapping[col] = 'promo'                        if column_mapping:                logger.info(f"📋 Найдены соответствия колонок: {column_mapping}")                df = df.rename(columns=column_mapping)                df = df.loc[:, ~df.columns.duplicated()]            else:                logger.warning("❌ Не удалось определить колонки")                if len(df.columns) >= 1:                    df = df.rename(columns={df.columns[0]: 'product_code'})                if len(df.columns) >= 2:                    df = df.rename(columns={df.columns[1]: 'product_name'})                if len(df.columns) >= 3:                    df = df.rename(columns={df.columns[2]: 'quantity'})                        logger.info(f"📋 uch2 CSV колонки после нормализации: {list(df.columns)}")                        rows_processed = 0            rows_skipped = 0            rows_duplicate_in_file = 0                        processed_codes_in_file = set()                        for idx, row in df.iterrows():                try:                    # Безопасно получаем значения                    product_code = None                    if 'product_code' in df.columns:                        val = row.get('product_code')                        if val is not None and pd.notna(val) and str(val).strip():                            product_code = str(val).strip()                                        product_name = None                    if 'product_name' in df.columns:                        val = row.get('product_name')                        if val is not None and pd.notna(val) and str(val).strip():                            product_name = str(val).strip()                                        # Если нет ни кода, ни названия - пропускаем строку                    if (not product_code or product_code == '') and (not product_name or product_name == ''):                        rows_skipped += 1                        continue                                        # Создаем значения по умолчанию                    if not product_code or product_code.lower() in ['null', 'nan', 'нет', 'отсутствует']:                        product_code = f"NO_CODE_{idx}"                                        if not product_name or product_name.lower() in ['null', 'nan', 'нет', 'отсутствует']:                        product_name = f"Товар без названия {idx}"                                        # Логируем дубликаты в файле                    if product_code in processed_codes_in_file:                        rows_duplicate_in_file += 1                        logger.warning(f"⚠️ Дубликат кода в файле uch2: {product_code} (строка {idx})")                                        processed_codes_in_file.add(product_code)                                        # Очищаем количество                    quantity = 0                    if 'quantity' in df.columns:                        qty_val = row.get('quantity')                        if qty_val is not None and pd.notna(qty_val):                            try:                                qty_str = str(qty_val).strip()                                qty_str = ''.join(c for c in qty_str if c.isdigit() or c in ',.')                                if qty_str:                                    qty_str = qty_str.replace(',', '.')                                    quantity = int(float(qty_str))                            except:                                quantity = 0                                        # Статус                    status = "Не указан"                    if 'status' in df.columns:                        status_val = row.get('status')                        if status_val is not None and pd.notna(status_val):                            status_str = str(status_val).strip()                            if status_str:                                status = status_str                                        # Промо                    promo = ""                    if 'promo' in df.columns:                        promo_val = row.get('promo')                        if promo_val is not None and pd.notna(promo_val):                            promo_str = str(promo_val).strip()                            if promo_str:                                promo = promo_str                                        # ВСТАВКА БЕЗ ПРОВЕРКИ ДУБЛИКАТОВ В БД                    await Database.execute('''                        INSERT INTO uch2_reports                         (product_code, product_name, quantity, status, promo)                        VALUES (?, ?, ?, ?, ?)                    ''', (product_code, product_name, quantity, status, promo))                                        rows_processed += 1                                        if rows_processed % 10 == 0:                        logger.info(f"📊 uch2 обработано записей: {rows_processed}")                                    except Exception as row_error:                    logger.error(f"❌ Ошибка обработки строки {idx} в uch2: {row_error}")                    rows_skipped += 1                    continue                        # Проверяем результат в БД            count_after = await Database.fetch_one("SELECT COUNT(*) FROM uch2_reports")            logger.info(f"✅ Проверка: записей в uch2_reports после обработки: {count_after[0]}")                        # Сохраняем историю обработки            await Database.execute('''                INSERT INTO reports_history                 (section, file_name, file_hash, rows_processed)                VALUES (?, ?, ?, ?)            ''', ('uch2', filename, file_hash, rows_processed))                        logger.info(f"✅ uch2 CSV обработан:")            logger.info(f"  • Всего строк в файле: {len(df)}")            logger.info(f"  • Успешно вставлено: {rows_processed}")            logger.info(f"  • Пропущено (пустые): {rows_skipped}")            logger.info(f"  • Дубликатов в файле: {rows_duplicate_in_file}")                        return {                "status": "success",                "message": f"Обработано {rows_processed} записей, пропущено {rows_skipped}",                "rows_processed": rows_processed,                "rows_skipped": rows_skipped            }                    except Exception as e:            logger.error(f"❌ Критическая ошибка обработки uch2 CSV: {e}", exc_info=True)            return {"status": "error", "message": str(e)}            
    @staticmethod
    def calculate_file_hash(filepath: str) -> str:
        """Вычисление хеша файла"""
        hash_md5 = hashlib.md5()
        with open(filepath, "rb") as f:
            for chunk in iter(lambda: f.read(4096), b""):
                hash_md5.update(chunk)
        return hash_md5.hexdigest()
    
    @staticmethod    async def get_uch1_stats() -> Dict:        """Получение статистики по участку 1"""        try:            # Получаем основную статистику            result = await Database.fetch_one('''                SELECT                     COUNT(*) as total_positions,                    SUM(quantity) as total_quantity,                    MAX(received_date) as last_update                FROM uch1_reports                WHERE status != 'Завершено'                   AND status IS NOT NULL                  AND product_name IS NOT NULL                   AND product_name != ''            ''')                        # Получаем статистику по промо товарам            promo_stats = await Database.fetch_one('''                SELECT                     COUNT(*) as promo_positions,                    SUM(quantity) as promo_quantity                FROM uch1_reports                WHERE status != 'Завершено'                   AND status IS NOT NULL                  AND product_name IS NOT NULL                   AND product_name != ''                  AND (promo IS NOT NULL AND promo != '' AND promo NOT IN ('нет', 'nan', 'нету', 'отсутствует', '-', '0'))            ''')                        if result:                stats = {                    'total_positions': result[0] or 0,                    'total_quantity': result[1] or 0,                    'last_update': result[2]                }                                if promo_stats:                    stats['promo_positions'] = promo_stats[0] or 0                    stats['promo_quantity'] = promo_stats[1] or 0                else:                    stats['promo_positions'] = 0                    stats['promo_quantity'] = 0                                return stats            return {}        except Exception as e:            logger.error(f"Ошибка получения статистики уч.1: {e}")            return {}
    
    @staticmethod    async def get_uch2_stats() -> Dict:        """Получение статистики по участку 2"""        try:            # Получаем основную статистику            result = await Database.fetch_one('''                SELECT                     COUNT(*) as total_positions,                    SUM(quantity) as total_quantity,                    MAX(received_date) as last_update                FROM uch2_reports                WHERE status != 'Завершено'                   AND status IS NOT NULL                  AND product_name IS NOT NULL                   AND product_name != ''            ''')                        # Получаем статистику по промо товарам            promo_stats = await Database.fetch_one('''                SELECT                     COUNT(*) as promo_positions,                    SUM(quantity) as promo_quantity                FROM uch2_reports                WHERE status != 'Завершено'                   AND status IS NOT NULL                  AND product_name IS NOT NULL                   AND product_name != ''                  AND (promo IS NOT NULL AND promo != '' AND promo NOT IN ('нет', 'nan', 'нету', 'отсутствует', '-', '0'))            ''')                        if result:                stats = {                    'total_positions': result[0] or 0,                    'total_quantity': result[1] or 0,                    'last_update': result[2]                }                                if promo_stats:                    stats['promo_positions'] = promo_stats[0] or 0                    stats['promo_quantity'] = promo_stats[1] or 0                else:                    stats['promo_positions'] = 0                    stats['promo_quantity'] = 0                                return stats            return {}        except Exception as e:            logger.error(f"Ошибка получения статистики уч.2: {e}")            return {}
    
    @staticmethod    async def get_total_stats() -> Dict:        """Получение сводной статистики"""        try:            uch1_stats = await CSVReportManager.get_uch1_stats()            uch2_stats = await CSVReportManager.get_uch2_stats()                        total_positions = (uch1_stats.get('total_positions', 0) +                               uch2_stats.get('total_positions', 0))            total_quantity = (uch1_stats.get('total_quantity', 0) +                              uch2_stats.get('total_quantity', 0))            total_promo_positions = (uch1_stats.get('promo_positions', 0) +                                     uch2_stats.get('promo_positions', 0))            total_promo_quantity = (uch1_stats.get('promo_quantity', 0) +                                    uch2_stats.get('promo_quantity', 0))                        return {                'total_positions': total_positions,                'total_quantity': total_quantity,                'total_promo_positions': total_promo_positions,                'total_promo_quantity': total_promo_quantity,                'uch1': uch1_stats,                'uch2': uch2_stats            }        except Exception as e:            logger.error(f"Ошибка получения сводной статистики: {e}")            return {}
    
    @staticmethod    async def get_uch1_details() -> List[Dict]:        """Получение детализации по участку 1"""        try:            rows = await Database.fetch_all('''                SELECT product_code, product_name, quantity, status, promo                FROM uch1_reports                WHERE status != 'Завершено' AND status IS NOT NULL                ORDER BY product_name            ''')                        details = []            for row in rows:                details.append({                    'product_code': row[0],                    'product_name': row[1],                    'quantity': row[2] or 0,                    'status': row[3],                    'promo': row[4]  # Важно: возвращаем промо поле                })                        return details        except Exception as e:            logger.error(f"Ошибка получения детализации уч.1: {e}")            return []        @staticmethod    async def get_uch2_details() -> List[Dict]:        """Получение детализации по участку 2"""        try:            rows = await Database.fetch_all('''                SELECT product_code, product_name, quantity, status, promo                FROM uch2_reports                WHERE status != 'Завершено' AND status IS NOT NULL                ORDER BY product_name            ''')                        details = []            for row in rows:                details.append({                    'product_code': row[0],                    'product_name': row[1],                    'quantity': row[2] or 0,                    'status': row[3],                    'promo': row[4]  # Важно: возвращаем промо поле                })                        return details        except Exception as e:            logger.error(f"Ошибка получения детализации уч.2: {e}")            return []
    
    @staticmethod
    async def generate_uch1_excel_report(promo_only: bool = False, email: str = None):
        """Генерация Excel отчета для участка 1"""
        try:
            # Получаем данные
            details = await CSVReportManager.get_uch1_details(promo_only)
            
            if not details:
                raise ValueError("Нет данных для отчета участка 1")
            
            # Создаем Excel файл
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Участок 1" + (" (Промо)" if promo_only else "")
            
            # Заголовки
            headers = ["Код товара", "Наименование товара", "Количество", "Статус", "Промо"]
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=header)
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                cell.font = Font(color="FFFFFF", bold=True)
            
            # Данные
            for row, detail in enumerate(details, 2):
                ws.cell(row=row, column=1, value=detail['product_code'])
                ws.cell(row=row, column=2, value=detail['product_name'])
                ws.cell(row=row, column=3, value=detail['quantity'])
                ws.cell(row=row, column=4, value=detail['status'])
                ws.cell(row=row, column=5, value=detail['promo'] or "")
            
            # Автоматическая ширина колонок
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width
            
            # Сохраняем файл
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"uch1_report_{timestamp}.xlsx"
            if promo_only:
                filename = f"uch1_promo_report_{timestamp}.xlsx"
            
            filepath = os.path.join('excel_reports', filename)
            os.makedirs('excel_reports', exist_ok=True)
            wb.save(filepath)
            
            # Отправляем на почту, если указан email
            if email:
                await send_email_with_report(filepath, email)
            
            return filepath
            
        except Exception as e:
            logger.error(f"Ошибка генерации Excel отчета уч.1: {e}", exc_info=True)
            raise
    
    @staticmethod
    async def generate_uch2_excel_report(email: str = None):
        """Генерация Excel отчета для участка 2"""
        try:
            # Получаем данные
            details = await CSVReportManager.get_uch2_details()
            
            if not details:
                raise ValueError("Нет данных для отчета участка 2")
            
            # Создаем Excel файл
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Участок 2"
            
            # Заголовки
            headers = ["Код товара", "Наименование товара", "Количество", "Статус", "Дата окончания"]
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=header)
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                cell.font = Font(color="FFFFFF", bold=True)
            
            # Данные
            for row, detail in enumerate(details, 2):
                ws.cell(row=row, column=1, value=detail['product_code'])
                ws.cell(row=row, column=2, value=detail['product_name'])
                ws.cell(row=row, column=3, value=detail['quantity'])
                ws.cell(row=row, column=4, value=detail['status'])
                ws.cell(row=row, column=5, value=detail['end_date'] or "")
            
            # Автоматическая ширина колонок
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width
            
            # Сохраняем файл
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"uch2_report_{timestamp}.xlsx"
            filepath = os.path.join('excel_reports', filename)
            os.makedirs('excel_reports', exist_ok=True)
            wb.save(filepath)
            
            # Отправляем на почту, если указан email
            if email:
                await send_email_with_report(filepath, email)
            
            return filepath
            
        except Exception as e:
            logger.error(f"Ошибка генерации Excel отчета уч.2: {e}", exc_info=True)
            raise
    
    @staticmethod
    async def generate_total_excel_report(email: str = None):
        """Генерация сводного Excel отчета"""
        try:
            # Получаем данные для обоих участков
            uch1_details = await CSVReportManager.get_uch1_details(promo_only=False)
            uch2_details = await CSVReportManager.get_uch2_details()
            
            if not uch1_details and not uch2_details:
                raise ValueError("Нет данных для сводного отчета")
            
            # Создаем Excel файл
            wb = openpyxl.Workbook()
            
            # Лист для участка 1
            ws1 = wb.active
            ws1.title = "Участок 1"
            
            # Заголовки для участка 1
            headers_uch1 = ["Код товара", "Наименование товара", "Количество", "Статус", "Промо"]
            for col, header in enumerate(headers_uch1, 1):
                cell = ws1.cell(row=1, column=col, value=header)
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                cell.font = Font(color="FFFFFF", bold=True)
            
            # Данные для участка 1
            for row, detail in enumerate(uch1_details, 2):
                ws1.cell(row=row, column=1, value=detail['product_code'])
                ws1.cell(row=row, column=2, value=detail['product_name'])
                ws1.cell(row=row, column=3, value=detail['quantity'])
                ws1.cell(row=row, column=4, value=detail['status'])
                ws1.cell(row=row, column=5, value=detail['promo'] or "")
            
            # Лист для участка 2
            ws2 = wb.create_sheet(title="Участок 2")
            
            # Заголовки для участка 2
            headers_uch2 = ["Код товара", "Наименование товара", "Количество", "Статус", "Дата окончания"]
            for col, header in enumerate(headers_uch2, 1):
                cell = ws2.cell(row=1, column=col, value=header)
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                cell.font = Font(color="FFFFFF", bold=True)
            
            # Данные для участка 2
            for row, detail in enumerate(uch2_details, 2):
                ws2.cell(row=row, column=1, value=detail['product_code'])
                ws2.cell(row=row, column=2, value=detail['product_name'])
                ws2.cell(row=row, column=3, value=detail['quantity'])
                ws2.cell(row=row, column=4, value=detail['status'])
                ws2.cell(row=row, column=5, value=detail['end_date'] or "")
            
            # Автоматическая ширина колонок для обоих листов
            for ws in [ws1, ws2]:
                for column in ws.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    adjusted_width = min(max_length + 2, 50)
                    ws.column_dimensions[column_letter].width = adjusted_width
            
            # Сохраняем файл
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"total_report_{timestamp}.xlsx"
            filepath = os.path.join('excel_reports', filename)
            os.makedirs('excel_reports', exist_ok=True)
            wb.save(filepath)
            
            # Отправляем на почту, если указан email
            if email:
                await send_email_with_report(filepath, email)
            
            return filepath
            
        except Exception as e:
            logger.error(f"Ошибка генерации сводного Excel отчета: {e}", exc_info=True)
            raise

# ==================== ФУНКЦИЯ ГЕНЕРАЦИИ EXCEL ОТЧЕТОВ УЧАСТКОВ ====================

@staticmethodasync def generate_uch_excel_report(section: str) -> str:    """    Генерирует Excel отчет с разделением на промо и не-промо позиции    """    try:        if section == "uch1":            # Получаем все данные для участка 1            details = await CSVReportManager.get_uch1_details()            title = "Участок 1"            sheet_title = "Участок 1"        elif section == "uch2":            # Получаем все данные для участка 2            details = await CSVReportManager.get_uch2_details()            title = "Участок 2"            sheet_title = "Участок 2"        elif section == "summary":            # Для сводного отчета получаем данные обоих участков            uch1_details = await CSVReportManager.get_uch1_details()            uch2_details = await CSVReportManager.get_uch2_details()                        if not uch1_details and not uch2_details:                raise ValueError("Нет данных для сводного отчета")                        title = "Сводный отчет"            sheet_title = "Сводный"                        # Объединяем данные с указанием участка            details = []            for item in uch1_details:                item_with_section = item.copy()                item_with_section['section'] = "Уч.1"                details.append(item_with_section)                            for item in uch2_details:                item_with_section = item.copy()                item_with_section['section'] = "Уч.2"                details.append(item_with_section)        else:            raise ValueError(f"Неизвестный участок: {section}")                if not details:            raise ValueError(f"Нет данных для {title}")                # Разделяем данные на промо и не-промо        promo_items = []        non_promo_items = []                for item in details:            promo_value = item.get('promo', '')            # Проверяем, является ли промо (не пустое и не "нет")            if promo_value and str(promo_value).strip().lower() not in ['', 'нет', 'no', 'null', 'nan', '0', '-']:                promo_items.append(item)            else:                non_promo_items.append(item)                wb = openpyxl.Workbook()        ws = wb.active        ws.title = sheet_title[:31]                # Стили        header_font = Font(bold=True, color="FFFFFF")        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")        header_alignment = Alignment(horizontal="center", vertical="center")        bold_font = Font(bold=True)                # Начальная строка        current_row = 1                # 1. Заголовок отчета        ws.cell(row=current_row, column=1, value=f"{title} - ОТЧЕТ ПО МАРКИРОВКЕ")        ws.cell(row=current_row, column=1).font = Font(bold=True, size=14)        current_row += 1                ws.cell(row=current_row, column=1, value=f"Дата формирования: {datetime.now().strftime('%d.%m.%Y %H:%M')}")        current_row += 2  # Пропуск строки                # 2. РАЗДЕЛ: НЕ-ПРОМО ТОВАРЫ        if non_promo_items:            ws.cell(row=current_row, column=1, value="НЕ-ПРОМО ТОВАРЫ")            ws.cell(row=current_row, column=1).font = Font(bold=True, size=12)            current_row += 1                        # Заголовки для не-промо раздела            if section == "summary":                headers = ["Участок", "Код товара", "Наименование товара", "Количество", "Статус"]                num_cols = 5            else:                headers = ["Код товара", "Наименование товара", "Количество", "Статус"]                num_cols = 4                        for col, header in enumerate(headers, 1):                cell = ws.cell(row=current_row, column=col, value=header)                cell.font = header_font                cell.fill = header_fill                cell.alignment = header_alignment                        current_row += 1                        # Данные не-промо товаров            for item in non_promo_items:                if section == "summary":                    ws.cell(row=current_row, column=1, value=item.get('section', ''))                    ws.cell(row=current_row, column=2, value=item['product_code'])                    ws.cell(row=current_row, column=3, value=item['product_name'])                    ws.cell(row=current_row, column=4, value=item['quantity'])                    ws.cell(row=current_row, column=5, value=item['status'])                else:                    ws.cell(row=current_row, column=1, value=item['product_code'])                    ws.cell(row=current_row, column=2, value=item['product_name'])                    ws.cell(row=current_row, column=3, value=item['quantity'])                    ws.cell(row=current_row, column=4, value=item['status'])                current_row += 1                        # Итоги по не-промо            non_promo_total = sum(item['quantity'] for item in non_promo_items)            current_row += 1            ws.cell(row=current_row, column=1, value="ИТОГО (не-промо):").font = bold_font            if section == "summary":                ws.cell(row=current_row, column=4, value=non_promo_total).font = bold_font            else:                ws.cell(row=current_row, column=3, value=non_promo_total).font = bold_font                        current_row += 2  # Двойной пропуск перед следующим разделом        else:            # Если нет не-промо товаров            ws.cell(row=current_row, column=1, value="НЕ-ПРОМО ТОВАРЫ: НЕТ")            ws.cell(row=current_row, column=1).font = Font(bold=True, italic=True)            current_row += 2                # 3. РАЗДЕЛ: ПРОМО ТОВАРЫ        if promo_items:            ws.cell(row=current_row, column=1, value="ПРОМО ТОВАРЫ")            ws.cell(row=current_row, column=1).font = Font(bold=True, size=12, color="FF0000")  # Красный для промо            current_row += 1                        # Заголовки для промо раздела            if section == "summary":                headers = ["Участок", "Код товара", "Наименование товара", "Количество", "СтатуС"]                num_cols = 5            else:                headers = ["Код товара", "Наименование товара", "Количество", "СтатуС"]                num_cols = 4                        for col, header in enumerate(headers, 1):                cell = ws.cell(row=current_row, column=col, value=header)                cell.font = header_font                cell.fill = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")  # Светло-красный фон                cell.alignment = header_alignment                        current_row += 1                        # Данные промо товаров            for item in promo_items:                if section == "summary":                    ws.cell(row=current_row, column=1, value=item.get('section', ''))                    ws.cell(row=current_row, column=2, value=item['product_code'])                    ws.cell(row=current_row, column=3, value=item['product_name'])                    ws.cell(row=current_row, column=4, value=item['quantity'])                    ws.cell(row=current_row, column=5, value=item['status'])                else:                    ws.cell(row=current_row, column=1, value=item['product_code'])                    ws.cell(row=current_row, column=2, value=item['product_name'])                    ws.cell(row=current_row, column=3, value=item['quantity'])                    ws.cell(row=current_row, column=4, value=item['status'])                current_row += 1                        # Итоги по промо            promo_total = sum(item['quantity'] for item in promo_items)            current_row += 1            ws.cell(row=current_row, column=1, value="ИТОГО (промо):").font = Font(bold=True, color="FF0000")            if section == "summary":                ws.cell(row=current_row, column=4, value=promo_total).font = Font(bold=True, color="FF0000")            else:                ws.cell(row=current_row, column=3, value=promo_total).font = Font(bold=True, color="FF0000")                        current_row += 2        else:            # Если нет промо товаров            ws.cell(row=current_row, column=1, value="ПРОМО ТОВАРЫ: НЕТ")            ws.cell(row=current_row, column=1).font = Font(bold=True, italic=True)            current_row += 2                # 4. ОБЩИЕ ИТОГИ        current_row += 1        ws.cell(row=current_row, column=1, value="ОБЩИЕ ИТОГИ").font = Font(bold=True, size=12)        current_row += 1                if non_promo_items:            ws.cell(row=current_row, column=1, value=f"Не-промо позиций: {len(non_promo_items)}")            ws.cell(row=current_row, column=2, value=f"Количество: {non_promo_total}")            current_row += 1                if promo_items:            ws.cell(row=current_row, column=1, value=f"Промо позиций: {len(promo_items)}")            ws.cell(row=current_row, column=2, value=f"Количество: {promo_total}")            current_row += 1                ws.cell(row=current_row, column=1, value=f"Всего позиций: {len(details)}").font = bold_font        ws.cell(row=current_row, column=2, value=f"Общее количество: {non_promo_total + promo_total}").font = bold_font                # Автоматическая ширина колонок        for col_idx in range(1, 6):  # Максимум 5 колонок для сводного отчета            max_length = 0            column_letter = openpyxl.utils.get_column_letter(col_idx)                        for row in ws.iter_rows(min_row=1, max_row=current_row, min_col=col_idx, max_col=col_idx):                cell = row[0]                try:                    if cell.value:                        cell_length = len(str(cell.value))                        if cell_length > max_length:                            max_length = cell_length                except:                    pass                        if max_length > 0:                adjusted_width = min(max_length + 2, 50)                ws.column_dimensions[column_letter].width = adjusted_width                # Создаем папку для отчетов, если ее нет        reports_dir = 'uch_reports'        os.makedirs(reports_dir, exist_ok=True)                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")        filename = f"report_{section}_{timestamp}.xlsx"        filepath = os.path.join(reports_dir, filename)                wb.save(filepath)                logger.info(f"✅ Excel отчет создан: {filepath}")        logger.info(f"📊 Статистика: не-промо: {len(non_promo_items)} позиций, промо: {len(promo_items)} позиций")                return filepath            except Exception as e:        logger.error(f"❌ Ошибка создания Excel отчета: {e}", exc_info=True)        raise
# ==================== МЕНЕДЖЕР ОПЕРАЦИЙ МАРКИРОВЩИКОВ ====================

class MarkerOperationsManager:
    """Управление операциями маркировщиков"""
    @staticmethod    async def get_salary_report(start_date: date, end_date: date, user_name: str = None) -> List[Dict]:        """Получение отчета по зарплате для Евроторг"""        try:            query = '''                SELECT calculation_date, user_full_name, product_code, product_name,                       product_quantity, price_per_unit, product_payment,                       marker_stickers_count, marker_stickers_payment, total_payment,                       assembly_code                FROM salary_calculations                WHERE DATE(calculation_date) >= ? AND DATE(calculation_date) <= ?            '''            params = [start_date.isoformat(), end_date.isoformat()]                        if user_name:                query += " AND user_full_name = ?"                params.append(user_name)                        query += " ORDER BY calculation_date DESC"                        salary_data = await Database.fetch_all(query, tuple(params))                        result = []            for row in salary_data:                result.append({                    'calculation_date': row[0],                    'user_full_name': row[1],                    'product_code': row[2],                    'product_name': row[3],                    'product_quantity': row[4],                    'price_per_unit': row[5],                    'product_payment': row[6],                    'marker_stickers_count': row[7],                    'marker_stickers_payment': row[8],                    'total_payment': row[9],                    'assembly_code': row[10]                })                        return result                    except Exception as e:            logger.error(f"Ошибка получения отчета по зарплате: {e}")            return []
    @staticmethod    async def save_operation(        user_id: int,        product_code: str,        product_name: str,        product_quantity: int,        stickers_count: int,        marker_stickers_count: int,        assembly_code: str,        telegram_id: int,        has_alcohol: bool,        has_ukz: bool,        only_ukz: bool,        user_full_name: str,        user_organization: str,        price_per_unit: float = 0.0,        product_payment: float = 0.0,        marker_stickers_payment: float = 0.0,        total_payment: float = 0.0    ) -> Dict:
        """Сохранение операции маркировщика с абсолютным запретом дубликатов"""
        try:
            # ПРОВЕРКА ДУБЛИКАТА: проверяем, была ли уже внесена эта сборка ЛЮБЫМ пользователем
            existing_operation = await Database.fetch_one('''
                SELECT id, user_full_name, operation_date 
                FROM marker_operations 
                WHERE assembly_code = ? AND product_code = ?
                ORDER BY operation_date DESC
                LIMIT 1
            ''', (assembly_code, product_code))
            
            if existing_operation:
                logger.warning(f"🚫 АБСОЛЮТНЫЙ ДУБЛИКАТ! Сборка {assembly_code}, товар {product_code}")
                op_id, op_user, op_date = existing_operation
                op_date_str = format_time_for_display(op_date)
                
                return {
                    "status": "duplicate",
                    "message": f"Товар {product_code} в сборке {assembly_code} уже был внесен",
                    "assembly_code": assembly_code,
                    "product_code": product_code,
                    "duplicate_info": {
                        "id": op_id,
                        "user": op_user,
                        "date": op_date_str
                    }
                }
            
            # Сохраняем операцию
            await Database.execute('''
                INSERT INTO marker_operations 
                (user_id, user_full_name, user_organization, product_code, product_name,
                 product_quantity, stickers_count, marker_stickers_count, assembly_code,
                 telegram_id, has_alcohol, has_ukz, only_ukz)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (
                user_id,
                user_full_name,
                user_organization,
                product_code,
                product_name,
                product_quantity,
                stickers_count,
                marker_stickers_count,
                assembly_code,
                telegram_id,
                has_alcohol,
                has_ukz,
                only_ukz
            ))
            # ======= ДОБАВЬ ЭТОТ БЛОК ПОСЛЕ INSERT ========            # Если сотрудник из Евроторг, сохраняем расчет в таблицу зарплаты            if user_organization == "Евроторг":                # Получаем ID только что сохраненной операции                operation_id_result = await Database.fetch_one(                    "SELECT last_insert_rowid()"                )                operation_id = operation_id_result[0] if operation_id_result else None                                if operation_id:                    # Вставляем расчет в таблицу зарплаты                    await Database.execute('''                        INSERT INTO salary_calculations                         (operation_id, user_full_name, product_code, product_name,                         product_quantity, price_per_unit, product_payment,                         marker_stickers_count, marker_stickers_payment, total_payment,                         assembly_code, operation_date, organization)                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)                    ''', (                        operation_id,                        user_full_name,                        product_code,                        product_name,                        product_quantity,                        price_per_unit,            # Эти параметры нужно добавить в сигнатуру метода                        product_payment,           # (см. пункт 4)                        marker_stickers_count,                        marker_stickers_payment,                           total_payment,                                     assembly_code,                        datetime.now().strftime('%Y-%m-%d %H:%M:%S'),                        user_organization                    ))            # ======= КОНЕЦ ДОБАВЛЕНИЯ ========            
            logger.info(f"✅ Операция маркировщика сохранена: {product_code} - {product_name} в сборке {assembly_code}")
            
            return {
                "status": "success",
                "message": f"Операция успешно сохранена",
                "assembly_code": assembly_code,
                "product_code": product_code
            }
            
        except Exception as e:
            logger.error(f"❌ Ошибка сохранения операции маркировщика: {e}")
            return {
                "status": "error",
                "message": f"Ошибка сохранения: {str(e)}"
            }
    
    @staticmethod
    async def get_user_operations(telegram_id: int, limit: int = 50) -> List[Dict]:
        """Получение операций пользователя"""
        try:
            operations = await Database.fetch_all('''
                SELECT 
                    operation_date,
                    product_code,
                    product_name,
                    product_quantity,
                    stickers_count,
                    marker_stickers_count,
                    assembly_code,
                    has_alcohol,
                    has_ukz,
                    only_ukz
                FROM marker_operations 
                WHERE telegram_id = ?
                ORDER BY operation_date DESC
                LIMIT ?
            ''', (telegram_id, limit))
            
            result = []
            for op in operations:
                result.append({
                    'operation_date': op[0],
                    'product_code': op[1],
                    'product_name': op[2],
                    'product_quantity': op[3],
                    'stickers_count': op[4],
                    'marker_stickers_count': op[5],
                    'assembly_code': op[6],
                    'has_alcohol': bool(op[7]),
                    'has_ukz': bool(op[8]),
                    'only_ukz': bool(op[9])
                })
            
            return result
        except Exception as e:
            logger.error(f"Ошибка получения операций пользователя: {e}")
            return []
    
    @staticmethod
    async def get_total_stats(telegram_id: int) -> Dict:
        """Получение статистики операций пользователя"""
        try:
            stats = await Database.fetch_one('''
                SELECT 
                    COUNT(*) as total_operations,
                    SUM(product_quantity) as total_quantity,
                    SUM(stickers_count) as total_stickers,
                    SUM(marker_stickers_count) as total_marker_stickers,
                    MIN(operation_date) as first_operation,
                    MAX(operation_date) as last_operation
                FROM marker_operations 
                WHERE telegram_id = ?
            ''', (telegram_id,))
            
            if stats:
                return {
                    'total_operations': stats[0] or 0,
                    'total_quantity': stats[1] or 0,
                    'total_stickers': stats[2] or 0,
                    'total_marker_stickers': stats[3] or 0,
                    'first_operation': stats[4],
                    'last_operation': stats[5]
                }
            return {}
        except Exception as e:
            logger.error(f"Ошибка получения статистики операций: {e}")
            return {}
    
    @staticmethod
    async def check_assembly_duplicates(assembly_code: str) -> List[Dict]:
        """Проверка дубликатов всей сборки"""
        try:
            # Получаем все товары из этой сборки, которые уже были внесены
            duplicates = await Database.fetch_all('''
                SELECT 
                    product_code,
                    product_name,
                    user_full_name,
                    operation_date,
                    product_quantity,
                    stickers_count
                FROM marker_operations 
                WHERE assembly_code = ?
                ORDER BY operation_date DESC
            ''', (assembly_code,))
            
            result = []
            for dup in duplicates:
                result.append({
                    'product_code': dup[0],
                    'product_name': dup[1],
                    'user': dup[2],
                    'operation_date': dup[3],
                    'product_quantity': dup[4],
                    'stickers_count': dup[5]
                })
            
            return result
            
        except Exception as e:
            logger.error(f"Ошибка проверки дубликатов сборки: {e}")
            return []
    
    @staticmethod
    async def check_full_assembly_duplicate(assembly_code: str) -> bool:
        """Проверяет, была ли уже внесена вся сборка целиком"""
        try:
            # Получаем все уникальные товары из этой сборки в базе данных
            existing_products = await Database.fetch_all('''
                SELECT DISTINCT product_code 
                FROM marker_operations 
                WHERE assembly_code = ?
            ''', (assembly_code,))
            
            # Получаем все товары из этой сборки (из assembly_codes)
            assembly_products = await Database.fetch_all('''
                SELECT DISTINCT product_code 
                FROM assembly_codes 
                WHERE assembly_code = ?
            ''', (assembly_code,))
            
            # Если количество существующих товаров >= количеству товаров в сборке
            # значит сборка уже была внесена (может быть частично)
            existing_count = len(existing_products)
            total_count = len(assembly_products)
            
            logger.info(f"🔍 Проверка сборки {assembly_code}: внесено {existing_count}/{total_count} товаров")
            
            return existing_count > 0
            
        except Exception as e:
            logger.error(f"Ошибка проверки полного дубликата сборки: {e}")
            return False


# ==================== МЕНЕДЖЕР ПОЧТЫ ====================

class EmailManager:
    """Управление проверкой почты"""
    
    @staticmethod
    async def check_all_emails() -> Dict:
        """Проверка всех писем на наличие отчетов и характеристик"""
        try:
            # Проверяем, что методы существуют
            logger.info(f"Проверка методов CSVReportManager:")
            logger.info(f"  process_uch1_csv: {hasattr(CSVReportManager, 'process_uch1_csv')}")
            logger.info(f"  process_uch2_csv: {hasattr(CSVReportManager, 'process_uch2_csv')}")
            logger.info(f"  get_total_stats: {hasattr(CSVReportManager, 'get_total_stats')}")
            
            if not hasattr(CSVReportManager, 'process_uch1_csv'):
                raise AttributeError("CSVReportManager.process_uch1_csv не найден!")
                
            email_settings = config.get("email_settings", EMAIL_SETTINGS)
            
            if not email_settings.get("email") or not email_settings.get("password"):
                return {"status": "error", "message": "Настройки почты не указаны"}
            
            # Подключаемся к почтовому серверу
            mail = imaplib.IMAP4_SSL(email_settings["imap_server"])
            mail.login(email_settings["email"], email_settings["password"])
            mail.select(email_settings["folder"])
            
            # Ищем ВСЕ письма
            result, data = mail.search(None, 'UNSEEN')
            
            if result != 'OK':
                return {"status": "error", "message": "Ошибка поиска писем"}
            
            email_ids = data[0].split()
            
            if not email_ids:
                DataCache.update_email_status("Нет писем", datetime.now(), "reports")
                return {
                    "status": "success", 
                    "message": "Нет писем", 
                    "count": 0,
                    "specs_results": {},
                    "reports_results": {}
                }
            
            # Списки для файлов разных типов
            spec_files = {"Лист1.csv": None, "Лист2.csv": None}
            report_files = {"uch1": None, "uch2": None}
            
            for email_id in email_ids:
                try:
                    result, msg_data = mail.fetch(email_id, '(RFC822)')
                    if result != 'OK':
                        continue
                    
                    msg = email.message_from_bytes(msg_data[0][1])
                    
                    # Проверяем тему письма
                    subject_header = decode_header(msg["Subject"])
                    subject = ""
                    for part, encoding in subject_header:
                        if isinstance(part, bytes):
                            try:
                                subject += part.decode(encoding or 'utf-8')
                            except:
                                subject += str(part)
                        else:
                            subject += str(part)
                    
                    logger.info(f"Письмо: {subject[:100]}")
                    
                    # Проверяем вложения
                    for part in msg.walk():
                        if part.get_content_maintype() == 'multipart':
                            continue
                        
                        filename = part.get_filename()
                        if not filename:
                            continue
                        
                        # Декодируем имя файла
                        filename_header = decode_header(filename)
                        decoded_filename = ""
                        for part_bytes, encoding in filename_header:
                            if isinstance(part_bytes, bytes):
                                try:
                                    decoded_filename += part_bytes.decode(encoding or 'utf-8')
                                except:
                                    try:
                                        decoded_filename += part_bytes.decode('cp1251')
                                    except:
                                        decoded_filename += part_bytes.decode('latin-1', errors='ignore')
                            else:
                                decoded_filename += str(part_bytes)
                        
                        filename = decoded_filename
                        
                        # Логируем имя файла
                        logger.info(f"Найден файл: {filename}")
                        
                        # Проверяем, что это CSV файл
                        if not filename.lower().endswith('.csv'):
                            continue
                        
                        # Проверяем тип файла
                        file_data = part.get_payload(decode=True)
                        if not file_data:
                            continue
                        
                        # ТОЧНАЯ ПРОВЕРКА ИМЕНИ ФАЙЛА
                        filename_lower = filename.lower()
                        
                        # 1. Проверяем характеристики товаров (ТОЧНОЕ СОВПАДЕНИЕ)
                        if filename == "Лист1.csv" or filename_lower == "лист1.csv":
                            # Сохраняем файл характеристик товаров
                            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                            unique_filename = f"Лист1_{timestamp}.csv"
                            filepath = os.path.join(SPECS_DIR, unique_filename)
                            
                            with open(filepath, 'wb') as f:
                                f.write(file_data)
                            
                            spec_files["Лист1.csv"] = filepath
                            logger.info(f"✅ Найден файл характеристик товаров: {filename}")
                            
                        elif filename == "Лист2.csv" or filename_lower == "лист2.csv":
                            # Сохраняем файл кодов сборок
                            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                            unique_filename = f"Лист2_{timestamp}.csv"
                            filepath = os.path.join(SPECS_DIR, unique_filename)
                            
                            with open(filepath, 'wb') as f:
                                f.write(file_data)
                            
                            spec_files["Лист2.csv"] = filepath
                            logger.info(f"✅ Найден файл кодов сборок: {filename}")
                        
                        # 2. Проверяем отчеты участков (ПО ШАБЛОНУ)
                        elif filename_lower.startswith('uch1_report_') and filename_lower.endswith('.csv'):
                            # Сохраняем файл отчета уч.1
                            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                            unique_filename = f"uch1_{timestamp}.csv"
                            filepath = os.path.join(REPORTS_DIR, unique_filename)
                            
                            with open(filepath, 'wb') as f:
                                f.write(file_data)
                            
                            report_files["uch1"] = filepath
                            logger.info(f"✅ Найден файл отчета уч.1: {filename}")
                            
                        elif filename_lower.startswith('uch2_report_') and filename_lower.endswith('.csv'):
                            # Сохраняем файл отчета уч.2
                            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                            unique_filename = f"uch2_{timestamp}.csv"
                            filepath = os.path.join(REPORTS_DIR, unique_filename)
                            
                            with open(filepath, 'wb') as f:
                                f.write(file_data)
                            
                            report_files["uch2"] = filepath
                            logger.info(f"✅ Найден файл отчета уч.2: {filename}")
                        
                        else:
                            logger.info(f"Пропускаем неизвестный файл: {filename}")
                
                except Exception as e:
                    logger.error(f"Ошибка обработки письма {email_id}: {e}", exc_info=True)
                    continue
            
            mail.close()
            mail.logout()
            
            # Обрабатываем файлы характеристик
            specs_results = {}
            
            # Обрабатываем Лист1.csv (товары)
            if spec_files["Лист1.csv"] and os.path.exists(spec_files["Лист1.csv"]):
                try:
                    result = await ProductManager.process_products_csv(
                        spec_files["Лист1.csv"], 
                        os.path.basename(spec_files["Лист1.csv"])
                    )
                    specs_results["products"] = result
                    
                    # Архивируем файл
                    archive_dir = os.path.join(SPECS_DIR, "processed")
                    os.makedirs(archive_dir, exist_ok=True)
                    archive_path = os.path.join(archive_dir, os.path.basename(spec_files["Лист1.csv"]))
                    os.rename(spec_files["Лист1.csv"], archive_path)
                    logger.info(f"Файл товаров архивирован: {archive_path}")
                except Exception as e:
                    logger.error(f"Ошибка обработки файла товаров: {e}", exc_info=True)
                    specs_results["products"] = {"status": "error", "message": str(e)}
            
            # Обрабатываем Лист2.csv (сборки)
            if spec_files["Лист2.csv"] and os.path.exists(spec_files["Лист2.csv"]):
                try:
                    result = await ProductManager.process_assemblies_csv(
                        spec_files["Лист2.csv"], 
                        os.path.basename(spec_files["Лист2.csv"])
                    )
                    specs_results["assemblies"] = result
                    
                    # Архивируем файл
                    archive_dir = os.path.join(SPECS_DIR, "processed")
                    os.makedirs(archive_dir, exist_ok=True)
                    archive_path = os.path.join(archive_dir, os.path.basename(spec_files["Лист2.csv"]))
                    os.rename(spec_files["Лист2.csv"], archive_path)
                    logger.info(f"Файл сборок архивирован: {archive_path}")
                except Exception as e:
                    logger.error(f"Ошибка обработки файла сборок: {e}", exc_info=True)
                    specs_results["assemblies"] = {"status": "error", "message": str(e)}
            
            # Обрабатываем файлы отчетов
            reports_results = {}
            
            # Обрабатываем файл уч.1
            if report_files["uch1"] and os.path.exists(report_files["uch1"]):
                try:
                    # Проверяем существование метода перед вызовом
                    if not hasattr(CSVReportManager, 'process_uch1_csv'):
                        logger.error("❌ Метод CSVReportManager.process_uch1_csv не найден!")
                        reports_results["uch1"] = {"status": "error", "message": "Метод process_uch1_csv не найден"}
                    else:
                        result = await CSVReportManager.process_uch1_csv(
                            report_files["uch1"], 
                            os.path.basename(report_files["uch1"])
                        )
                        reports_results["uch1"] = result
                        
                        # Удаляем временный файл
                        os.remove(report_files["uch1"])
                        logger.info(f"Удален временный файл отчета: {report_files['uch1']}")
                except Exception as e:
                    logger.error(f"❌ Ошибка обработки файла уч.1: {e}", exc_info=True)
                    reports_results["uch1"] = {"status": "error", "message": str(e)}
            
            # Обрабатываем файл уч.2
            if report_files["uch2"] and os.path.exists(report_files["uch2"]):
                try:
                    # Проверяем существование метода перед вызовом
                    if not hasattr(CSVReportManager, 'process_uch2_csv'):
                        logger.error("❌ Метод CSVReportManager.process_uch2_csv не найден!")
                        reports_results["uch2"] = {"status": "error", "message": "Метод process_uch2_csv не найден"}
                    else:
                        result = await CSVReportManager.process_uch2_csv(
                            report_files["uch2"], 
                            os.path.basename(report_files["uch2"])
                        )
                        reports_results["uch2"] = result
                        
                        # Удаляем временный файл
                        os.remove(report_files["uch2"])
                        logger.info(f"Удален временный файл отчета: {report_files['uch2']}")
                except Exception as e:
                    logger.error(f"❌ Ошибка обработки файла уч.2: {e}", exc_info=True)
                    reports_results["uch2"] = {"status": "error", "message": str(e)}
            
            # Формируем общий статус
            status_parts = []
            
            # Статус для характеристик
            if "products" in specs_results:
                if specs_results["products"]["status"] == "success":
                    rows = specs_results["products"].get('products_processed', 0)
                    status_parts.append(f"товаров: {rows}")
                elif specs_results["products"]["status"] == "skipped":
                    status_parts.append("товары: дубликат")
            
            if "assemblies" in specs_results:
                if specs_results["assemblies"]["status"] == "success":
                    rows = specs_results["assemblies"].get('assemblies_processed', 0)
                    status_parts.append(f"сборок: {rows}")
                elif specs_results["assemblies"]["status"] == "skipped":
                    status_parts.append("сборки: дубликат")
            
            # Статус для отчетов
            if "uch1" in reports_results:
                if reports_results["uch1"]["status"] == "success":
                    rows = reports_results["uch1"].get('rows_processed', 0)
                    status_parts.append(f"уч.1: {rows} зап.")
                elif reports_results["uch1"]["status"] == "skipped":
                    status_parts.append("уч.1: дубликат")
            
            if "uch2" in reports_results:
                if reports_results["uch2"]["status"] == "success":
                    rows = reports_results["uch2"].get('rows_processed', 0)
                    status_parts.append(f"уч.2: {rows} зап.")
                elif reports_results["uch2"]["status"] == "skipped":
                    status_parts.append("уч.2: дубликат")
            
            if not status_parts:
                status = "Нет новых файлов"
            else:
                status = f"Обработано: {', '.join(status_parts)}"
            
            DataCache.update_email_status(status, datetime.now(), "all")
            
            return {
                "status": "success", 
                "message": status,
                "emails_count": len(email_ids),
                "specs_results": specs_results,
                "reports_results": reports_results
            }
                
        except Exception as e:
            logger.error(f"Ошибка проверки почты: {e}", exc_info=True)
            DataCache.update_email_status(f"Ошибка: {str(e)[:50]}", datetime.now(), "all")
            return {"status": "error", "message": f"Ошибка: {str(e)}"}
    
    # Старые методы для обратной совместимости
    @staticmethod
    async def check_email_for_specs() -> Dict:
        """Проверка почты на наличие характеристик (устаревший метод)"""
        result = await EmailManager.check_all_emails()
        return {
            "status": result["status"],
            "message": result["message"],
            "results": result.get("specs_results", {})
        }
    
    @staticmethod
    async def check_email_for_reports() -> Dict:
        """Проверка почты на наличие отчетов (устаревший метод)"""
        result = await EmailManager.check_all_emails()
        return {
            "status": result["status"],
            "message": result["message"],
            "results": result.get("reports_results", {})
        }

# ==================== МЕНЕДЖЕР ОТЧЕТОВ ====================

class ReportManager:
    """Управление отчетами Excel"""
    
    @staticmethod
    def clean_quantity(value) -> int:
        """Очистка значения количества"""
        if pd.isna(value):
            return 0
        
        s = str(value).strip()
        
        if s in ["", "нет", "отсутствует", "-", "0"]:
            return 0
        
        s = s.replace(',', '.')
        cleaned = ''.join(ch for ch in s if ch.isdigit() or ch == '.')
        
        if not cleaned:
            return 0
        
        try:
            return int(float(cleaned))
        except:
            return 0
    
    @staticmethod
    async def load_excel_data(section: str, force_reload: bool = False) -> Optional[Dict]:
        """Загрузка данных из Excel файла"""
        try:
            pattern = os.path.join(REPORTS_DIR, f"{section}_*.xls*")
            files = glob.glob(pattern)
            
            if not files:
                logger.warning(f"Файлы для {section} не найдены")
                return None
            
            latest_file = max(files, key=os.path.getmtime)
            logger.info(f"Чтение файла: {os.path.basename(latest_file)}")
            
            # Определяем настройки для каждого участка
            if section == "uch1":
                settings = {
                    "sheet": "Маркировка.",
                    "usecols": ["К. т.", "Наименование товара", "Кол-во", "Состояние", "Промо", "Фактическая дата окончания маркировки"],
                    "quantity_col": "Кол-во"
                }
            else:  # uch2
                settings = {
                    "sheet": "Маркировка товара",
                    "usecols": ["Код товара", "Наименование товара", "Количество", "Состояние", "Промо", "Фактическая дата окончания маркировки"],
                    "quantity_col": "Количество"
                }
            
            try:
                # Пытаемся прочитать файл
                df = pd.read_excel(
                    latest_file,
                    sheet_name=settings["sheet"],
                    header=0,
                    engine='openpyxl',
                    dtype=str
                )
                
                # Проверяем наличие всех необходимых колонок
                required_cols = ["Наименование товара", "Состояние", "Фактическая дата окончания маркировки", "Промо", settings["quantity_col"]]
                missing_cols = [col for col in required_cols if col not in df.columns]
                
                if missing_cols:
                    logger.warning(f"В файле отсутствуют колонки: {missing_cols}")
                    logger.info(f"Доступные колонки: {list(df.columns)}")
                    
                    # Пробуем найти похожие колонки
                    col_mapping = {}
                    for required in required_cols:
                        for actual in df.columns:
                            if required.lower() in actual.lower() or actual.lower() in required.lower():
                                col_mapping[required] = actual
                                break
                    
                    if "Наименование товара" not in col_mapping:
                        logger.error(f"Не найдена обязательная колонка 'Наименование товара'")
                        return None
                    
                    # Переименовываем колонки
                    df = df.rename(columns=col_mapping)
                
            except Exception as e:
                logger.error(f"Ошибка чтения Excel файла: {e}")
                return None
            
            # Удаляем пустые строки
            df = df.dropna(subset=["Наименование товара"], how="all")
            
            # Очищаем количество
            if settings["quantity_col"] in df.columns:
                df[settings["quantity_col"]] = df[settings["quantity_col"]].apply(
                    ReportManager.clean_quantity
                )
            else:
                df[settings["quantity_col"]] = 0
            
            # Проверяем наличие колонки "Промо"
            if "Промо" not in df.columns:
                df["Промо"] = pd.NA
            
            # Фильтры
            base_mask = (
                (~df["Состояние"].astype(str).str.contains("Завершено", case=False, na=True)) &
                (df["Фактическая дата окончания маркировки"].isna())
            )
            
            promo_mask = base_mask & df["Промо"].notna()
            
            base_df = df[base_mask]
            promo_df = df[promo_mask]
            
            # Сохраняем в БД
            await ReportManager.save_report_to_db(
                section=section,
                file_name=os.path.basename(latest_file),
                positions=len(base_df),
                quantity=int(base_df[settings["quantity_col"]].sum()) if not base_df.empty else 0,
                promo_positions=len(promo_df),
                promo_quantity=int(promo_df[settings["quantity_col"]].sum()) if not promo_df.empty else 0
            )
            
            # Формируем результат
            result = {
                "base": {
                    "positions": len(base_df),
                    "quantity": int(base_df[settings["quantity_col"]].sum()) if not base_df.empty else 0,
                    "source_file": os.path.basename(latest_file),
                    "file_time": os.path.getmtime(latest_file),
                    "file_date": datetime.fromtimestamp(os.path.getmtime(latest_file))
                },
                "promo": {
                    "positions": len(promo_df),
                    "quantity": int(promo_df[settings["quantity_col"]].sum()) if not promo_df.empty else 0
                },
                "details": {
                    "base": base_df.head(100).values.tolist() if not base_df.empty else [],
                    "promo": promo_df.head(100).values.tolist() if not promo_df.empty else []
                }
            }
            
            # Сохраняем в кэш
            DataCache.set_report(section, result)
            
            logger.info(f"✅ Отчет {section} загружен в кэш")
            return result
            
        except Exception as e:
            logger.error(f"Ошибка загрузки {section}: {e}", exc_info=True)
            return None
    
    @staticmethod
    async def save_report_to_db(
        section: str,
        file_name: str,
        positions: int,
        quantity: int,
        promo_positions: int = 0,
        promo_quantity: int = 0
    ):
        """Сохранение отчета в БД"""
        try:
            await Database.execute('''
                INSERT INTO reports 
                (section, file_name, positions, quantity, promo_positions, promo_quantity)
                VALUES (?, ?, ?, ?, ?, ?)
            ''', (section, file_name, positions, quantity, promo_positions, promo_quantity))
        except Exception as e:
            logger.error(f"Ошибка сохранения отчета: {e}")
    
    @staticmethod
    async def get_latest_report(section: str) -> Optional[Dict]:
        """Получение последнего отчета"""
        try:
            # Пробуем получить из кэша
            cached = DataCache.get_report(section)
            if cached:
                return cached
            
            # Если в кэше нет, загружаем из файла
            logger.info(f"Загрузка отчета {section} из файла...")
            data = await ReportManager.load_excel_data(section, force_reload=True)
            
            if data:
                return data
            
            # Если файла нет, пробуем получить из БД
            report = await Database.fetch_one('''
                SELECT * FROM reports 
                WHERE section = ? 
                ORDER BY created_at DESC 
                LIMIT 1
            ''', (section,))
            
            if report:
                columns = ['id', 'section', 'file_name', 'file_date', 
                          'positions', 'quantity', 'promo_positions', 
                          'promo_quantity', 'created_at']
                report_dict = dict(zip(columns, report))
                
                # Преобразуем в формат, совместимый с кэшем
                result = {
                    "base": {
                        "positions": report_dict['positions'],
                        "quantity": report_dict['quantity'],
                        "source_file": report_dict['file_name'],
                        "file_time": None,
                        "file_date": parse_sqlite_datetime(report_dict['file_date']) if report_dict['file_date'] else None
                    },
                    "promo": {
                        "positions": report_dict['promo_positions'],
                        "quantity": report_dict['promo_quantity']
                    },
                    "details": {
                        "base": [],
                        "promo": []
                    }
                }
                
                DataCache.set_report(section, result)
                return result
                
        except Exception as e:
            logger.error(f"Ошибка получения отчета: {e}")
        return None
    
    @staticmethod
    async def get_total_report() -> Dict:
        """Получение сводного отчета"""
        try:
            # Пробуем получить из кэша
            cached = DataCache.get_total_report()
            if cached:
                return cached
            
            uch1 = await ReportManager.get_latest_report("uch1")
            uch2 = await ReportManager.get_latest_report("uch2")
            
            total_positions = (uch1['base']['positions'] if uch1 else 0) + (uch2['base']['positions'] if uch2 else 0)
            total_quantity = (uch1['base']['quantity'] if uch1 else 0) + (uch2['base']['quantity'] if uch2 else 0)
            total_promo_positions = (uch1['promo']['positions'] if uch1 else 0) + (uch2['promo']['positions'] if uch2 else 0)
            total_promo_quantity = (uch1['promo']['quantity'] if uch1 else 0) + (uch2['promo']['quantity'] if uch2 else 0)
            
            result = {
                "total_positions": total_positions,
                "total_quantity": total_quantity,
                "total_promo_positions": total_promo_positions,
                "total_promo_quantity": total_promo_quantity,
                "uch1": uch1,
                "uch2": uch2
            }
            
            DataCache.set_total_report(result)
            return result
            
        except Exception as e:
            logger.error(f"Ошибка сводного отчета: {e}")
            return {
                "total_positions": 0,
                "total_quantity": 0,
                "total_promo_positions": 0,
                "total_promo_quantity": 0
            }

# ==================== ОБРАБОТКА ФОТО ====================

def decode_barcode_from_image(image_data: bytes) -> Optional[str]:
    """Декодирование штрих-кода или QR-кода из изображения"""
    if not HAS_SCANNER:
        return None
    
    try:
        # Преобразуем байты в изображение
        image = Image.open(io.BytesIO(image_data))
        
        # Увеличиваем размер для лучшего распознавания
        width, height = image.size
        if width < 400 or height < 400:
            new_width = max(width * 2, 400)
            new_height = max(height * 2, 400)
            image = image.resize((new_width, new_height), Image.Resampling.LANCZOS)
        
        # Конвертируем в оттенки серого для лучшего распознавания
        if image.mode != 'L':
            image = image.convert('L')
        
        # Преобразуем в numpy array для OpenCV
        np_image = np.array(image)
        
        # Улучшаем контраст
        np_image = cv2.convertScaleAbs(np_image, alpha=1.5, beta=0)
        
        # Применяем пороговую обработку для черно-белого изображения
        _, np_image = cv2.threshold(np_image, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
        
        # Распознаем коды
        decoded_objects = decode(np_image)
        
        if decoded_objects:
            # Берем первый распознанный код
            decoded_obj = decoded_objects[0]
            code_type = decoded_obj.type
            code_data = decoded_obj.data.decode('utf-8')
            
            logger.info(f"Распознан код типа {code_type}: {code_data}")
            return code_data
        
        # Пробуем распознать без пороговой обработки
        np_image = np.array(image.convert('L'))
        decoded_objects = decode(np_image)
        
        if decoded_objects:
            decoded_obj = decoded_objects[0]
            code_data = decoded_obj.data.decode('utf-8')
            logger.info(f"Распознан код (без обработки): {code_data}")
            return code_data
        
        return None
        
    except Exception as e:
        logger.error(f"Ошибка декодирования кода: {e}")
        return None

# ==================== МЕНЕДЖЕР ПОЛЬЗОВАТЕЛЕЙ ====================

class UserManager:
    """Управление пользователями"""
    
    @staticmethod
    async def get_user(telegram_id: int):
        """Получение пользователя из БД"""
        try:
            user = await Database.fetch_one(
                "SELECT * FROM users WHERE telegram_id = ?",
                (telegram_id,)
            )
            
            if user:
                columns = ['id', 'telegram_id', 'username', 'first_name', 'last_name',
                          'middle_name', 'organization', 'role', 'permissions',
                          'registered_at', 'last_activity']
                return dict(zip(columns, user))
            
            return None
        except Exception as e:
            logger.error(f"Ошибка получения пользователя: {e}")
            return None
    
    @staticmethod
    async def update_activity(telegram_id: int):
        """Обновление времени последней активности"""
        try:
            await Database.execute(
                "UPDATE users SET last_activity = CURRENT_TIMESTAMP WHERE telegram_id = ?",
                (telegram_id,)
            )
        except Exception as e:
            logger.error(f"Ошибка обновления активности: {e}")
    
    @staticmethod
    async def get_user_stats(telegram_id: int) -> Dict:
        """Получение статистики пользователя"""
        try:
            # Получаем пользователя
            user = await UserManager.get_user(telegram_id)
            if not user:
                return {}
            
            # Получаем количество сканирований
            scans = await Database.fetch_one(
                "SELECT COUNT(*) as total_scans FROM scans WHERE user_id = ?",
                (user['id'],)
            )
            
            return {
                "user": user,
                "total_scans": scans[0] if scans else 0
            }
        except Exception as e:
            logger.error(f"Ошибка получения статистики: {e}")
            return {}
    
    @staticmethod
    async def get_all_users_stats():
        """Получение статистики всех пользователей"""
        try:
            # Получаем всех пользователей с их сканированиями
            users_stats = await Database.fetch_all('''
                SELECT 
                    u.id,
                    u.telegram_id,
                    u.first_name,
                    u.last_name,
                    u.role,
                    u.organization,
                    COUNT(s.id) as total_scans,
                    MAX(s.scanned_at) as last_scan
                FROM users u
                LEFT JOIN scans s ON u.id = s.user_id
                GROUP BY u.id
                ORDER BY u.role, u.last_name
            ''')
            
            # Получаем общую статистику
            total_stats = await Database.fetch_one('''
                SELECT 
                    COUNT(DISTINCT u.id) as total_users,
                    COUNT(s.id) as total_scans,
                    COUNT(DISTINCT CASE WHEN u.role = 'admin' THEN u.id END) as admin_count,
                    COUNT(DISTINCT CASE WHEN u.role = 'specialist' THEN u.id END) as specialist_count,
                    COUNT(DISTINCT CASE WHEN u.role = 'marker' THEN u.id END) as marker_count
                FROM users u
                LEFT JOIN scans s ON u.id = s.user_id
            ''')
            
            return {
                "users_stats": users_stats,
                "total_stats": total_stats
            }
        except Exception as e:
            logger.error(f"Ошибка получения статистики всех пользователей: {e}")
            return {}
    
    @staticmethod
    async def change_user_role(telegram_id: int, new_role: str) -> bool:
        """Изменение роли пользователя"""
        try:
            await Database.execute(
                "UPDATE users SET role = ? WHERE telegram_id = ?",
                (new_role, telegram_id)
            )
            return True
        except Exception as e:
            logger.error(f"Ошибка изменения роли: {e}")
            return False
    
    @staticmethod
    async def get_all_users():
        """Получение всех пользователей"""
        try:
            users = await Database.fetch_all('''
                SELECT telegram_id, first_name, last_name, role, organization
                FROM users ORDER BY role, last_name
            ''')
            return users
        except Exception as e:
            logger.error(f"Ошибка получения пользователей: {e}")
            return []

# ==================== СОСТОЯНИЯ ====================

class RegistrationStates(StatesGroup):
    """Состояния регистрации"""
    waiting_role = State()
    waiting_specialist_password = State()
    waiting_last_name = State()
    waiting_first_name = State()
    waiting_middle_name = State()
    waiting_organization = State()

class ScanStates(StatesGroup):
    """Состояния сканирования"""
    waiting_photo = State()

class AdminStates(StatesGroup):
    """Состояния админ-панели"""
    waiting_user_for_role_change = State()
    waiting_new_role = State()

class ProductStates(StatesGroup):
    """Состояния работы с товарами"""
    waiting_product_search = State()
    waiting_product_code = State()
    waiting_assembly_code = State()
    waiting_product_edit_field = State()
    waiting_product_edit_value = State()
    waiting_report_email = State()  # <-- НОВОЕ состояние для ввода почты
    waiting_email_confirmation = State()  # <-- НОВОЕ состояние для подтверждения почты

class MarkerOperationStates(StatesGroup):
    """Состояния операций маркировщиков"""
    waiting_confirmation = State()
    processing_operation = State()
    waiting_start_date = State()
    waiting_end_date = State()

class AdminMarkerStates(StatesGroup):
    """Состояния админ-просмотра операций маркировщиков"""
    waiting_date = State()
    waiting_user_selection = State()
    waiting_assembly_code = State()
    viewing_operations = State()  # <- ОЧЕНЬ ВАЖНО! Это состояние используем
    waiting_period_type = State()
    waiting_admin_start_date = State()
    waiting_admin_end_date = State()
    waiting_organization_filter = State()    employees_waiting_period_type = State()    employees_waiting_start_date = State()    employees_waiting_end_date = State()    employees_waiting_organization = State()

# ==================== КЛАВИАТУРЫ ====================

def create_main_menu_keyboard(role: str):
    """Создание главного меню в зависимости от роли"""
    if role == "admin":
        keyboard = [
            [KeyboardButton(text="📊 ОТЧЕТЫ")],
            [KeyboardButton(text="👥 ПОЛЬЗОВАТЕЛИ")],
            [KeyboardButton(text="📦 БАЗА ТОВАРОВ")],
            [KeyboardButton(text="📈 СТАТИСТИКА")],
            [KeyboardButton(text="📷 СКАНИРОВАТЬ")],
            [KeyboardButton(text="⚙️ НАСТРОЙКИ")]
        ]
    elif role == "specialist":
        keyboard = [
            [KeyboardButton(text="📊 ОТЧЕТЫ")],
            [KeyboardButton(text="📦 БАЗА ТОВАРОВ")],
            [KeyboardButton(text="📈 СТАТИСТИКА")],
            [KeyboardButton(text="📷 СКАНИРОВАТЬ")],
            [KeyboardButton(text="⚙️ НАСТРОЙКИ")]
        ]
    else:  # marker
        keyboard = [
            [KeyboardButton(text="📷 СКАНИРОВАТЬ")],
            [KeyboardButton(text="📈 МОЯ СТАТИСТИКА")],  # <-- Изменено с МОИ СКАНИРОВАНИЯ на МОЯ СТАТИСТИКА
        ]
    
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_reports_menu_keyboard():
    """Создание меню отчетов"""
    keyboard = [
        [KeyboardButton(text="📊 СВОДНЫЙ ОТЧЕТ")],
        [KeyboardButton(text="📈 УЧАСТОК 1")],
        [KeyboardButton(text="📉 УЧАСТОК 2")],
        [KeyboardButton(text="📧 ПРОВЕРИТЬ ПОЧТУ")],
        [KeyboardButton(text="🔄 ОБНОВИТЬ ОТЧЕТЫ")],
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_admin_stats_menu_keyboard():
    """Создание меню административной статистики"""
    keyboard = [
        [KeyboardButton(text="📈 ПОЛНЫЙ ОТЧЕТ ПО ОПЕРАЦИЯМ")],  # Новая кнопка        [KeyboardButton(text="👥 ОТЧЕТ ПО СОТРУДНИКАМ")],  # Новая кнопка
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)
def create_users_menu_keyboard():
    """Создание меню пользователей"""
    keyboard = [
        [KeyboardButton(text="👥 СПИСОК ПОЛЬЗОВАТЕЛЕЙ")],
        [KeyboardButton(text="📊 СТАТИСТИКА ПОЛЬЗОВАТЕЛЕЙ")],
        [KeyboardButton(text="👑 ИЗМЕНИТЬ ПРАВА")],
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_stats_menu_keyboard():
    """Создание меню статистики"""
    keyboard = [
        [KeyboardButton(text="📊 ОБЩАЯ СТАТИСТИКА")],
        [KeyboardButton(text="📈 МОЯ СТАТИСТИКА")],
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_settings_menu_keyboard(role: str):
    """Создание меню настроек"""
    keyboard = [
        [KeyboardButton(text="ℹ️ ПОМОЩЬ")],
        [KeyboardButton(text="🔄 ОБНОВИТЬ ДАННЫЕ")]
    ]
    if role == "admin":
        keyboard.insert(0, [KeyboardButton(text="📧 НАСТРОЙКИ ПОЧТЫ")])
    keyboard.append([KeyboardButton(text="🔙 НАЗАД")])
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_products_menu_keyboard():
    """Создание меню товаров"""
    keyboard = [
        [KeyboardButton(text="🔍 ПОИСК ТОВАРА")],
        [KeyboardButton(text="📦 ПОИСК СБОРКИ")],
        [KeyboardButton(text="📊 СТАТИСТИКА БАЗЫ")],
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_back_keyboard():
    """Создание клавиатуры только с кнопкой назад"""
    keyboard = [[KeyboardButton(text="🔙 НАЗАД")]]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=True)

def create_my_scans_menu_keyboard():
    """Создание меню моих сканирований"""
    keyboard = [
        [KeyboardButton(text="📋 ПОСЛЕДНИЕ СКАНИРОВАНИЯ")],
        [KeyboardButton(text="📊 СТАТИСТИКА ПО ДНЯМ")],
        [KeyboardButton(text="📄 ДЕТАЛЬНЫЙ ОТЧЕТ ЗА ПЕРИОД")], # Новая кнопка
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_organizations_keyboard():
    """Создание клавиатуры для выбора организации"""
    keyboard = []
    for org in ORGANIZATIONS:
        keyboard.append([KeyboardButton(text=org)])
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_organizations_keyboard_with_all():
    """Создание клавиатуры для выбора организации с опцией 'Все'"""
    keyboard = [[KeyboardButton(text="Все организации")]]
    for org in ORGANIZATIONS:
        keyboard.append([KeyboardButton(text=org)])
    keyboard.append([KeyboardButton(text="🔙 НАЗАД")])
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_cancel_keyboard():
    """Создание клавиатуры с кнопкой отмены"""
    keyboard = [[KeyboardButton(text="❌ ОТМЕНА")]]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=True)

def create_product_actions_keyboard():
    """Создание клавиатуры действий с товаром"""
    keyboard = [
        [KeyboardButton(text="✏️ РЕДАКТИРОВАТЬ")],
        [KeyboardButton(text="📋 ПОДРОБНО")],
        [KeyboardButton(text="📦 СБОРКИ")],
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_product_edit_keyboard():
    """Создание клавиатуры для редактирования товара"""
    keyboard = [
        [KeyboardButton(text="📝 НАИМЕНОВАНИЕ")],
        [KeyboardButton(text="📦 КОЛИЧЕСТВО")],
        [KeyboardButton(text="⚖️ ВЕС ЕД.")],
        [KeyboardButton(text="📦 УПАКОВКА 2-ГО УР.")],
        [KeyboardButton(text="🏷️ СТИКЕР 35+")],
        [KeyboardButton(text="🏷️ СТИКЕР 35- ИЛИ УКЗ")],
        [KeyboardButton(text="🔗 АГРЕГАЦИЯ")],
        [KeyboardButton(text="🌸 ЦВЕТЫ")],
        [KeyboardButton(text="🍷 АЛКОГОЛЬ")],
        [KeyboardButton(text="🏷️ УКЗ")],
        [KeyboardButton(text="✅ ТОЛЬКО УКЗ")],
        [KeyboardButton(text="📊 КОЭФФИЦИЕНТ")],
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=True)

def create_marker_confirmation_keyboard():
    """Создание клавиатуры подтверждения для маркировщиков"""
    keyboard = [
        [KeyboardButton(text="✅ ВНЕСТИ")],
        [KeyboardButton(text="❌ ОТМЕНА")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=True)
# ==================== ГЛАВНЫЕ ОБРАБОТЧИКИ ====================

@router.message(Command("start"))
async def cmd_start(message: Message, state: FSMContext):
    """Обработка команды /start"""
    telegram_id = message.from_user.id
    username = message.from_user.username or ""
    
    # Обновляем активность при любом старте
    await UserManager.update_activity(telegram_id)
    
    # Проверяем, зарегистрирован ли пользователь
    user = await UserManager.get_user(telegram_id)
    
    if user:
        # Пользователь зарегистрирован - показываем меню
        await show_main_menu(message, user)
        return
    
    # Новый пользователь - начинаем регистрацию
    await state.update_data(
        telegram_id=telegram_id,
        username=username
    )
    
    # Проверяем, является ли пользователь админом из конфига
    if telegram_id in config["admin_ids"]:
        # Администратор - сразу регистрируем
        await message.answer(
            "👑 **ДОБРО ПОЖАЛОВАТЬ, АДМИНИСТРАТОР!**\n\n"
            "Начинаем регистрацию...\n\n"
            "📝 Введите вашу **ФАМИЛИЮ**:",
            reply_markup=ReplyKeyboardRemove()
        )
        await state.set_state(RegistrationStates.waiting_last_name)
        await state.update_data(role="admin")
    else:
        # Обычный пользователь - выбираем роль
        builder = InlineKeyboardBuilder()
        builder.button(text="🎯 Маркировщик", callback_data="role_marker")
        builder.button(text="👨‍💼 Специалист", callback_data="role_specialist")
        builder.adjust(1)
        
        await message.answer(
            "👋 **ДОБРО ПОЖАЛОВАТЬ!**\n\n"
            "Для использования бота необходимо пройти регистрацию.\n\n"
            "🎯 **Выберите вашу роль:**\n\n"
            "**Маркировщик** - сканирование штрих-кодов и QR-кодов\n"
            "**Специалист** - требуется пароль доступа",
            reply_markup=builder.as_markup()
        )
        await state.set_state(RegistrationStates.waiting_role)

@router.callback_query(F.data.startswith("role_"))
async def handle_role_selection(callback_query: types.CallbackQuery, state: FSMContext):
    """Обработка выбора роли через инлайн-кнопки"""
    try:
        role = callback_query.data.replace("role_", "")
        
        if role not in ["marker", "specialist"]:
            await callback_query.answer("Неверный выбор роли")
            return
        
        # Сохраняем выбранную роль в состояние
        await state.update_data(role=role)
        
        if role == "specialist":
            # Для специалиста запрашиваем пароль
            await callback_query.message.answer(
                "🔒 **ВВЕДИТЕ ПАРОЛЬ ДЛЯ СПЕЦИАЛИСТА:**\n\n"
                "Введите пароль для доступа к роли специалиста:",
                reply_markup=ReplyKeyboardRemove()
            )
            await state.set_state(RegistrationStates.waiting_specialist_password)
        else:
            # Для маркировщика сразу запрашиваем фамилию
            await callback_query.message.answer(
                "✅ **ВЫБРАНА РОЛЬ: МАРКИРОВЩИК**\n\n"
                "📝 Введите вашу **ФАМИЛИЮ**:",
                reply_markup=ReplyKeyboardRemove()
            )
            await state.set_state(RegistrationStates.waiting_last_name)
        
        # Подтверждаем обработку callback
        await callback_query.answer()
        
    except Exception as e:
        logger.error(f"Ошибка выбора роли: {e}")
        await callback_query.message.answer(
            "❌ Ошибка при выборе роли. Попробуйте снова командой /start"
        )

@router.message(Command("help"))
async def cmd_help(message: Message):
    """Команда помощи"""
    text = "ℹ️ **СПРАВКА ПО БОТУ**\n\n"
    
    text += "**👑 Администратор:**\n"
    text += "• ОТЧЕТЫ - сводные данные, участки, почта\n"
    text += "• ПОЛЬЗОВАТЕЛИ - список, статистика, права\n"
    text += "• БАЗА ТОВАРОВ - поиск и управление товарами\n"
    text += "• СТАТИСТИКА - общая и персональная\n"
    text += "• СКАНИРОВАТЬ - режим сканирования\n"
    text += "• НАСТРОЙКИ - помощь и обновления\n\n"
    
    text += "**👨‍💼 Специалист:**\n"
    text += "• ОТЧЕТЫ - сводные данные, участки, почта\n"
    text += "• БАЗА ТОВАРОВ - поиск и управление товарами\n"
    text += "• СТАТИСТИКА - общая статистика\n"
    text += "• СКАНИРОВАТЬ - режим сканирования\n"
    text += "• НАСТРОЙКИ - помощь и обновления\n\n"
    
    text += "**🎯 Маркировщик:**\n"
    text += "• СКАНИРОВАТЬ - режим сканирования\n"
    text += "• МОИ СКАНИРОВАНИЯ - история работы\n"
    text += "• МОЯ СТАТИСТИКА - персональная статистика\n\n"
    
    text += "**⚙️ Основные команды:**\n"
    text += "• /start - запустить бота\n"
    text += "• /help - показать справку\n"
    text += "• /stats - показать статистику\n"
    text += "• /scan - начать сканирование\n"
    
    await message.answer(text)

@router.message(F.text == "📊 ОБЩАЯ СТАТИСТИКА")
async def handle_general_stats_button(message: Message):
    """Обработка общей статистики для админа"""
    await handle_general_stats(message)

@router.message(Command("stats"))
async def cmd_stats(message: Message):
    """Команда статистики"""
    telegram_id = message.from_user.id
    user = await UserManager.get_user(telegram_id)
    
    if not user:
        await message.answer("❌ Сначала зарегистрируйтесь командой /start")
        return
    
    if user["role"] == "marker":
        # Для маркировщика показываем меню его статистики
        await show_marker_stats_menu(message)
    else:
        # Для админов/специалистов - показываем меню статистики
        await message.answer(
            "📈 **МЕНЮ СТАТИСТИКИ**\n\n"
            "Выберите действие:",
            reply_markup=ReplyKeyboardMarkup(
                keyboard=[
                    [KeyboardButton(text="📊 ОБЩАЯ СТАТИСТИКА")],
                    [KeyboardButton(text="🔙 НАЗАД")]
                ],
                resize_keyboard=True
            )
        )

@router.message(Command("scan"))
async def cmd_scan(message: Message, state: FSMContext):
    """Команда сканирования"""
    user = await UserManager.get_user(message.from_user.id)
    if not user:
        await message.answer("❌ Сначала зарегистрируйтесь командой /start")
        return
    
    await handle_scan_menu(message, state)

# ==================== ГЛАВНОЕ МЕНЮ ====================

async def show_main_menu(message: Message, user: Dict):    """Показ главного меню"""    role_display = ROLES.get(user["role"], user["role"])        await message.answer(        f"👋 **ДОБРО ПОЖАЛОВАТЬ, {user['first_name']}!**\n\n"        f"🎯 Роль: **{role_display}**\n"        f"🏢 Организация: **{user['organization']}**\n",        reply_markup=create_main_menu_keyboard(user["role"])    )

# ==================== ОБРАБОТЧИКИ ГЛАВНОГО МЕНЮ ====================

@router.message(F.text == "📊 ОТЧЕТЫ")
async def handle_reports_menu(message: Message):
    """Обработка меню отчетов"""
    await message.answer(
        "📊 **МЕНЮ ОТЧЕТОВ**\n\n"
        "Выберите действие:",
        reply_markup=create_reports_menu_keyboard()
    )

@router.message(F.text == "👥 ПОЛЬЗОВАТЕЛИ")
async def handle_users_menu(message: Message):
    """Обработка меню пользователей"""
    user = await UserManager.get_user(message.from_user.id)
    if user and user["role"] == "admin":
        await message.answer(
            "👥 **МЕНЮ ПОЛЬЗОВАТЕЛЕЙ**\n\n"
            "Выберите действие:",
            reply_markup=create_users_menu_keyboard()
        )
    else:
        await message.answer("❌ Доступ запрещен. Только администраторы могут управлять пользователями.")

@router.message(F.text == "📈 ПОЛНЫЙ ОТЧЕТ ПО ОПЕРАЦИЯМ")async def handle_admin_full_operations_report(message: Message, state: FSMContext):    """Обработка запроса полного отчета по операциям"""    user = await UserManager.get_user(message.from_user.id)    if not user or user["role"] != "admin":        await message.answer("❌ Доступ запрещен. Только администраторы.")        return        await message.answer(        "📈 **ПОЛНЫЙ ОТЧЕТ ПО ОПЕРАЦИЯМ МАРКИРОВЩИКОВ**\n\n"        "Выберите период:",        reply_markup=ReplyKeyboardMarkup(            keyboard=[                [KeyboardButton(text="📅 ОТЧЕТ ЗА ПЕРИОД")],                [KeyboardButton(text="📊 ОТЧЕТ ЗА ВСЕ ВРЕМЯ")],                [KeyboardButton(text="🔙 НАЗАД")]            ],            resize_keyboard=True        )    )    await state.set_state(AdminMarkerStates.waiting_period_type)    await state.update_data(report_type="operations")  # <-- ВАЖНО: указываем тип отчета
@router.message(F.text == "👥 ОТЧЕТ ПО СОТРУДНИКАМ")async def handle_employees_report(message: Message, state: FSMContext):    """Обработка запроса отчета по сотрудникам"""    user = await UserManager.get_user(message.from_user.id)    if not user or user["role"] != "admin":        await message.answer("❌ Доступ запрещен. Только администраторы.")        return        await message.answer(        "👥 **ОТЧЕТ ПО СОТРУДНИКАМ**\n\n"        "Генерирует сводный отчет с группировкой по дате и сотруднику.\n\n"        "Выберите период:",        reply_markup=ReplyKeyboardMarkup(            keyboard=[                [KeyboardButton(text="📅 ОТЧЕТ ЗА ПЕРИОД")],                [KeyboardButton(text="📊 ОТЧЕТ ЗА ВСЕ ВРЕМЯ")],                [KeyboardButton(text="🔙 НАЗАД")]            ],            resize_keyboard=True        )    )    # ИСПОЛЬЗУЕМ ОТДЕЛЬНОЕ СОСТОЯНИЕ    await state.set_state(AdminMarkerStates.employees_waiting_period_type)    @router.message(AdminMarkerStates.employees_waiting_period_type)async def handle_employees_period_type(message: Message, state: FSMContext):    """Обработка выбора периода для отчета по сотрудникам"""    if message.text == "🔙 НАЗАД":        await state.clear()        user = await UserManager.get_user(message.from_user.id)        if user and user["role"] == "admin":            await message.answer(                "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"                "Выберите действие:",                reply_markup=create_admin_stats_menu_keyboard()            )        return        if message.text == "📊 ОТЧЕТ ЗА ВСЕ ВРЕМЯ":        # За все время        from datetime import date        start_date = date(2020, 1, 1)        end_date = date.today()                await state.update_data(            employees_start_date=start_date,             employees_end_date=end_date        )        await message.answer(            "Выберите организацию для фильтрации (или 'Все'):",            reply_markup=create_organizations_keyboard_with_all()        )        await state.set_state(AdminMarkerStates.employees_waiting_organization)            elif message.text == "📅 ОТЧЕТ ЗА ПЕРИОД":        # Запросим даты        await message.answer(            "Введите начальную дату в формате **ДД.ММ.ГГГГ**:",            reply_markup=create_cancel_keyboard()        )        await state.set_state(AdminMarkerStates.employees_waiting_start_date)        @router.message(AdminMarkerStates.employees_waiting_start_date)async def handle_employees_start_date(message: Message, state: FSMContext):    """Обработка ввода начальной даты для отчета по сотрудникам"""    if message.text == "❌ ОТМЕНА":        await state.clear()        user = await UserManager.get_user(message.from_user.id)        if user and user["role"] == "admin":            await message.answer(                "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"                "Выберите действие:",                reply_markup=create_admin_stats_menu_keyboard()            )        return        try:        start_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()        await state.update_data(employees_start_date=start_date)        await message.answer(            "Введите конечную дату в формате **ДД.ММ.ГГГГ**:",            reply_markup=create_cancel_keyboard()        )        await state.set_state(AdminMarkerStates.employees_waiting_end_date)    except ValueError:        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")@router.message(AdminMarkerStates.employees_waiting_organization)async def handle_employees_organization(message: Message, state: FSMContext):    """Обработка выбора организации для отчета по сотрудникам"""    if message.text == "🔙 НАЗАД":        await state.clear()        user = await UserManager.get_user(message.from_user.id)        if user and user["role"] == "admin":            await message.answer(                "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"                "Выберите действие:",                reply_markup=create_admin_stats_menu_keyboard()            )        return        # Получаем выбранную организацию    selected_text = message.text.strip()    organization = None if selected_text == "Все организации" else selected_text        # Получаем данные из состояния    data = await state.get_data()    start_date = data.get('employees_start_date')    end_date = data.get('employees_end_date')        await message.answer("📊 Генерация отчета по сотрудникам...")        try:        # Генерация ОТЧЕТА ПО СОТРУДНИКАМ        excel_file = await generate_employee_excel_report(            start_date=start_date,            end_date=end_date,            organization=organization        )                # Отправляем файл пользователю        with open(excel_file, 'rb') as file:            await message.answer_document(                types.BufferedInputFile(file.read(), filename=os.path.basename(excel_file)),                caption=f"👥 Отчет по сотрудникам\nПериод: {start_date.strftime('%d.%m.%Y')} - {end_date.strftime('%d.%m.%Y')}"            )                # Простая клавиатура с двумя кнопками        keyboard = ReplyKeyboardMarkup(            keyboard=[                [KeyboardButton(text="📧 ОТПРАВИТЬ НА ПОЧТУ")],                [KeyboardButton(text="🔙 В МЕНЮ")]            ],            resize_keyboard=True        )                await message.answer(            "✅ Отчет по сотрудникам сформирован! Хотите отправить его на почту?",            reply_markup=keyboard        )        await state.update_data(excel_file_path=excel_file)                # Очищаем состояние        await state.clear()            except Exception as e:        logger.error(f"Ошибка генерации отчета по сотрудникам: {e}")        await message.answer(f"❌ Ошибка: {str(e)[:100]}")        await state.clear()@router.message(AdminMarkerStates.employees_waiting_end_date)async def handle_employees_end_date(message: Message, state: FSMContext):    """Обработка ввода конечной даты для отчета по сотрудникам"""    if message.text == "❌ ОТМЕНА":        await state.clear()        user = await UserManager.get_user(message.from_user.id)        if user and user["role"] == "admin":            await message.answer(                "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"                "Выберите действие:",                reply_markup=create_admin_stats_menu_keyboard()            )        return        try:        end_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()                data = await state.get_data()        start_date = data.get('employees_start_date')                if end_date < start_date:            await message.answer("❌ Конечная дата должна быть позже начальной. Попробуйте снова:")            return                await state.update_data(employees_end_date=end_date)        await message.answer(            "Выберите организацию для фильтрации (или 'Все'):",            reply_markup=create_organizations_keyboard_with_all()        )        await state.set_state(AdminMarkerStates.employees_waiting_organization)    except ValueError:        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")        
@router.message(F.text == "📧 ОТПРАВИТЬ ОТЧЕТ НА ПОЧТУ")
async def handle_admin_send_report_email(message: Message, state: FSMContext):
    """Обработка отправки отчета на почту"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "admin":
        await message.answer("❌ Доступ запрещен. Только администраторы.")
        return
    
    await message.answer(
        "📧 **ОТПРАВКА ОТЧЕТА НА ПОЧТУ**\n\n"
        "Эта функция отправит Excel отчет на почту shnyaka@eurotorg.by\n\n"
        "Выберите период для отчета:",
        reply_markup=ReplyKeyboardMarkup(
            keyboard=[
                [KeyboardButton(text="📅 ОТЧЕТ ЗА ПЕРИОД")],
                [KeyboardButton(text="📊 ОТЧЕТ ЗА ВСЕ ВРЕМЯ")],
                [KeyboardButton(text="🔙 НАЗАД")]
            ],
            resize_keyboard=True
        )
    )
    await state.set_state(AdminMarkerStates.waiting_period_type)
    await state.update_data(email_report=True)  # Флаг, что это отправка на почту

@router.message(F.text == "📦 БАЗА ТОВАРОВ")
async def handle_products_menu(message: Message):
    """Обработка меню товаров"""
    user = await UserManager.get_user(message.from_user.id)
    if user and user["role"] in ["admin", "specialist"]:
        await message.answer(
            "📦 **БАЗА ТОВАРОВ**\n\n"
            "Выберите действие:",
            reply_markup=create_products_menu_keyboard()
        )
    else:
        await message.answer("❌ Доступ запрещен. Только администраторы и специалисты могут работать с базой товаров.")

@router.message(F.text == "📈 СТАТИСТИКА")
async def handle_stats_menu(message: Message):
    """Обработка меню статистики"""
    user = await UserManager.get_user(message.from_user.id)
    
    if not user:
        await message.answer("❌ Пользователь не найден")
        return
    
    # Для админа показываем расширенное меню статистики
    if user["role"] == "admin":
        await message.answer(
            "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"
            "Выберите действие:",
            reply_markup=create_admin_stats_menu_keyboard()  # Используем специальную клавиатуру для админа
        )
    else:
        # Для других ролей показываем обычное меню
        await message.answer(
            "📈 **МЕНЮ СТАТИСТИКИ**\n\n"
            "Выберите действие:",
            reply_markup=create_stats_menu_keyboard()  # Обычная клавиатура
        )

@router.message(F.text == "📷 СКАНИРОВАТЬ")
async def handle_scan_menu(message: Message, state: FSMContext):
    """Обработка меню сканирования"""
    user = await UserManager.get_user(message.from_user.id)
    if not user:
        await message.answer("❌ Пользователь не найден")
        return
    
    if user["role"] == "marker":
        await message.answer(
            "📷 **СКАНИРОВАНИЕ КОДОВ СБОРОК**\n\n"
            "Вы можете:\n"
            "• Сделать фото штрих-кода\n"
            "• Выбрать фото из галереи\n"
            "Бот автоматически проверит код сборки в базе и покажет:\n"
            "✅ Код товара и наименование\n"
            "✅ Количество в сборке\n"
            "✅ Количество стикеров\n\n"
            "Сделайте фото или выберите из галереи.\n"
            "Для возврата в главное меню нажмите 🔙 НАЗАД",
            reply_markup=create_back_keyboard()
        )
    else:
        await message.answer(
            "📷 **СКАНИРОВАНИЕ И ПРОВЕРКА КОДОВ**\n\n"
            "**Для админов и специалистов:**\n"
            "• Проверка кодов сборок\n"
            "• Детальная информация о товарах\n"
            "• Проверка наличия характеристик\n"
            "• Расчет количества стикеров\n\n"
            "**Формат кода сборки:** XX12345678X\n"
            "(удаляются первые 2 и последняя 1 цифра)\n\n"
            "Отправьте фото или введите код сборки.\n"
            "Для возврата в главное меню нажмите 🔙 НАЗАД",
            reply_markup=create_back_keyboard()
        )
    
    await state.set_state(ScanStates.waiting_photo)

@router.message(F.text == "⚙️ НАСТРОЙКИ")
async def handle_settings_menu(message: Message):
    """Обработка меню настроек"""
    user = await UserManager.get_user(message.from_user.id)
    if user:
        await message.answer(
            "⚙️ **МЕНЮ НАСТРОЕК**\n\n"
            "Выберите действие:",
            reply_markup=create_settings_menu_keyboard(user["role"])
        )
    else:
        await message.answer("❌ Пользователь не найден")

@router.message(F.text == "📊 МОИ СКАНИРОВАНИЯ")
async def handle_my_scans_menu(message: Message):
    """Обработка меню моих сканирований"""
    user = await UserManager.get_user(message.from_user.id)
    if user and user["role"] == "marker":
        await message.answer(
            "📊 **МОИ СКАНИРОВАНИЯ**\n\n"
            "Выберите действие:",
            reply_markup=create_my_scans_menu_keyboard()
        )
    else:
        await message.answer("❌ Эта функция доступна только маркировщикам")

@router.message(F.text == "📈 МОЯ СТАТИСТИКА")
async def handle_my_stats_button(message: Message):
    """Обработка кнопки моей статистики (только для маркировщиков)"""
    user = await UserManager.get_user(message.from_user.id)
    
    if not user:
        await message.answer("❌ Пользователь не найден")
        return
    
    if user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    await show_marker_stats_menu(message)

async def show_marker_stats_menu(message: Message):
    """Показать меню статистики маркировщика"""
    keyboard = ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="📄 ОТЧЕТ ЗА СЕГОДНЯ")],
            [KeyboardButton(text="📅 ОТЧЕТ ЗА ТЕКУЩИЙ МЕСЯЦ")],
            [KeyboardButton(text="📆 ОТЧЕТ ЗА ПЕРИОД")],
            [KeyboardButton(text="🔙 НАЗАД")]
        ],
        resize_keyboard=True
    )
    
    await message.answer(
        "📈 **МОЯ СТАТИСТИКА**\n\n"
        "Выберите тип отчета:\n\n"
        "📄 **Отчет за сегодня** - все операции за сегодняшний день\n"
        "📅 **Отчет за текущий месяц** - с 1 числа текущего месяца\n"
        "📆 **Отчет за период** - выберите начальную и конечную даты",
        reply_markup=keyboard
    )

# ==================== ОБРАБОТЧИКИ КНОПКИ НАЗАД ====================

@router.message(F.text == "🔙 НАЗАД")
async def handle_back_button(message: Message, state: FSMContext):
    """Обработка кнопки назад"""
    current_state = await state.get_state()
    
    # Проверяем, если мы в состоянии ввода дат для отчета маркировщика
    if current_state in [MarkerOperationStates.waiting_start_date, MarkerOperationStates.waiting_end_date]:
        await state.clear()
        await show_marker_stats_menu(message)
        return
    
    # Проверяем, если мы в состоянии админского просмотра
    if current_state == AdminMarkerStates.viewing_operations:
        await state.clear()
        await state.set_state(ScanStates.waiting_photo)
        await message.answer(
            "📷 **СКАНИРОВАНИЕ И ПРОВЕРКА КОДОВ**\n\n"
            "Отправьте фото или введите код сборки.\n"
            "Для возврата в главное меню нажмите 🔙 НАЗАД",
            reply_markup=create_back_keyboard()
        )
        return
    
    if current_state is not None:
        # Если есть активное состояние, очищаем его
        await state.clear()
    
    user = await UserManager.get_user(message.from_user.id)
    if user:
        await show_main_menu(message, user)
    else:
        await message.answer("❌ Пользователь не найден")

@router.message(F.text == "✅ ВНЕСТИ ОПЕРАЦИЮ")
async def handle_admin_confirm_operation(message: Message, state: FSMContext):
    """Обработка подтверждения операции админом"""
    try:
        current_state = await state.get_state()
        logger.info(f"✅ Кнопка 'ВНЕСТИ ОПЕРАЦИЮ' нажата в состоянии {current_state}")
        
        user = await UserManager.get_user(message.from_user.id)
        if not user:
            await message.answer("❌ Пользователь не найден")
            await state.clear()
            return
        
        data = await state.get_data()
        operation_data = data.get('marker_operation')
        
        if not operation_data or 'products' not in operation_data:
            await message.answer("❌ Данные операции не найдены")
            await state.clear()
            return
        
        # Спрашиваем подтверждение
        await message.answer(
            f"⚠️ **ПОДТВЕРЖДЕНИЕ ОПЕРАЦИИ**\n\n"
            f"Вы собираетесь внести операцию как администратор:\n"
            f"🔢 Код сборки: **{operation_data['assembly_code']}**\n"
            f"📦 Товаров: **{len(operation_data['products'])}**\n\n"
            f"**Это действие сохранит операцию в базу данных.**\n\n"
            f"Подтвердить?",
            reply_markup=ReplyKeyboardMarkup(
                keyboard=[
                    [KeyboardButton(text="✅ ДА, ВНЕСТИ")],
                    [KeyboardButton(text="❌ ОТМЕНА")]
                ],
                resize_keyboard=True,
                one_time_keyboard=True
            )
        )
        
        await state.set_state(MarkerOperationStates.waiting_confirmation)
        
    except Exception as e:
        logger.error(f"Ошибка подтверждения операции админом: {e}", exc_info=True)
        await message.answer("❌ Ошибка при обработке операции")
        await state.clear()

@router.message(F.text.in_(["✅ ВНЕСТИ", "✅ ДА, ВНЕСТИ"]), MarkerOperationStates.waiting_confirmation)
async def handle_marker_confirm(message: Message, state: FSMContext):
    """Обработка подтверждения операции маркировщиком или админом"""
    try:
        user = await UserManager.get_user(message.from_user.id)
        if not user:
            await message.answer("❌ Пользователь не найден")
            await state.clear()
            return
        
        data = await state.get_data()
        operation_data = data.get('marker_operation')
        
        if not operation_data or 'products' not in operation_data:
            await message.answer("❌ Данные операции не найдены")
            await state.clear()
            return
        
        assembly_code = operation_data['assembly_code']
        
        # Определяем, кто вносит операцию
        is_admin = user["role"] in ["admin", "specialist"]
        role_text = "администратора" if is_admin else "маркировщика"
        
        # ПРОВЕРКА 1: Проверяем, была ли уже внесена вся сборка
        is_full_duplicate = await MarkerOperationsManager.check_full_assembly_duplicate(assembly_code)
        
        if is_full_duplicate:
            # Получаем информацию о дубликатах
            duplicates = await MarkerOperationsManager.check_assembly_duplicates(assembly_code)
            
            if duplicates:
                duplicate_text = f"🚫 **СБОРКА УЖЕ БЫЛА ВНЕСЕНА!**\n\n"
                duplicate_text += f"🔢 Код сборки: **{assembly_code}**\n"
                duplicate_text += f"📦 Уже внесено товаров: **{len(duplicates)}**\n\n"
                
                # Группируем по пользователям
                users_info = {}
                for dup in duplicates:
                    user_name = dup['user']
                    if user_name not in users_info:
                        users_info[user_name] = []
                    users_info[user_name].append(dup)
                
                for user_name, user_dups in users_info.items():
                    duplicate_text += f"👤 **{user_name}**:\n"
                    for i, dup in enumerate(user_dups[:2], 1):
                        product_name = dup['product_name'][:25] + "..." if len(dup['product_name']) > 25 else dup['product_name']
                        date_str = format_time_for_display(dup['operation_date'])
                        duplicate_text += f"   {i}. {dup['product_code']} - {product_name}\n"
                        duplicate_text += f"      📦 {dup['product_quantity']} шт. | 🕐 {date_str}\n"
                    
                    if len(user_dups) > 2:
                        duplicate_text += f"   ... и еще {len(user_dups) - 2} товаров\n"
                    duplicate_text += "\n"
                
                duplicate_text += "❌ **ПОВТОРНОЕ ВНЕСЕНИЕ ЗАПРЕЩЕНО!**\n"
                duplicate_text += "Если это ошибка, обратитесь к администратору системы."
                
                await message.answer(duplicate_text, reply_markup=create_back_keyboard())
            else:
                await message.answer(
                    f"🚫 Сборка **{assembly_code}** уже была внесена ранее.\n"
                    f"❌ Повторное внесение запрещено.",
                    reply_markup=create_back_keyboard()
                )
            
            await state.clear()
            await state.set_state(ScanStates.waiting_photo)
            return
        
        # ПРОВЕРКА 2: Поэтапная проверка каждого товара
        duplicate_products = []
        valid_products = []
        
        for product_data in operation_data['products']:
            # Проверяем отдельно каждый товар
            duplicates = await MarkerOperationsManager.check_assembly_duplicates(assembly_code)
            existing_codes = [dup['product_code'] for dup in duplicates]
            
            if product_data['product_code'] in existing_codes:
                # Находим информацию о дубликате
                for dup in duplicates:
                    if dup['product_code'] == product_data['product_code']:
                        duplicate_products.append({
                            'product_data': product_data,
                            'duplicate_info': dup
                        })
                        break
            else:
                valid_products.append(product_data)
        
        # Если есть дубликаты, показываем ошибку
        if duplicate_products:
            error_text = f"🚫 **НАЙДЕНЫ ДУБЛИКАТЫ!**\n\n"
            error_text += f"🔢 Код сборки: **{assembly_code}**\n"
            error_text += f"📦 Дублирующих товаров: **{len(duplicate_products)}**\n\n"
            
            for i, dup_item in enumerate(duplicate_products[:3], 1):
                product_data = dup_item['product_data']
                dup_info = dup_item['duplicate_info']
                
                error_text += f"{i}. **{product_data['product_code']}**\n"
                error_text += f"   📝 {product_data['product_name'][:30]}...\n"
                error_text += f"   📦 Кол-во в сборке: {product_data['product_quantity']} шт.\n"
                error_text += f"   👤 Уже внесено: {dup_info['user']}\n"
                error_text += f"   🕐 Когда: {format_time_for_display(dup_info['operation_date'])}\n\n"
            
            if len(duplicate_products) > 3:
                error_text += f"... и еще {len(duplicate_products) - 3} товаров\n\n"
            
            error_text += "❌ **ВНЕСЕНИЕ ОТМЕНЕНО!**\n"
            error_text += "Повторное внесение одного и того же товара в сборке запрещено.\n"
            error_text += "Обратитесь к администратору системы."
            
            await message.answer(error_text, reply_markup=create_back_keyboard())
            await state.clear()
            await state.set_state(ScanStates.waiting_photo)
            return
        
        # Если нет дубликатов, сохраняем все операции
        saved_count = 0
        failed_count = 0
        
        for product_data in valid_products:
            result = await MarkerOperationsManager.save_operation(                user_id=user['id'],                product_code=product_data['product_code'],                product_name=product_data['product_name'],                product_quantity=product_data['product_quantity'],                stickers_count=product_data['stickers_count'],                marker_stickers_count=product_data['marker_stickers_count'],                assembly_code=assembly_code,                telegram_id=user['telegram_id'],                has_alcohol=product_data['has_alcohol'],                has_ukz=product_data['has_ukz'],                only_ukz=product_data['only_ukz'],                user_full_name=f"{user['last_name']} {user['first_name']} {user['middle_name']}",                user_organization=user['organization'],                price_per_unit=product_data.get('price_per_unit', 0.0),  # Добавить                product_payment=product_data.get('product_payment', 0.0),  # Добавить                marker_stickers_payment=product_data.get('marker_stickers_payment', 0.0),  # Добавить                total_payment=product_data.get('total_payment', 0.0)  # Добавить            )
            
            if result["status"] == "success":
                saved_count += 1
            elif result["status"] == "duplicate":
                # Не должно произойти, так как мы уже проверили, но на всякий случай
                logger.error(f"Непредвиденный дубликат: {result}")
                failed_count += 1
            else:
                failed_count += 1
        
        # Формируем отчет
        if saved_count > 0:
            report_text = f"✅ **ОПЕРАЦИЯ УСПЕШНО ВНЕСЕНА!**\n\n"
            report_text += f"👑 **От имени:** {role_text}\n"
            report_text += f"🔢 **Код сборки:** {assembly_code}\n"
            report_text += f"📦 **Товаров в сборке:** {len(operation_data['products'])}\n\n"
            report_text += f"📊 **РЕЗУЛЬТАТ:**\n"
            report_text += f"• Успешно сохранено: **{saved_count}** записей\n"
            
            if failed_count > 0:
                report_text += f"• Ошибок сохранения: **{failed_count}**\n"
            
            report_text += f"\n✅ **СБОРКА ВНЕСЕНА В БАЗУ ДАННЫХ**\n"
            report_text += f"Повторное внесение этой сборки теперь запрещено."
            
            await message.answer(report_text, reply_markup=create_back_keyboard())
        else:
            await message.answer(
                f"❌ Не удалось сохранить операцию от имени {role_text}.\n"
                f"Обратитесь к техническому специалисту.",
                reply_markup=create_back_keyboard()
            )
        
        # Очищаем состояние и возвращаем к сканированию
        await state.clear()
        await state.set_state(ScanStates.waiting_photo)
        
    except Exception as e:
        logger.error(f"Ошибка подтверждения операции: {e}")
        await message.answer(
            "❌ Ошибка при сохранении операции.\nОбратитесь к администратору.",
            reply_markup=create_back_keyboard()
        )
        await state.clear()

@router.message(F.text == "❌ ОТМЕНА", MarkerOperationStates.waiting_confirmation)
async def handle_marker_cancel(message: Message, state: FSMContext):
    """Обработка отмены операции маркировщиком"""
    await state.clear()
    await state.set_state(ScanStates.waiting_photo)
    
    await message.answer(
        "❌ **ОПЕРАЦИЯ ОТМЕНЕНА**\n\n"
        "Вы можете сканировать новый код.",
        reply_markup=create_back_keyboard()
    )

@router.message(F.text == "❌ ОТМЕНА", AdminMarkerStates.viewing_operations)
async def handle_admin_cancel_operation(message: Message, state: FSMContext):
    """Обработка отмены операции админом"""
    await state.clear()
    await state.set_state(ScanStates.waiting_photo)
    
    await message.answer(
        "❌ **ОПЕРАЦИЯ ОТМЕНЕНА**\n\n"
        "Вы можете сканировать новый код.",
        reply_markup=create_back_keyboard()
    )

@router.message(F.text == "📦 ПОИСК ТОВАРА", AdminMarkerStates.viewing_operations)
async def handle_admin_search_product(message: Message, state: FSMContext):
    """Обработка поиска товара из текущей сборки админом"""
    data = await state.get_data()
    operation_data = data.get('marker_operation')
    
    if not operation_data:
        await message.answer("❌ Данные сборки не найдены")
        await state.clear()
        return
    
    assembly_code = operation_data['assembly_code']
    
    await message.answer(
        f"🔍 **ПОИСК ТОВАРОВ ИЗ СБОРКИ {assembly_code}**\n\n"
        f"Введите код товара для поиска подробной информации:",
        reply_markup=create_back_keyboard()
    )
    
    await state.set_state(ProductStates.waiting_product_search)
    await state.update_data(from_assembly=assembly_code)

@router.message(F.text == "🔍 СКАНИРОВАТЬ ЕЩЁ", AdminMarkerStates.viewing_operations)
async def handle_admin_scan_another(message: Message, state: FSMContext):
    """Обработка сканирования другого кода админом"""
    await state.clear()
    await state.set_state(ScanStates.waiting_photo)
    
    await message.answer(
        "📷 **СКАНИРОВАНИЕ И ПРОВЕРКА КОДОВ**\n\n"
        "Отправьте фото или введите код сборки.\n"
        "Для возврата в главное меню нажмите 🔙 НАЗАД",
        reply_markup=create_back_keyboard()
    )

# ==================== ОБРАБОТЧИКИ РОЛЕЙ ====================

@router.callback_query(F.data.startswith("search_product_"))
async def handle_search_product_callback(callback_query: CallbackQuery, state: FSMContext):
    """Обработка поиска товара из сборки"""
    assembly_code = callback_query.data.replace("search_product_", "")
    
    await callback_query.message.answer(
        f"🔍 **ПОИСК ТОВАРОВ ИЗ СБОРКИ {assembly_code}**\n\n"
        f"Введите код товара для поиска подробной информации:",
        reply_markup=create_back_keyboard()
    )
    
    await state.set_state(ProductStates.waiting_product_search)
    await state.update_data(from_assembly=assembly_code)
    
    await callback_query.answer()

@router.callback_query(F.data == "scan_another")
async def handle_scan_another_callback(callback_query: CallbackQuery):
    """Обработка кнопки сканирования другого кода"""
    await callback_query.message.answer(
        "📷 **СКАНИРОВАНИЕ И ПРОВЕРКА КОДОВ**\n\n"
        "Отправьте фото или введите код сборки.\n"
        "Для возврата в главное меню нажмите 🔙 НАЗАД",
        reply_markup=create_back_keyboard()
    )
    
    await callback_query.answer()

# ==================== ОБРАБОТЧИКИ РЕГИСТРАЦИИ ====================

@router.message(RegistrationStates.waiting_last_name)
async def handle_last_name(message: Message, state: FSMContext):
    """Обработка фамилии"""
    last_name = message.text.strip()
    if len(last_name) < 2:
        await message.answer("❌ Фамилия слишком короткая. Введите корректную фамилию:")
        return
    
    await state.update_data(last_name=last_name)
    await message.answer("📝 Введите ваше **ИМЯ**:")
    await state.set_state(RegistrationStates.waiting_first_name)

@router.message(RegistrationStates.waiting_first_name)
async def handle_first_name(message: Message, state: FSMContext):
    """Обработка имени"""
    first_name = message.text.strip()
    if len(first_name) < 2:
        await message.answer("❌ Имя слишком короткое. Введите корректное имя:")
        return
    
    await state.update_data(first_name=first_name)
    await message.answer("📝 Введите ваше **ОТЧЕСТВО**:")
    await state.set_state(RegistrationStates.waiting_middle_name)

@router.message(RegistrationStates.waiting_middle_name)
async def handle_middle_name(message: Message, state: FSMContext):
    """Обработка отчества"""
    middle_name = message.text.strip()
    if len(middle_name) < 2:
        await message.answer("❌ Отчество слишком короткое. Введите корректное отчество:")
        return
    
    await state.update_data(middle_name=middle_name)
    await message.answer(
        "🏢 **ВЫБЕРИТЕ ВАШУ ОРГАНИЗАЦИЮ:**",
        reply_markup=create_organizations_keyboard()
    )
    await state.set_state(RegistrationStates.waiting_organization)


@router.message(RegistrationStates.waiting_specialist_password)
async def handle_specialist_password(message: Message, state: FSMContext):
    """Обработка пароля специалиста"""
    password = message.text.strip()
    
    if password in SPECIALIST_PASSWORDS:
        await message.answer(
            "✅ **ПАРОЛЬ ПРИНЯТ**\n\n"
            "📝 Введите вашу **ФАМИЛИЮ**:"
        )
        await state.set_state(RegistrationStates.waiting_last_name)
    else:
        await message.answer(
            "❌ **НЕВЕРНЫЙ ПАРОЛЬ**\n\n"
            "Попробуйте снова или выберите другую роль.\n\n"
            "Введите пароль:"
        )

# ==================== ОБРАБОТЧИКИ РЕГИСТРАЦИИ ====================

@router.message(RegistrationStates.waiting_last_name)
async def handle_last_name(message: Message, state: FSMContext):
    """Обработка фамилии"""
    last_name = message.text.strip()
    if len(last_name) < 2:
        await message.answer("❌ Фамилия слишком короткая. Введите корректную фамилию:")
        return
    
    await state.update_data(last_name=last_name)
    await message.answer("📝 Введите ваше **ИМЯ**:")
    await state.set_state(RegistrationStates.waiting_first_name)

@router.message(RegistrationStates.waiting_first_name)
async def handle_first_name(message: Message, state: FSMContext):
    """Обработка имени"""
    first_name = message.text.strip()
    if len(first_name) < 2:
        await message.answer("❌ Имя слишком короткое. Введите корректное имя:")
        return
    
    await state.update_data(first_name=first_name)
    await message.answer("📝 Введите ваше **ОТЧЕСТВО**:")
    await state.set_state(RegistrationStates.waiting_middle_name)

@router.message(RegistrationStates.waiting_middle_name)
async def handle_middle_name(message: Message, state: FSMContext):
    """Обработка отчества"""
    middle_name = message.text.strip()
    if len(middle_name) < 2:
        await message.answer("❌ Отчество слишком короткое. Введите корректное отчество:")
        return
    
    await state.update_data(middle_name=middle_name)
    await message.answer(
        "🏢 **ВЫБЕРИТЕ ВАШУ ОРГАНИЗАЦИЮ:**",
        reply_markup=create_organizations_keyboard()
    )
    await state.set_state(RegistrationStates.waiting_organization)

@router.message(RegistrationStates.waiting_organization)
async def handle_organization(message: Message, state: FSMContext):
    """Обработка организации"""
    organization = message.text.strip()
    
    if organization not in ORGANIZATIONS:
        await message.answer(
            "❌ Пожалуйста, выберите организацию из предложенного списка:",
            reply_markup=create_organizations_keyboard()
        )
        return
    
    await state.update_data(organization=organization)
    
    # Получаем все данные
    data = await state.get_data()
    
    try:
        # Сохраняем пользователя в БД
        await Database.execute('''
            INSERT INTO users 
            (telegram_id, username, first_name, last_name, middle_name, organization, role)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        ''', (
            data['telegram_id'],
            data.get('username', ''),
            data['first_name'],
            data['last_name'],
            data['middle_name'],
            data['organization'],
            data['role']
        ))
        
        # ОБЯЗАТЕЛЬНО коммитим изменения!
        conn = await Database.get_connection()
        await conn.commit()
        
        # Получаем сохраненного пользователя
        user = await UserManager.get_user(data['telegram_id'])
        
        if not user:
            # Если пользователь не найден, показываем сообщение и просим начать заново
            await message.answer(
                "❌ **ОШИБКА РЕГИСТРАЦИИ**\n\n"
                "Пользователь не был сохранен в базе данных.\n"
                "Попробуйте снова командой /start",
                reply_markup=ReplyKeyboardRemove()
            )
            await state.clear()
            return
        
        # Показываем главное меню
        await show_main_menu(message, user)
        await state.clear()
        
    except Exception as e:
        logger.error(f"Ошибка регистрации: {e}", exc_info=True)
        await message.answer(
            f"❌ **ОШИБКА РЕГИСТРАЦИИ**\n\n"
            f"Произошла ошибка при сохранении данных: {str(e)[:100]}\n"
            f"Попробуйте снова командой /start"
        )
        await state.clear()

@router.message(AdminMarkerStates.waiting_admin_start_date)
async def handle_admin_start_date(message: Message, state: FSMContext):
    """Обработка ввода начальной даты"""
    if message.text == "❌ ОТМЕНА":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    try:
        from datetime import datetime
        start_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()
        await state.update_data(start_date=start_date)
        await message.answer(
            "Введите конечную дату в формате **ДД.ММ.ГГГГ**:",
            reply_markup=create_cancel_keyboard()
        )
        await state.set_state(AdminMarkerStates.waiting_admin_end_date)
    except ValueError:
        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")

@router.message(AdminMarkerStates.waiting_admin_end_date)
async def handle_admin_end_date(message: Message, state: FSMContext):
    """Обработка ввода конечной даты"""
    if message.text == "❌ ОТМЕНА":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    try:
        from datetime import datetime
        end_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()
        
        data = await state.get_data()
        start_date = data.get('start_date')
        
        if end_date < start_date:
            await message.answer("❌ Конечная дата должна быть позже начальной. Попробуйте снова:")
            return
        
        await state.update_data(end_date=end_date)
        await message.answer(
            "Выберите организацию для фильтрации (или 'Все'):",
            reply_markup=create_organizations_keyboard_with_all()
        )
        await state.set_state(AdminMarkerStates.waiting_organization_filter)
    except ValueError:
        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")

@router.message(AdminMarkerStates.waiting_organization_filter)
async def handle_organization_filter(message: Message, state: FSMContext):
    """Обработка выбора организации для фильтрации"""
    # Проверяем кнопку НАЗАД
    if message.text == "🔙 НАЗАД":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user and user["role"] == "admin":
            await message.answer(
                "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"
                "Выберите действие:",
                reply_markup=create_admin_stats_menu_keyboard()
            )
        return
    
    # Получаем выбранную организацию
    selected_text = message.text.strip()
    organization = None if selected_text == "Все организации" else selected_text
    
    # Получаем данные из состояния
    data = await state.get_data()
    start_date = data.get('start_date')
    end_date = data.get('end_date')
    email_report = data.get('email_report', False)
    
    await message.answer("📊 Генерация отчета...")
    
    try:
        # Определяем email получателя
        email_address = "shnyaka@eurotorg.by"  # Фиксированный email
        
        if email_report:
            # Режим отправки на почту
            excel_file, success = await generate_excel_report(
                start_date=start_date,
                end_date=end_date,
                organization=organization,
                recipient=email_address
            )
            
            if success:
                await message.answer(
                    f"✅ **Отчет отправлен на почту!**\n\n"
                    f"📧 Получатель: {email_address}\n"
                    f"📎 Файл: {os.path.basename(excel_file)}",
                    reply_markup=ReplyKeyboardMarkup(
                        keyboard=[[KeyboardButton(text="🔙 В МЕНЮ")]],
                        resize_keyboard=True
                    )
                )
            else:
                await message.answer(
                    f"❌ **Ошибка отправки отчета**\n\n"
                    f"Проверьте настройки почты в config.json",
                    reply_markup=ReplyKeyboardMarkup(
                        keyboard=[[KeyboardButton(text="🔙 В МЕНЮ")]],
                        resize_keyboard=True
                    )
                )
        else:
            # Режим просмотра (без отправки)
            excel_file, _ = await generate_excel_report(
                start_date=start_date,
                end_date=end_date,
                organization=organization
            )
            
            # Отправляем файл пользователю
            with open(excel_file, 'rb') as file:
                await message.answer_document(
                    types.BufferedInputFile(file.read(), filename=os.path.basename(excel_file)),
                    caption=f"📊 Отчет за {start_date.strftime('%d.%m.%Y')} - {end_date.strftime('%d.%m.%Y')}"
                )
            
            # Простая клавиатура с двумя кнопками
            keyboard = ReplyKeyboardMarkup(
                keyboard=[
                    [KeyboardButton(text="📧 ОТПРАВИТЬ НА ПОЧТУ")],
                    [KeyboardButton(text="🔙 В МЕНЮ")]
                ],
                resize_keyboard=True
            )
            
            await message.answer(
                "✅ Отчет сформирован! Хотите отправить его на почту?",
                reply_markup=keyboard
            )
            await state.update_data(excel_file_path=excel_file)
        
        # Очищаем состояние
        await state.clear()
        
    except Exception as e:
        logger.error(f"Ошибка генерации отчета: {e}")
        await message.answer(f"❌ Ошибка: {str(e)[:100]}")
        await state.clear()

@router.message(AdminMarkerStates.waiting_period_type)async def handle_period_type_selection(message: Message, state: FSMContext):    """Обработка выбора типа периода"""    if message.text == "🔙 НАЗАД":        await state.clear()        user = await UserManager.get_user(message.from_user.id)        if user and user["role"] == "admin":            await message.answer(                "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"                "Выберите действие:",                reply_markup=create_admin_stats_menu_keyboard()            )        return        # Получаем тип отчета из состояния (по умолчанию 'operations')    data = await state.get_data()    report_type = data.get('report_type', 'operations')        # Сохраняем тип отчета в состоянии    await state.update_data(report_type=report_type)        if message.text == "📊 ОТЧЕТ ЗА ВСЕ ВРЕМЯ":        # За все время        from datetime import date        start_date = date(2020, 1, 1)        end_date = date.today()                await state.update_data(start_date=start_date, end_date=end_date)        await message.answer(            "Выберите организацию для фильтрации (или 'Все'):",            reply_markup=create_organizations_keyboard_with_all()        )        await state.set_state(AdminMarkerStates.waiting_organization_filter)            elif message.text == "📅 ОТЧЕТ ЗА ПЕРИОД":        # Запросим даты        await message.answer(            "Введите начальную дату в формате **ДД.ММ.ГГГГ**:",            reply_markup=create_cancel_keyboard()        )        await state.set_state(AdminMarkerStates.waiting_admin_start_date)

@router.message(AdminMarkerStates.waiting_period_type)
async def handle_period_type_selection(message: Message, state: FSMContext):
    """Обработка выбора типа периода"""
    if message.text == "🔙 НАЗАД":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    if message.text == "📊 ОТЧЕТ ЗА ВСЕ ВРЕМЯ":
        # За все время
        from datetime import date
        await state.update_data(start_date=date(2020, 1, 1), end_date=date.today())
        await message.answer(
            "Выберите организацию для фильтрации (или 'Все'):",
            reply_markup=create_organizations_keyboard_with_all()
        )
        await state.set_state(AdminMarkerStates.waiting_organization_filter)
    elif message.text == "📅 ОТЧЕТ ЗА ПЕРИОД":
        # Запросим даты
        await message.answer(
            "Введите начальную дату в формате **ДД.ММ.ГГГГ**:",
            reply_markup=create_cancel_keyboard()
        )
        await state.set_state(AdminMarkerStates.waiting_admin_start_date)

async def send_email_with_report(filepath: str, recipient: str) -> bool:
    """Отправляет отчет по email в формате Excel или HTML."""
    try:
        logger.info(f"📧 НАЧАЛО отправки отчета: {filepath} на {recipient}")                # Проверяем существует ли файл        if not os.path.exists(filepath):            logger.error(f"❌ Файл не найден: {filepath}")            logger.error(f"❌ Текущая директория: {os.getcwd()}")            # Проверяем разные возможные папки            if os.path.exists("uch_reports"):                logger.error(f"❌ Файлы в uch_reports: {os.listdir('uch_reports')}")            if os.path.exists("excel_reports"):                logger.error(f"❌ Файлы в excel_reports: {os.listdir('excel_reports')}")            return False
            
        email_settings = config.get("email_settings", EMAIL_SETTINGS)
        sender_email = email_settings.get("email")
        sender_password = email_settings.get("password")
        
        logger.info(f"📧 Настройки почты: email={sender_email}, пароль={'установлен' if sender_password else 'НЕТ'}")
        
        if not sender_email or not sender_password:
            logger.error("❌ Не указаны настройки почты в config.json")
            return False
        
        # Получаем имя файла без пути
        filename = os.path.basename(filepath)
        logger.info(f"📧 Имя файла: {filename}")
        
        # Определяем тип отчета из имени файла
        if "report_" in filename.lower():
            report_type = "Операции маркировки"
        elif "uch1" in filename.lower():
            report_type = "Участок 1"
        elif "uch2" in filename.lower():
            report_type = "Участок 2"
        elif "total" in filename.lower():
            report_type = "Сводный"
        else:
            report_type = "Отчет по операциям"
        
        logger.info(f"📧 Тип отчета: {report_type}")
        
        # Создаем письмо
        msg = MIMEMultipart()
        msg['From'] = sender_email
        msg['To'] = recipient
        msg['Subject'] = f"Отчет маркировки {report_type} от {datetime.now().strftime('%d.%m.%Y %H:%M')}"
        
        # Текст письма (упрощенный)
        body = f"""Отчет маркировки {report_type}
        
        Файл: {filename}
        Дата: {datetime.now().strftime('%d.%m.%Y %H:%M')}
        
        Это письмо сгенерировано автоматически."""
        
        msg.attach(MIMEText(body, 'plain'))
        
        # Прикрепление файла
        logger.info(f"📧 Прикрепляю файл: {filename}")
        with open(filepath, "rb") as attachment:
            part = MIMEBase("application", "octet-stream")
            part.set_payload(attachment.read())
        
        encoders.encode_base64(part)
        
        # Устанавливаем заголовки
        part.add_header(
            "Content-Disposition",
            f"attachment; filename={filename}",
        )
        
        msg.attach(part)
        
        # Отправка через SMTP
        logger.info(f"📧 Пытаюсь подключиться к SMTP Gmail...")
        try:
            # Попробуем разные порты и методы
            try:
                # Способ 1: SMTP_SSL с портом 465
                logger.info("📧 Пробую SMTP_SSL порт 465...")
                with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30) as server:
                    logger.info("📧 Подключение успешно, авторизуюсь...")
                    server.login(sender_email, sender_password)
                    logger.info("📧 Авторизация успешна, отправляю письмо...")
                    server.send_message(msg)
                    logger.info(f"✅ Письмо успешно отправлено на {recipient}")
                    return True
                    
            except Exception as e1:
                logger.warning(f"⚠️ Способ 1 не сработал: {e1}")
                
                # Способ 2: STARTTLS с портом 587
                logger.info("📧 Пробую STARTTLS порт 587...")
                with smtplib.SMTP("smtp.gmail.com", 587, timeout=30) as server:
                    logger.info("📧 Подключение успешно, начинаю TLS...")
                    server.starttls()
                    logger.info("📧 TLS успешно, авторизуюсь...")
                    server.login(sender_email, sender_password)
                    logger.info("📧 Авторизация успешна, отправляю письмо...")
                    server.send_message(msg)
                    logger.info(f"✅ Письмо успешно отправлено на {recipient}")
                    return True
                    
        except smtplib.SMTPAuthenticationError as auth_error:
            logger.error(f"❌ Ошибка авторизации: {auth_error}")
            logger.error("Проверьте:")
            logger.error("1. Правильность email: psppdbot@gmail.com")
            logger.error("2. Используйте пароль приложения, а не основной пароль")
            logger.error("3. Включите двухфакторную аутентификацию в Google аккаунте")
            return False
            
        except smtplib.SMTPException as smtp_error:
            logger.error(f"❌ Ошибка SMTP: {smtp_error}")
            return False
            
        except Exception as e:
            logger.error(f"❌ Неизвестная ошибка при отправке: {e}", exc_info=True)
            return False
        
    except Exception as e:
        logger.error(f"❌ Критическая ошибка в send_email_with_report: {e}", exc_info=True)
        return False

@router.message(AdminMarkerStates.waiting_admin_start_date)
async def handle_admin_start_date(message: Message, state: FSMContext):
    """Обработка ввода начальной даты"""
    if message.text == "❌ ОТМЕНА":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    try:
        from datetime import datetime
        start_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()
        await state.update_data(start_date=start_date)
        await message.answer(
            "Введите конечную дату в формате **ДД.ММ.ГГГГ**:",
            reply_markup=create_cancel_keyboard()
        )
        await state.set_state(AdminMarkerStates.waiting_admin_end_date)
    except ValueError:
        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")

@router.message(AdminMarkerStates.waiting_admin_end_date)
async def handle_admin_end_date(message: Message, state: FSMContext):
    """Обработка ввода конечной даты"""
    if message.text == "❌ ОТМЕНА":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    try:
        from datetime import datetime
        end_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()
        
        data = await state.get_data()
        start_date = data.get('start_date')
        
        if end_date < start_date:
            await message.answer("❌ Конечная дата должна быть позже начальной. Попробуйте снова:")
            return
        
        await state.update_data(end_date=end_date)
        await message.answer(
            "Выберите организацию для фильтрации (или 'Все'):",
            reply_markup=create_organizations_keyboard_with_all()
        )
        await state.set_state(AdminMarkerStates.waiting_organization_filter)
    except ValueError:
        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")

@router.message(AdminMarkerStates.waiting_organization_filter)async def handle_organization_filter(message: Message, state: FSMContext):    """Обработка выбора организации для фильтрации"""    # Проверяем кнопку НАЗАД    if message.text == "🔙 НАЗАД":        await state.clear()        user = await UserManager.get_user(message.from_user.id)        if user and user["role"] == "admin":            await message.answer(                "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"                "Выберите действие:",                reply_markup=create_admin_stats_menu_keyboard()            )        return        # Получаем выбранную организацию    selected_text = message.text.strip()    organization = None if selected_text == "Все организации" else selected_text        # Получаем данные из состояния    data = await state.get_data()    start_date = data.get('start_date')    end_date = data.get('end_date')    report_type = data.get('report_type', 'operations')  # operations или employees        await message.answer("📊 Генерация отчета...")        try:        if report_type == "employees":            # Генерация ОТЧЕТА ПО СОТРУДНИКАМ            excel_file = await generate_employee_excel_report(                start_date=start_date,                end_date=end_date,                organization=organization            )            report_name = "Отчет по сотрудникам"        else:            # Генерация ПОЛНОГО ОТЧЕТА ПО ОПЕРАЦИЯМ            excel_file, _ = await generate_excel_report(                start_date=start_date,                end_date=end_date,                organization=organization            )            report_name = "Полный отчет по операциям"                # Отправляем файл пользователю        with open(excel_file, 'rb') as file:            await message.answer_document(                types.BufferedInputFile(file.read(), filename=os.path.basename(excel_file)),                caption=f"📊 {report_name}\nПериод: {start_date.strftime('%d.%m.%Y')} - {end_date.strftime('%d.%m.%Y')}"            )                # Простая клавиатура с двумя кнопками        keyboard = ReplyKeyboardMarkup(            keyboard=[                [KeyboardButton(text="📧 ОТПРАВИТЬ НА ПОЧТУ")],                [KeyboardButton(text="🔙 В МЕНЮ")]            ],            resize_keyboard=True        )                await message.answer(            "✅ Отчет сформирован! Хотите отправить его на почту?",            reply_markup=keyboard        )        await state.update_data(excel_file_path=excel_file)                # Очищаем состояние        await state.clear()            except Exception as e:        logger.error(f"Ошибка генерации отчета: {e}")        await message.answer(f"❌ Ошибка: {str(e)[:100]}")        await state.clear()

# ==================== ОБРАБОТЧИКИ ОТЧЕТОВ ====================

@router.message(F.text == "📊 СВОДНЫЙ ОТЧЕТ")async def handle_total_report(message: Message, state: FSMContext):    """Обработка сводного отчета"""    await message.answer("📊 Получение сводного отчета...")        try:        total_stats = await CSVReportManager.get_total_stats()                if not total_stats or total_stats['total_positions'] == 0:            await message.answer("❌ Отчеты пока не загружены")            return                text = "📊 **СВОДНЫЙ ОТЧЕТ**\n\n"                # Общая информация        text += f"📦 Уникальных позиций: **{total_stats['total_positions']:,}**\n".replace(',', ' ')        text += f"📊 Общее количество: **{total_stats['total_quantity']:,}**\n\n".replace(',', ' ')                # Участок 1        uch1 = total_stats.get('uch1', {})        if uch1:            text += "**📈 УЧАСТОК 1:**\n"            text += f"• Уникальных позиций: {uch1.get('total_positions', 0):,}\n".replace(',', ' ')            text += f"• Количество: {uch1.get('total_quantity', 0):,}\n".replace(',', ' ')            text += f"• Промо позиции: {uch1.get('promo_positions', 0)}\n"            text += f"• Сумма по промо: {uch1.get('promo_quantity', 0):,}\n\n".replace(',', ' ')                # Участок 2        uch2 = total_stats.get('uch2', {})        if uch2:            text += "**📉 УЧАСТОК 2:**\n"            text += f"• Уникальных позиций: {uch2.get('total_positions', 0):,}\n".replace(',', ' ')            text += f"• Количество: {uch2.get('total_quantity', 0):,}\n".replace(',', ' ')            text += f"• Промо позиции: {uch2.get('promo_positions', 0)}\n"            text += f"• Сумма по промо: {uch2.get('promo_quantity', 0):,}\n\n".replace(',', ' ')                # Итоговая информация о промо        total_promo_positions = uch1.get('promo_positions', 0) + uch2.get('promo_positions', 0)        total_promo_quantity = uch1.get('promo_quantity', 0) + uch2.get('promo_quantity', 0)                text += f"🎯 **ИТОГО ПО ПРОМО:**\n"        text += f"• Позиций: {total_promo_positions}\n"        text += f"• Сумма: {total_promo_quantity:,}\n\n".replace(',', ' ')                # Информация о последнем обновлении (убрана)        # text += f"🔄 **Обновлено:** Уч.1: {format_time_for_display(uch1['last_update'])}, Уч.2: {format_time_for_display(uch2['last_update'])}\n"                # Статус почты (убрана)        # text += f"📧 **Почта:** Не проверялась"                # Создаем клавиатуру с одной кнопкой детализации        builder = InlineKeyboardBuilder()        builder.button(text="📋 Детализация", callback_data="summary_details")        builder.adjust(1)                await message.answer(text, reply_markup=builder.as_markup())            except Exception as e:        logger.error(f"Ошибка сводного отчета: {e}")        await message.answer("❌ Ошибка при получении отчета")

@router.message(F.text == "📈 УЧАСТОК 1")async def handle_uch1_report(message: Message, state: FSMContext):    """Обработка отчета участка 1"""    await message.answer("📈 Получение отчета по участку 1...")        try:        stats = await CSVReportManager.get_uch1_stats()                if not stats or stats.get('total_positions', 0) == 0:            await message.answer("❌ Отчет для Участка 1 не найден или пуст")            return                text = "📊 **ОТЧЕТ: УЧАСТОК 1**\n\n"        text += f"📦 Уникальных позиций: **{stats['total_positions']:,}**\n".replace(',', ' ')        text += f"📊 Общее количество: **{stats['total_quantity']:,}**\n\n".replace(',', ' ')                # Добавляем информацию о промо товарах        text += f"🎯 **Промо позиции:** {stats.get('promo_positions', 0)}\n"        text += f"📊 **Сумма по промо:** {stats.get('promo_quantity', 0):,}\n\n".replace(',', ' ')                # Создаем клавиатуру только с кнопкой детализации        builder = InlineKeyboardBuilder()        builder.button(text="📋 Детализация", callback_data="details_uch1")        builder.adjust(1)                await message.answer(text, reply_markup=builder.as_markup())            except Exception as e:        logger.error(f"Ошибка отчета Участок 1: {e}", exc_info=True)        await message.answer("❌ Ошибка при получении отчета")

@router.message(F.text == "📉 УЧАСТОК 2")async def handle_uch2_report(message: Message, state: FSMContext):    """Обработка отчета участка 2"""    await message.answer("📉 Получение отчета по участку 2...")        try:        stats = await CSVReportManager.get_uch2_stats()                if not stats or stats.get('total_positions', 0) == 0:            await message.answer("❌ Отчет для Участка 2 не найден или пуст")            return                text = "📊 **ОТЧЕТ: УЧАСТОК 2**\n\n"        text += f"📦 Уникальных позиций: **{stats['total_positions']:,}**\n".replace(',', ' ')        text += f"📊 Общее количество: **{stats['total_quantity']:,}**\n\n".replace(',', ' ')                # Добавляем информацию о промо товарах        text += f"🎯 **Промо позиции:** {stats.get('promo_positions', 0)}\n"        text += f"📊 **Сумма по промо:** {stats.get('promo_quantity', 0):,}\n\n".replace(',', ' ')                # Создаем клавиатуру с кнопкой детализации        builder = InlineKeyboardBuilder()        builder.button(text="📋 Детализация", callback_data="details_uch2")        builder.adjust(1)                await message.answer(text, reply_markup=builder.as_markup())            except Exception as e:        logger.error(f"Ошибка отчета Участок 2: {e}", exc_info=True)        await message.answer("❌ Ошибка при получении отчета")

@router.message(F.text == "📧 ПРОВЕРИТЬ ПОЧТУ")
async def handle_check_email_button(message: Message):
    """Обработка проверки почты"""
    await message.answer("📧 Проверяю почту на наличие отчетов и характеристик...")
    
    try:
        result = await EmailManager.check_all_emails()
        
        if result["status"] == "success":
            status_message = result["message"]
            DataCache.update_email_status(status_message, datetime.now(), "all")
            
            await message.answer(f"✅ {status_message}")
            
            # Если есть обработанные отчеты, показываем статистику
            reports_results = result.get("reports_results", {})
            if reports_results:
                total_stats = await CSVReportManager.get_total_stats()
                if total_stats:
                    text = "📊 **ОБНОВЛЕННАЯ СТАТИСТИКА**\n\n"
                    text += f"📦 Всего позиций: **{total_stats['total_positions']:,}**\n".replace(',', ' ')
                    text += f"📊 Общее количество: **{total_stats['total_quantity']:,}**\n\n".replace(',', ' ')
                    
                    uch1 = total_stats.get('uch1', {})
                    if uch1:
                        text += "**📈 УЧАСТОК 1:**\n"
                        text += f"• Позиций: {uch1.get('total_positions', 0):,}\n".replace(',', ' ')
                        text += f"• Количество: {uch1.get('total_quantity', 0):,}\n".replace(',', ' ')                  
                    uch2 = total_stats.get('uch2', {})
                    if uch2:
                        text += "**📉 УЧАСТОК 2:**\n"
                        text += f"• Позиций: {uch2.get('total_positions', 0):,}\n".replace(',', ' ')
                        text += f"• Количество: {uch2.get('total_quantity', 0):,}\n\n".replace(',', ' ')
                    
                    await message.answer(text)
            
            # Если есть обработанные характеристики, показываем статистику БД
            specs_results = result.get("specs_results", {})
            if specs_results:
                db_stats = await ProductManager.get_database_stats()
                if db_stats:
                    text = "📦 **СТАТИСТИКА БАЗЫ ТОВАРОВ**\n\n"
                    text += f"📦 Товаров в базе: **{db_stats['product_count']}**\n"
                    text += f"🔗 Сборок в базе: **{db_stats['assembly_count']}**\n"
                    
                    if db_stats['last_update']:
                        update_time = format_time_for_display(db_stats['last_update'])
                        text += f"🕐 Последнее обновление: {update_time}\n"
                    
                    await message.answer(text)
        else:
            await message.answer(f"❌ {result['message']}")
            
    except Exception as e:
        logger.error(f"Ошибка проверки почты: {e}")
        await message.answer("❌ Ошибка при проверке почты")

@router.message(F.text == "🔄 ОБНОВИТЬ ОТЧЕТЫ")
async def handle_reload_reports_button(message: Message):
    """Обработка обновления отчетов из БД"""
    await message.answer("🔄 **ОБНОВЛЕНИЕ СТАТИСТИКИ ИЗ БД**\n\nЗагружаю данные...")
    
    try:
        # Получаем статистику из БД
        total_stats = await CSVReportManager.get_total_stats()
        
        if not total_stats or total_stats.get('total_positions', 0) == 0:
            await message.answer("❌ Нет данных в базе данных")
            return
        
        text = "✅ **СТАТИСТИКА ОБНОВЛЕНА**\n\n"
        
        # Общая информация
        text += f"📦 Всего позиций: **{total_stats['total_positions']:,}**\n".replace(',', ' ')
        text += f"📊 Общее количество: **{total_stats['total_quantity']:,}**\n\n".replace(',', ' ')
        
        # Участок 1
        uch1 = total_stats.get('uch1', {})
        if uch1:
            text += "**📈 УЧАСТОК 1:**\n"
            text += f"• Позиций: {uch1.get('total_positions', 0):,}\n".replace(',', ' ')
            text += f"• Количество: {uch1.get('total_quantity', 0):,}\n".replace(',', ' ')
        
        # Участок 2
        uch2 = total_stats.get('uch2', {})
        if uch2:
            text += "**📉 УЧАСТОК 2:**\n"
            text += f"• Позиций: {uch2.get('total_positions', 0):,}\n".replace(',', ' ')
            text += f"• Количество: {uch2.get('total_quantity', 0):,}\n\n".replace(',', ' ')
        
        # Информация о последнем обновлении
        last_updates = []
        if uch1 and uch1.get('last_update'):
            last_updates.append(f"Уч.1: {format_time_for_display(uch1['last_update'])}")
        if uch2 and uch2.get('last_update'):
            last_updates.append(f"Уч.2: {format_time_for_display(uch2['last_update'])}")
        
        if last_updates:
            text += f"🔄 **Обновлено:** {', '.join(last_updates)}\n"
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка обновления отчетов: {e}")
        await message.answer("❌ Ошибка при обновлении статистики")

# ==================== ОБРАБОТЧИКИ ТОВАРОВ ====================

@router.message(F.text == "🔍 ПОИСК ТОВАРА")
async def handle_product_search(message: Message, state: FSMContext):
    """Обработка поиска товара"""
    await message.answer(
        "🔍 **ПОИСК ТОВАРА**\n\n"
        "Введите код товара или часть названия для поиска:",
        reply_markup=create_back_keyboard()
    )
    await state.set_state(ProductStates.waiting_product_search)

@router.message(ProductStates.waiting_product_search)
async def handle_product_search_query(message: Message, state: FSMContext):
    """Обработка запроса поиска товара"""
    # ДОБАВЬТЕ ПРОВЕРКУ
    if not message.text:
        await message.answer("❌ Сообщение не содержит текста")
        return
    
    if message.text == "🔙 НАЗАД":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await message.answer(
                "📦 **БАЗА ТОВАРОВ**\n\n"
                "Выберите действие:",
                reply_markup=create_products_menu_keyboard()
            )
        return
    
    search_term = message.text.strip()
    
    if len(search_term) < 2:
        await message.answer("❌ Слишком короткий поисковый запрос. Минимум 2 символа.")
        return
    
    await message.answer(f"🔍 Ищу товары по запросу: {search_term}")
    
    try:
        products = await ProductManager.search_products(search_term)
        
        if not products:
            await message.answer(
                "❌ Товары не найдены.\n\n"
                "Попробуйте другой запрос или введите код товара:",
                reply_markup=create_back_keyboard()
            )
            return
        
        # Если нашли точный код товара
        if len(products) == 1 and products[0]['product_code'] == search_term:
            await show_product_details(message, products[0]['product_code'], state)
            await state.clear()
            return
        
        # Показываем список найденных товаров
        text = f"📦 **НАЙДЕНО ТОВАРОВ: {len(products)}**\n\n"
        
        for i, product in enumerate(products[:10], 1):
            text += f"{i}. **{product['product_code']}** - {product['name'][:50]}"
            if len(product['name']) > 50:
                text += "..."
            text += "\n"
            if product['quantity']:
                text += f"   📦 Кол-во: {product['quantity']}"
            if product['unit_weight']:
                text += f" | ⚖️ Вес: {product['unit_weight']} кг\n"
            text += "\n"
        
        if len(products) > 10:
            text += f"\n... и еще {len(products) - 10} товаров\n"
        
        text += "\nДля просмотра введите точный код товара:"
        
        await message.answer(text, reply_markup=create_back_keyboard())
        
        # Сохраняем результаты поиска в состоянии
        await state.update_data(search_results=products[:20])
        
    except Exception as e:
        logger.error(f"Ошибка поиска товаров: {e}")
        await message.answer("❌ Ошибка при поиске товаров.")

async def show_product_details(message: Message, product_code: str, state: FSMContext = None):
    """Показать детали товара"""
    try:
        product = await ProductManager.get_product_by_code(product_code)
        
        if not product:
            await message.answer(f"❌ Товар с кодом **{product_code}** не найден.")
            return
        
        text = f"📦 **ТОВАР: {product['product_code']}**\n\n"
        text += f"📝 **Наименование:** {product['name']}\n"
        
        if product['quantity']:
            text += f"📦 **Количество:** {product['quantity']}\n"
        
        if product['unit_weight']:
            text += f"⚖️ **Вес единицы:** {product['unit_weight']} кг\n"
        
        if product['secondary_packing']:
            text += f"📦 **Гр. упаковка 2-го ур.:** {product['secondary_packing']}\n"
        
        if product['sticker_35_plus']:
            text += f"🏷️ **Стикер (35+):** {product['sticker_35_plus']}\n"
        
        if product['sticker_35_minus_or_ukz']:
            text += f"🏷️ **Стикер (35-) или УКЗ:** {product['sticker_35_minus_or_ukz']}\n"
        
        if product['aggregation']:
            text += f"🔗 **Агрегация:** {product['aggregation']}\n"
        
        if product['flowers']:
            text += f"🌸 **Цветы:** {product['flowers']}\n"
        
        text += f"🍷 **Алкоголь:** {'Да' if product['alcohol'] else 'Нет'}\n"
        
        if product['ukz']:
            text += f"🏷️ **УКЗ:** {product['ukz']}\n"
        
        text += f"✅ **Только УКЗ:** {'Да' if product['only_ukz'] else 'Нет'}\n"
        
        if product['coefficient'] and product['coefficient'] != 1.0:
            text += f"📊 **Коэффициент:** {product['coefficient']}\n"
        
        if product['created_at']:
            created = format_time_for_display(product['created_at'])
            text += f"\n📅 Создан: {created}\n"
        
        if product['updated_at'] and product['updated_at'] != product['created_at']:
            updated = format_time_for_display(product['updated_at'])
            text += f"✏️ Обновлен: {updated}\n"
        
        # Сохраняем код товара для дальнейших действий
        if state:
            await state.update_data(current_product=product_code)
        
        await message.answer(
            text,
            reply_markup=create_product_actions_keyboard()
        )
        
    except Exception as e:
        logger.error(f"Ошибка показа товара: {e}")
        await message.answer("❌ Ошибка при получении информации о товаре.")

@router.message(F.text == "📋 ПОДРОБНО")
async def handle_product_details_button(message: Message, state: FSMContext):
    """Обработка кнопки подробной информации"""
    # Сначала пробуем получить товар из последнего поиска
    data = await state.get_data()
    
    if 'current_product' in data:
        product_code = data['current_product']
        await show_product_details(message, product_code, state)
    else:
        # Если товар не выбран, просим ввести код
        await message.answer(
            "🔍 **ВЫБОР ТОВАРА**\n\n"
            "Введите код товара для просмотра подробной информации:",
            reply_markup=create_back_keyboard()
        )
        await state.set_state(ProductStates.waiting_product_code)

@router.message(F.text == "📦 ПОИСК СБОРКИ")
async def handle_assembly_search(message: Message, state: FSMContext):
    """Обработка поиска сборки"""
    await message.answer(
        "🔍 **ПОИСК СБОРКИ**\n\n"
        "Введите код сборки:",
        reply_markup=create_back_keyboard()
    )
    await state.set_state(ProductStates.waiting_assembly_code)

@router.message(ProductStates.waiting_assembly_code)
async def handle_assembly_search_query(message: Message, state: FSMContext):
    """Обработка запроса поиска сборки"""
    if not message.text:
        await message.answer("❌ Сообщение не содержит текста")
        return
    
    assembly_code = message.text.strip()
    
    await message.answer(f"🔍 Ищу сборку: {assembly_code}")
    
    try:
        assembly_info = await ProductManager.get_assembly_info(assembly_code)
        
        if not assembly_info:
            await message.answer(
                f"❌ Сборка **{assembly_code}** не найдена.\n\n"
                "Попробуйте другой код сборки:",
                reply_markup=create_back_keyboard()
            )
            return
        
        # Формируем информацию о сборке
        text = f"📦 **СБОРКА: {assembly_info['assembly_code']}**\n\n"
        text += f"📊 Всего товаров: {len(assembly_info['products'])}\n"
        text += f"📦 Общее количество: {assembly_info['total_quantity']}\n"
        
        if assembly_info['total_weight'] > 0:
            text += f"⚖️ Общий вес: {assembly_info['total_weight']:.2f} кг\n"
        
        text += "\n**Состав сборки:**\n"
        
        for i, product in enumerate(assembly_info['products'], 1):
            text += f"\n{i}. **{product['product_code']}** - {product['product_name'][:40]}"
            if len(product['product_name']) > 40:
                text += "..."
            text += f"\n   📦 Кол-во: {product['quantity']}"
            if product['quantity_in_package'] and product['quantity_in_package'] != 1:
                text += f" (в упаковке: {product['quantity_in_package']})"
            if product['unit_weight']:
                text += f" | ⚖️ Вес: {product['unit_weight']} кг"
            if product['secondary_packing']:
                text += f" | 📦 {product['secondary_packing']}"
        
        await message.answer(text, reply_markup=create_back_keyboard())
        
    except Exception as e:
        logger.error(f"Ошибка поиска сборки: {e}")
        await message.answer("❌ Ошибка при поиске сборки.")

@router.message(F.text == "📤 ЗАГРУЗИТЬ ХАРАКТЕРИСТИКИ")
async def handle_upload_specs(message: Message):
    """Обработка загрузки характеристик"""
    await message.answer(
        "📤 **ЗАГРУЗКА ХАРАКТЕРИСТИК ТОВАРОВ**\n\n"
        "Для загрузки характеристик отправьте CSV файл на почту:\n"
        "📧 **psppdbot@gmail.com**\n\n"
        "**Формат файла:**\n"
        "**Лист1 (Характеристики товаров):**\n"
        "• Код товара, Наименование, Кол-во, Вес ед., Гр. упаковка 2-го ур.\n"
        "• Стикер (35+), Стикер (35-) или УКЗ, Агрегация, Цветы\n"
        "• Алкоголь, УКЗ, Только УКЗ, Коэф.\n\n"
        "**Лист2 (Коды сборок):**\n"
        "• Код сборки, Код товара, Наименование, Кол-во, кол-во в упаковке\n\n"
        "Бот автоматически проверит почту и обработает файл.\n"
        "Дубликаты записей не добавляются в базу данных."
    )

@router.message(F.text == "📊 СТАТИСТИКА БАЗЫ")
async def handle_database_stats(message: Message):
    """Обработка статистики базы данных"""
    try:
        stats = await ProductManager.get_database_stats()
        
        text = "📊 **СТАТИСТИКА БАЗЫ ДАННЫХ**\n\n"
        text += f"📦 Товаров в базе: **{stats['product_count']}**\n"
        text += f"🔗 Сборок в базе: **{stats['assembly_count']}**\n"
        
        if stats['last_update']:
            update_time = format_time_for_display(stats['last_update'])
            text += f"🕐 Последнее обновление: {update_time}\n"
        
        if stats['last_file'] and stats['last_file']['name']:
            file_time = format_time_for_display(stats['last_file']['date'])
            text += f"📄 Последний файл: {stats['last_file']['name']}\n"
            text += f"📅 Загружен: {file_time}\n"
        
        text += f"\n📧 Статус характеристик: {DataCache.get_specs_status()}"
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка получения статистики БД: {e}")
        await message.answer("❌ Ошибка при получении статистики базы данных.")

@router.message(F.text == "✏️ РЕДАКТИРОВАТЬ")
async def handle_product_edit(message: Message, state: FSMContext):
    """Обработка редактирования товара"""
    data = await state.get_data()
    
    if 'current_product' not in data:
        # Если товар не выбран, просим ввести код
        await message.answer(
            "🔍 **ВЫБОР ТОВАРА ДЛЯ РЕДАКТИРОВАНИЯ**\n\n"
            "Введите код товара для редактирования:",
            reply_markup=create_back_keyboard()
        )
        await state.set_state(ProductStates.waiting_product_code)
        await state.update_data(edit_mode=True)  # Флаг режима редактирования
        return
    
    product_code = data['current_product']
    await process_product_edit(message, product_code, state)

async def process_product_edit(message: Message, product_code: str, state: FSMContext):
    """Процесс редактирования товара"""
    product = await ProductManager.get_product_by_code(product_code)
    
    if not product:
        await message.answer("❌ Товар не найден.")
        return
    
    await message.answer(
        f"✏️ **РЕДАКТИРОВАНИЕ ТОВАРА**\n\n"
        f"Код товара: **{product_code}**\n"
        f"Наименование: {product['name']}\n\n"
        f"Выберите поле для редактирования:",
        reply_markup=create_product_edit_keyboard()
    )
    await state.set_state(ProductStates.waiting_product_edit_field)

@router.message(ProductStates.waiting_product_edit_field)
async def handle_product_edit_field(message: Message, state: FSMContext):
    """Обработка выбора поля для редактирования"""
    field_mapping = {
        "📝 НАИМЕНОВАНИЕ": "name",
        "📦 КОЛИЧЕСТВО": "quantity",
        "⚖️ ВЕС ЕД.": "unit_weight",
        "📦 УПАКОВКА 2-ГО УР.": "secondary_packing",
        "🏷️ СТИКЕР 35+": "sticker_35_plus",
        "🏷️ СТИКЕР 35- ИЛИ УКЗ": "sticker_35_minus_or_ukz",
        "🔗 АГРЕГАЦИЯ": "aggregation",
        "🌸 ЦВЕТЫ": "flowers",
        "🍷 АЛКОГОЛЬ": "alcohol",
        "🏷️ УКЗ": "ukz",
        "✅ ТОЛЬКО УКЗ": "only_ukz",
        "📊 КОЭФФИЦИЕНТ": "coefficient",
        "🔙 НАЗАД": "back"
    }
    
    field_text = message.text
    
    if field_text not in field_mapping:
        await message.answer("❌ Выберите поле из списка:")
        return
    
    if field_text == "🔙 НАЗАД":
        data = await state.get_data()
        if 'current_product' in data:
            await show_product_details(message, data['current_product'], state)
        else:
            await state.clear()
            user = await UserManager.get_user(message.from_user.id)
            if user:
                await message.answer(
                    "📦 **БАЗА ТОВАРОВ**\n\n"
                    "Выберите действие:",
                    reply_markup=create_products_menu_keyboard()
                )
        return
    
    field_name = field_mapping[field_text]
    
    # Сохраняем выбранное поле
    await state.update_data(editing_field=field_name)
    
    # Запрашиваем новое значение
    field_prompts = {
        "name": "Введите новое наименование товара:",
        "quantity": "Введите новое количество (целое число):",
        "unit_weight": "Введите новый вес единицы (число с точкой):",
        "secondary_packing": "Введите новую групповую упаковку 2-го уровня:",
        "sticker_35_plus": "Введите новый стикер (35+):",
        "sticker_35_minus_or_ukz": "Введите новый стикер (35-) или УКЗ:",
        "aggregation": "Введите новую агрегацию:",
        "flowers": "Введите новые цветы:",
        "alcohol": "Алкоголь? (да/нет):",
        "ukz": "Введите новый УКЗ:",
        "only_ukz": "Только УКЗ? (да/нет):",
        "coefficient": "Введите новый коэффициент (число с точкой):"
    }
    
    await message.answer(field_prompts.get(field_name, "Введите новое значение:"))
    await state.set_state(ProductStates.waiting_product_edit_value)

@router.message(ProductStates.waiting_product_edit_value)async def handle_product_edit_value(message: Message, state: FSMContext):    """Обработка ввода нового значения с перерасчетом операций"""    new_value = message.text.strip()    data = await state.get_data()        if 'current_product' not in data or 'editing_field' not in data:        await message.answer("❌ Ошибка данных.")        await state.clear()        return        product_code = data['current_product']    field_name = data['editing_field']        try:        # Преобразуем значение в нужный тип        if field_name == "quantity":            new_value_clean = CSVProcessor.clean_value(new_value, 'int')        elif field_name in ["unit_weight", "coefficient"]:            new_value_clean = CSVProcessor.clean_value(new_value, 'float')        elif field_name in ["alcohol", "only_ukz"]:            new_value_clean = CSVProcessor.clean_value(new_value, 'bool')        else:            new_value_clean = CSVProcessor.clean_value(new_value, 'string')                # Сохраняем старое значение коэффициента для проверки изменений        old_product = await ProductManager.get_product_by_code(product_code)        old_coefficient = old_product.get('coefficient', 1.0) if old_product else 1.0                # Обновляем поле в БД        field_mapping = {            "name": "name = ?",            "quantity": "quantity = ?",            "unit_weight": "unit_weight = ?",            "secondary_packing": "secondary_packing = ?",            "sticker_35_plus": "sticker_35_plus = ?",            "sticker_35_minus_or_ukz": "sticker_35_minus_or_ukz = ?",            "aggregation": "aggregation = ?",            "flowers": "flowers = ?",            "alcohol": "alcohol = ?",            "ukz": "ukz = ?",            "only_ukz": "only_ukz = ?",            "coefficient": "coefficient = ?"        }                if field_name in field_mapping:            await Database.execute(                f"UPDATE product_properties SET {field_mapping[field_name]}, updated_at = CURRENT_TIMESTAMP WHERE product_code = ?",                (new_value_clean, product_code)            )                # Проверяем, нужно ли делать перерасчет операций        need_recalculation = False                # Перерасчет нужен если изменились эти поля:        if field_name == "coefficient":            try:                new_coefficient = float(new_value_clean)                if new_coefficient != float(old_coefficient):                    need_recalculation = True                    logger.info(f"Коэффициент изменился с {old_coefficient} на {new_coefficient}, нужен перерасчет")            except:                pass                if field_name in ["name", "alcohol", "ukz", "only_ukz"]:            need_recalculation = True            logger.info(f"Изменено поле {field_name}, нужен перерасчет")                # Выполняем перерасчет если нужно        if need_recalculation:            await message.answer("🔄 Выполняется перерасчет операций маркировщиков...")                        # Теперь этот метод доступен!            success = await ProductManager.recalculate_marker_operations(product_code)                        if success:                await message.answer(f"✅ Поле успешно обновлено и операции пересчитаны!")            else:                await message.answer(f"✅ Поле обновлено, но при перерасчете операций возникли ошибки")        else:            await message.answer(f"✅ Поле успешно обновлено!")                # Показываем обновленный товар        await show_product_details(message, product_code, state)                await state.clear()            except Exception as e:        logger.error(f"Ошибка обновления товара: {e}")        await message.answer(f"❌ Ошибка при обновлении: {e}")

# ==================== ОБРАБОТЧИКИ НАСТРОЕК ====================

@router.message(F.text == "📧 НАСТРОЙКИ ПОЧТЫ")
async def handle_email_settings(message: Message):
    """Обработка настроек почты"""
    await message.answer("📧 Функция настройки почты в разработке")

@router.message(F.text == "ℹ️ ПОМОЩЬ")
async def handle_help_settings(message: Message):
    """Обработка помощи в меню настроек"""
    await cmd_help(message)

@router.message(F.text == "🔄 ОБНОВИТЬ ДАННЫЕ")
async def handle_refresh_data(message: Message):
    """Обработка обновления данных"""
    await message.answer("🔄 Данные обновлены")

# ==================== ОБРАБОТЧИКИ ПОЛЬЗОВАТЕЛЕЙ ====================

@router.message(F.text == "👥 СПИСОК ПОЛЬЗОВАТЕЛЕЙ")
async def handle_users_list(message: Message):
    """Обработка списка пользователей"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "admin":
        await message.answer("❌ Доступ запрещен. Только администраторы могут просматривать список пользователей.")
        return
    
    try:
        users = await Database.fetch_all('''
            SELECT first_name, last_name, middle_name, role, organization, registered_at
            FROM users ORDER BY role, last_name
        ''')
        
        if not users:
            await message.answer("❌ Нет зарегистрированных пользователей")
            return
        
        text = "👥 **СПИСОК ПОЛЬЗОВАТЕЛЕЙ**\n\n"
        
        for i, user_data in enumerate(users, 1):
            first_name, last_name, middle_name, role, organization, registered_at = user_data
            role_display = ROLES.get(role, role)
            registered = format_time_for_display(registered_at)
            
            text += f"{i}. **{last_name} {first_name} {middle_name}**\n"
            text += f"   Роль: {role_display}\n"
            text += f"   Организация: {organization}\n"
            text += f"   Регистрация: {registered}\n\n"
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка получения пользователей: {e}")
        await message.answer("❌ Ошибка при получении списка пользователей")

@router.message(F.text == "📊 СТАТИСТИКА ПОЛЬЗОВАТЕЛЕЙ")
async def handle_users_stats(message: Message):
    """Обработка статистики пользователей"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "admin":
        await message.answer("❌ Доступ запрещен. Только администраторы могут просматривать статистику пользователей.")
        return
    
    await handle_general_stats(message)

@router.message(F.text == "👑 ИЗМЕНИТЬ ПРАВА")
async def handle_change_rights(message: Message, state: FSMContext):
    """Обработка изменения прав"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "admin":
        await message.answer("❌ Доступ запрещен. Только администраторы могут изменять права пользователей.")
        return
    
    try:
        # Получаем всех пользователей
        users = await UserManager.get_all_users()
        
        if not users:
            await message.answer("❌ Нет зарегистрированных пользователей")
            return
        
        text = "👥 **ВЫБЕРИТЕ ПОЛЬЗОВАТЕЛЯ ДЛЯ ИЗМЕНЕНИЯ ПРАВ**\n\n"
        
        # Создаем клавиатуру с номерами пользователей и кнопкой отмены
        keyboard_rows = []
        row = []
        
        for i, (telegram_id, first_name, last_name, role, organization) in enumerate(users, 1):
            role_display = ROLES.get(role, role)
            text += f"{i}. {last_name} {first_name} ({organization})\n"
            text += f"   Текущая роль: {role_display}\n"
            text += f"   ID: {telegram_id}\n\n"
            
            # Добавляем кнопку с номером пользователя
            row.append(KeyboardButton(text=str(i)))
            if len(row) == 3:  # 3 кнопки в ряд
                keyboard_rows.append(row)
                row = []
        
        # Добавляем последний ряд если он не полный
        if row:
            keyboard_rows.append(row)
        
        # Добавляем кнопку отмены
        keyboard_rows.append([KeyboardButton(text="❌ ОТМЕНА")])
        
        keyboard = ReplyKeyboardMarkup(keyboard=keyboard_rows, resize_keyboard=True)
        
        text += "Нажмите номер пользователя для изменения прав или ❌ ОТМЕНА для отмены:"
        
        await message.answer(text, reply_markup=keyboard)
        await state.set_state(AdminStates.waiting_user_for_role_change)
        
    except Exception as e:
        logger.error(f"Ошибка изменения прав: {e}")
        await message.answer("❌ Ошибка при получении списка пользователей")

@router.message(AdminStates.waiting_user_for_role_change)
async def handle_user_selected_for_role_change(message: Message, state: FSMContext):
    """Обработка выбора пользователя для изменения роли"""
    user_input = message.text.strip()
    
    # Проверка на отмену
    if user_input == "❌ ОТМЕНА":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    try:
        user_number = int(user_input)
        
        # Получаем всех пользователей
        users = await UserManager.get_all_users()
        
        if user_number < 1 or user_number > len(users):
            await message.answer("❌ Неверный номер пользователя. Попробуйте снова:")
            return
        
        selected_user = users[user_number - 1]
        telegram_id, first_name, last_name, current_role, organization = selected_user
        
        # Сохраняем данные в состоянии
        await state.update_data(
            selected_telegram_id=telegram_id,
            selected_name=f"{last_name} {first_name}",
            current_role=current_role
        )
        
        # Предлагаем выбрать новую роль
        keyboard = ReplyKeyboardMarkup(
            keyboard=[
                [KeyboardButton(text="🎯 Маркировщик")],
                [KeyboardButton(text="👨‍💼 Специалист")],
                [KeyboardButton(text="👑 Администратор")],
                [KeyboardButton(text="❌ ОТМЕНА")]
            ],
            resize_keyboard=True
        )
        
        current_role_display = ROLES.get(current_role, current_role)
        
        await message.answer(
            f"👤 **Пользователь:** {last_name} {first_name}\n"
            f"🏢 Организация: {organization}\n"
            f"🎯 Текущая роль: {current_role_display}\n\n"
            f"**Выберите новую роль:**",
            reply_markup=keyboard
        )
        
        await state.set_state(AdminStates.waiting_new_role)
        
    except ValueError:
        await message.answer("❌ Пожалуйста, нажмите номер пользователя или кнопку ❌ ОТМЕНА:")
    except Exception as e:
        logger.error(f"Ошибка выбора пользователя: {e}")
        await message.answer("❌ Ошибка при выборе пользователя")

@router.message(AdminStates.waiting_new_role)
async def handle_new_role_selected(message: Message, state: FSMContext):
    """Обработка выбора новой роли"""
    role_text = message.text.strip()
    
    if role_text == "❌ ОТМЕНА":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    # Преобразуем текст роли в значение
    role_mapping = {
        "🎯 Маркировщик": "marker",
        "👨‍💼 Специалист": "specialist", 
        "👑 Администратор": "admin"
    }
    
    if role_text not in role_mapping:
        await message.answer("❌ Пожалуйста, выберите роль из предложенных:")
        return
    
    new_role = role_mapping[role_text]
    
    # Получаем данные из состояния
    data = await state.get_data()
    telegram_id = data.get("selected_telegram_id")
    selected_name = data.get("selected_name")
    current_role = data.get("current_role")
    
    if new_role == current_role:
        await message.answer(f"❌ Пользователь уже имеет роль {ROLES.get(current_role, current_role)}")
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    # Изменяем роль
    success = await UserManager.change_user_role(telegram_id, new_role)
    
    if success:
        old_role_display = ROLES.get(current_role, current_role)
        new_role_display = ROLES.get(new_role, new_role)
        
        await message.answer(
            f"✅ **ПРАВА ИЗМЕНЕНЫ**\n\n"
            f"👤 Пользователь: {selected_name}\n"
            f"🔄 Роль изменена: {old_role_display} → {new_role_display}"
        )
        
        # Уведомляем пользователя об изменении прав
        try:
            await bot.send_message(
                telegram_id,
                f"👑 **ВАШИ ПРАВА ИЗМЕНЕНЫ**\n\n"
                f"Ваша роль была изменена администратором:\n"
                f"🔄 {old_role_display} → **{new_role_display}**\n\n"
                f"Перезапустите бота командой /start для применения изменений."
            )
        except Exception as e:
            logger.error(f"Ошибка уведомления пользователя: {e}")
    
    else:
        await message.answer("❌ Ошибка при изменении роли")
    
    await state.clear()
    
    # Возвращаем в меню пользователей
    user = await UserManager.get_user(message.from_user.id)
    if user:
        await message.answer(
            "👥 **МЕНЮ ПОЛЬЗОВАТЕЛЕЙ**\n\n"
            "Выберите действие:",
            reply_markup=create_users_menu_keyboard()
        )

# ==================== ОБРАБОТЧИКИ СТАТИСТИКИ ====================

@router.message(F.text == "📊 ОБЩАЯ СТАТИСТИКА")
async def handle_marker_general_stats(message: Message):
    """Обработка общей статистики для маркировщика"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    try:
        # Получаем статистику операций
        stats = await MarkerOperationsManager.get_total_stats(user['telegram_id'])
        
        if not stats or stats.get('total_operations', 0) == 0:
            await message.answer("📭 У вас еще нет внесенных операций")
            return
        
        # Получаем последние 7 дней статистики
        weekly_stats = await Database.fetch_all('''
            SELECT DATE(operation_date) as op_date,
                   COUNT(*) as operations_count,
                   SUM(product_quantity) as total_quantity
            FROM marker_operations 
            WHERE telegram_id = ?
              AND operation_date >= date('now', '-7 days')
            GROUP BY DATE(operation_date)
            ORDER BY op_date DESC
        ''', (user['telegram_id'],))
        
        text = f"📊 **ВАША СТАТИСТИКА**\n\n"
        text += f"👤 **{user['first_name']} {user['last_name']}**\n"
        text += f"🏢 Организация: {user['organization']}\n\n"
        
        text += f"📈 **ОБЩАЯ СТАТИСТИКА:**\n"
        text += f"• Всего операций: **{stats['total_operations']}**\n"
        text += f"• Общее количество товаров: **{stats['total_quantity']:,} шт.**\n".replace(',', ' ')
        text += f"• Всего стикеров: **{stats['total_stickers']:,} шт.**\n".replace(',', ' ')
        text += f"• Стикеров для маркировщика: **{stats['total_marker_stickers']:,} шт.**\n\n".replace(',', ' ')
        
        if stats.get('first_operation'):
            first_op = format_time_for_display(stats['first_operation'])
            text += f"📅 Первая операция: {first_op}\n"
        
        if stats.get('last_operation'):
            last_op = format_time_for_display(stats['last_operation'])
            text += f"📅 Последняя операция: {last_op}\n\n"
        
        if weekly_stats:
            text += "📅 **СТАТИСТИКА ЗА ПОСЛЕДНИЕ 7 ДНЕЙ:**\n"
            
            for stat in weekly_stats:
                op_date, operations_count, day_quantity = stat
                date_str = datetime.strptime(op_date, '%Y-%m-%d').strftime('%d.%m.%Y') if isinstance(op_date, str) else op_date.strftime('%d.%m.%Y')
                text += f"• {date_str}: {operations_count} операций, {day_quantity} шт.\n"
            
            # Рассчитываем средние значения
            total_weekly_ops = sum(stat[1] for stat in weekly_stats)
            total_weekly_qty = sum(stat[2] for stat in weekly_stats)
            
            if total_weekly_ops > 0:
                text += f"\n📊 **Средние показатели:**\n"
                text += f"• В день: {total_weekly_ops/len(weekly_stats):.1f} операций\n"
                text += f"• В день: {total_weekly_qty/len(weekly_stats):.0f} шт.\n"
                text += f"• За операцию: {total_weekly_qty/total_weekly_ops:.1f} шт."
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка получения статистики маркировщика: {e}")
        await message.answer("❌ Ошибка при получении статистики")

async def handle_my_stats(message: Message):
    """Обработка моей статистики"""
    telegram_id = message.from_user.id
    user = await UserManager.get_user(telegram_id)
    
    if not user:
        await message.answer("❌ Пользователь не найден")
        return
    
    try:
        stats = await UserManager.get_user_stats(telegram_id)
        
        text = f"📊 **ВАША СТАТИСТИКА**\n\n"
        text += f"👤 **{user['first_name']} {user['last_name']}**\n"
        text += f"🎯 Роль: {ROLES.get(user['role'], user['role'])}\n"
        text += f"🏢 Организация: {user['organization']}\n\n"
        text += f"📊 Всего сканирований: **{stats['total_scans']}**\n\n"
        
        # Статистика по дням
        daily_stats = await Database.fetch_all('''
            SELECT DATE(scanned_at) as scan_date, COUNT(*) as count 
            FROM scans 
            WHERE user_id = ? 
            GROUP BY DATE(scanned_at) 
            ORDER BY scan_date DESC 
            LIMIT 7
        ''', (user['id'],))
        
        if daily_stats:
            text += "**📅 ПОСЛЕДНИЕ 7 ДНЕЙ:**\n"
            for scan_date, count in daily_stats:
                date_str = datetime.strptime(scan_date, '%Y-%m-%d').strftime('%d.%m.%Y') if isinstance(scan_date, str) else scan_date.strftime('%d.%m.%Y')
                text += f"• {date_str}: {count} сканирований\n"
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка получения статистики: {e}")
        await message.answer("❌ Ошибка при получении статистики")

# ==================== ОБРАБОТЧИКИ СКАНИРОВАНИЯ ====================

@router.message(F.photo, ScanStates.waiting_photo)
async def handle_photo_scan(message: Message, state: FSMContext):
    """Обработка фото для сканирования"""
    try:
        # Получаем все фото из сообщения
        photos = message.photo
        
        if not photos:
            await message.answer(
                "❌ Фото не найдено. Отправьте фото с кодом.",
                reply_markup=create_back_keyboard()
            )
            return
        
        # Берем фото среднего размера (не самое большое, чтобы избежать таймаута)
        if len(photos) > 1:
            # Берем предпоследнее по размеру (обычно оптимальное качество/размер)
            best_photo = photos[-2]
        else:
            best_photo = photos[-1]
        
        await message.answer("🔄 **Обрабатываю фото...**")
        
        # Получаем фото с таймаутом
        try:
            file = await bot.get_file(best_photo.file_id)
            
            # Создаем временный файл для загрузки
            import tempfile
            temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.jpg')
            temp_path = temp_file.name
            temp_file.close()
            
            # Загружаем файл с таймаутом
            await bot.download_file(file.file_path, destination=temp_path)
            
            # Читаем файл
            with open(temp_path, 'rb') as f:
                image_data = f.read()
            
            # Удаляем временный файл
            import os
            os.unlink(temp_path)
            
        except Exception as download_error:
            logger.error(f"Ошибка загрузки фото: {download_error}")
            await message.answer(
                "❌ **ОШИБКА ЗАГРУЗКИ ФОТО**\n\n"
                "Попробуйте:\n"
                "• Отправить фото меньшего размера\n"
                "• Проверить интернет-соединение\n"
                "• Попробовать снова",
                reply_markup=create_back_keyboard()
            )
            return
        
        # Декодируем код
        code_value = decode_barcode_from_image(image_data)
        
        if not code_value:
            await message.answer(
                "❌ **НЕ УДАЛОСЬ РАСПОЗНАТЬ КОД**\n\n"
                "Попробуйте:\n"
                "• Сделать более четкое фото\n"
                "• Убедиться, что код хорошо освещен\n"
                "• Не обрезать края кода\n"
                "• Убедиться, что код в фокусе\n\n"
                "Отправьте новое фото или нажмите 🔙 НАЗАД",
                reply_markup=create_back_keyboard()
            )
            return
        
        user = await UserManager.get_user(message.from_user.id)
        if not user:
            await message.answer(
                "❌ **ПОЛЬЗОВАТЕЛЬ НЕ НАЙДЕН**\n\n"
                "Попробуйте перезапустить бота командой /start",
                reply_markup=create_back_keyboard()
            )
            return
        
        # Определяем тип кода
        if code_value.startswith("01") and len(code_value) >= 13:
            code_type = "EAN-13"
        elif code_value.startswith("http") or "qr" in code_value.lower():
            code_type = "QR-код"
        else:
            code_type = "Штрих-код"
        
        # Сохраняем сканирование
        await Database.execute('''
            INSERT INTO scans (user_id, code_type, code_value)
            VALUES (?, ?, ?)
        ''', (user['id'], code_type, code_value))
        
        # Обновляем активность
        await UserManager.update_activity(user['telegram_id'])
        
        # Проверяем код сборки для всех пользователей
        # Определяем, является ли пользователь админом/специалистом
        is_admin = user["role"] in ["admin", "specialist"]
        
        # Проверяем код сборки
        await check_assembly_code(message, code_value, user, state, is_admin)
        
        logger.info(f"✅ Сканирование успешно: {code_value} (тип: {code_type}, пользователь: {user['first_name']} [{user['role']}])")
        
        # ВАЖНО: НЕ возвращаемся в ScanStates.waiting_photo!
        # Состояние должно остаться таким, каким его установила check_assembly_code
        # (AdminMarkerStates.viewing_operations для админов или MarkerOperationStates.waiting_confirmation для маркировщиков)
        
    except asyncio.TimeoutError:
        logger.error("Таймаут при обработке фото")
        await message.answer(
            "⏱️ **ПРЕВЫШЕНО ВРЕМЯ ОБРАБОТКИ**\n\n"
            "Фото слишком большое или медленное соединение.\n"
            "Попробуйте:\n"
            "• Сжать фото перед отправкой\n"
            "• Отправить фото меньшего размера\n"
            "• Проверить интернет-соединение\n\n"
            "Отправьте фото снова или нажмите 🔙 НАЗАД",
            reply_markup=create_back_keyboard()
        )
    except Exception as e:
        logger.error(f"Ошибка обработки сообщения с фото: {e}", exc_info=True)
        await message.answer(
            "❌ **ОШИБКА СИСТЕМЫ**\n\n"
            "Попробуйте ещё раз или нажмите 🔙 НАЗАД",
            reply_markup=create_back_keyboard()
        )


async def check_assembly_code(message: Message, scanned_code: str, user: Dict, state: FSMContext, is_admin: bool = False):
    """Проверка кода сборки для всех пользователей"""
    try:
        # Парсим код сборки
        assembly_code = ProductManager.parse_assembly_code(scanned_code)
        
        if not assembly_code:
            await message.answer(
                f"❌ **НЕВЕРНЫЙ ФОРМАТ КОДА**\n\n"
                f"Не удалось извлечь код сборки.\n"
                f"Формат должен быть: XX12345678X\n\n"
                f"Попробуйте снова или обратитесь к администратору.",
                reply_markup=create_back_keyboard()
            )
            return
        
        # Ищем сборку в базе
        assembly_info = await ProductManager.get_assembly_info(assembly_code)
        
        if not assembly_info:
            error_message = f"❌ **КОД СБОРКИ НЕ НАЙДЕН**\n\n"
            error_message += f"🔢 Код сборки: **{assembly_code}**\n"
            
            if user["role"] == "marker":
                error_message += f"Такой код сборки отсутствует в базе данных.\n\n"
                error_message += f"**Обратитесь к старшему смены.**"
            else:
                error_message += f"Код сборки отсутствует в базе данных.\n"
                error_message += f"Проверьте правильность кода или загрузите характеристики."
            
            await message.answer(error_message, reply_markup=create_back_keyboard())
            return
        
        logger.info(f"🔄 Проверка сборки: '{assembly_code}' для пользователя {user['first_name']} (админ: {is_admin}, роль: {user['role']})")
        
        # Формируем информацию о сборке в зависимости от роли
        if is_admin:
            logger.info(f"📋 Отправляем информацию для АДМИНА {user['first_name']}")
            await send_admin_assembly_info(message, assembly_info, user, scanned_code, state)
        else:
            logger.info(f"📋 Отправляем информацию для МАРКИРОВЩИКА {user['first_name']}")
            await send_basic_assembly_info(message, assembly_info, user, scanned_code, state)
        
        # Логируем успешную проверку
        logger.info(f"✅ Пользователь {user['role']} {user['first_name']} проверил сборку {assembly_code}")
        
    except Exception as e:
        logger.error(f"Ошибка проверки сборки: {e}", exc_info=True)
        await message.answer(
            f"❌ **ОШИБКА ПРОВЕРКИ КОДА**\n\n"
            f"Произошла ошибка при проверке кода.\n"
            f"🔢 Код: `{scanned_code}`\n\n"
            f"Обратитесь к администратору.",
            reply_markup=create_back_keyboard()
        )

async def send_basic_assembly_info(message: Message, assembly_info: Dict, user: Dict, scanned_code: str, state: FSMContext = None):
    """Базовая информация о сборке с подтверждением (для маркировщиков)"""
    try:
        text = f"📦 **ПРОВЕРКА КОДА СБОРКИ**\n\n"
        text += f"🔢 **Код сборки:** {assembly_info['assembly_code']}\n"
        text += f"📊 **Товаров в сборке:** {len(assembly_info['products'])}\n\n"
        
        # Подготавливаем данные для сохранения
        operation_data = {
            'assembly_code': assembly_info['assembly_code'],
            'products': []
        }
        
        # Для каждого товара в сборке показываем информацию
        for i, product in enumerate(assembly_info['products'], 1):
            # Получаем характеристику товара
            product_details = await ProductManager.get_product_by_code(product['product_code'])
            
            # Инициализация переменных            stickers_count = product['quantity']            coefficient = 1.0            has_alcohol = False            has_ukz = False            only_ukz = False            marker_stickers_count = product['quantity']            price_per_unit = 0.0            product_payment = 0.0            marker_stickers_payment = 0.0            total_payment = 0.0                        # Проверяем, нужен ли расчет для пользователя (только для Евроторг)            is_eurotorg = user["organization"] == "Евроторг"                        if product_details:                # Получаем основные характеристики                coefficient = float(product_details.get('coefficient', 1.0))                has_alcohol = bool(product_details.get('alcohol', False))                has_ukz = bool(product_details.get('ukz', False))                only_ukz = bool(product_details.get('only_ukz', False))                                # Расчет стикеров (старая логика для всех)                stickers_count = int(product['quantity'] * coefficient)                                # Рассчитываем стикеры для маркировщика (старая логика)                quantity_in_package = product.get('quantity_in_package', 1)                marker_stickers_count = int(product['quantity'] / quantity_in_package) if quantity_in_package > 0 else product['quantity']                                # РАСЧЕТ ЗАРПЛАТЫ ТОЛЬКО ДЛЯ ЕВРОТОРГ                if is_eurotorg:                    # Получаем все характеристики товара для расчета                    unit_weight = float(product_details.get('unit_weight', 0.0))                    secondary_packing = bool(product_details.get('secondary_packing', False))                    sticker_35_plus = bool(product_details.get('sticker_35_plus', False))                    sticker_35_minus = bool(product_details.get('sticker_35_minus_or_ukz', False))                    flowers = bool(product_details.get('flowers', False))                    aggregation = bool(product_details.get('aggregation', False))                                        # 1. Рассчитываем расценку за 1 единицу товара                    if (flowers and str(flowers).lower().strip() in ['да', 'yes', 'true', '1', '+']) or \                       (aggregation and str(aggregation).lower().strip() in ['да', 'yes', 'true', '1', '+']):                        price_per_unit = 0.06                    else:                        # Обычный товар                        base = 0.003                        packing_add = 0.002 if secondary_packing else 0                        sticker_plus_add = 0.01 if sticker_35_plus else 0                        sticker_minus_add = 0.005 if sticker_35_minus else 0                                                # Расчет весовых коэффициентов                        # quantity_in_package_product берется из product_properties                        quantity_in_package_product = int(product_details.get('quantity', 1))                        total_weight = quantity_in_package_product * unit_weight                                                # Коэффициент 1 по общему весу                        if total_weight < 7:                            weight_coef_1 = 0.002                        else:                            weight_coef_1 = 0.007                                                # Коэффициент 2 по весу единицы                        if 0.75 <= unit_weight < 1.5:                            weight_coef_2 = 0.005                        elif 1.5 <= unit_weight < 2.5:                            weight_coef_2 = 0.02                        elif 2.5 <= unit_weight <= 5.0:                            weight_coef_2 = 0.035                        elif unit_weight > 5.0:                            weight_coef_2 = 0.05                        else:                            weight_coef_2 = 0  # для веса до 0.75 кг                                                price_per_unit = base + packing_add + sticker_plus_add + sticker_minus_add + weight_coef_1 + weight_coef_2                                        # 2. Рассчитываем оплату за товар                    product_payment = price_per_unit * product['quantity']                                        # 3. Стикеры для маркировщика уже рассчитаны выше, но пересчитаем для точности                    quantity_in_package_assembly = product.get('quantity_in_package', 1)                    marker_stickers_count_raw = product['quantity'] / quantity_in_package_assembly                                        # Округление до целых в большую сторону                    import math                    marker_stickers_count = math.ceil(marker_stickers_count_raw)                                        # 4. Оплата за стикеры маркировщика                    marker_stickers_payment = marker_stickers_count * 0.01                                        # 5. Общая оплата                    total_payment = product_payment + marker_stickers_payment            else:                # Если нет характеристик товара, сохраняем базовые значения                quantity_in_package = product.get('quantity_in_package', 1)                marker_stickers_count = int(product['quantity'] / quantity_in_package) if quantity_in_package > 0 else product['quantity']
            
            # Формируем текст для пользователя
            text += f"**Товар {i}:**\n"
            text += f"• **Код товара:** {product['product_code']}\n"
            text += f"• **Наименование:** {product['product_name'][:50]}"
            if len(product['product_name']) > 50:
                text += "..."
            text += f"\n• **Кол-во товара:** {product['quantity']} шт.\n"
            text += f"• **Кол-во стикеров:** {stickers_count} шт."
            if coefficient != 1.0:
                text += f" (коэф. {coefficient})"
            text += f"\n• **Стикеров Маркировщик:** {marker_stickers_count} шт.\n"
            
            if has_alcohol:
                text += "• 🍷 **Алкоголь:** Да\n"
            if has_ukz:
                text += "• 🏷️ **УКЗ:** Да\n"
            if only_ukz:
                text += "• ✅ **Только УКЗ:** Да\n"
            
            text += "\n"
            
            # Сохраняем данные для операции
            operation_data['products'].append({
                'product_code': product['product_code'],
                'product_name': product['product_name'],
                'product_quantity': product['quantity'],
                'stickers_count': stickers_count,
                'marker_stickers_count': marker_stickers_count,
                'has_alcohol': has_alcohol,
                'has_ukz': has_ukz,
                'only_ukz': only_ukz
            })
        
        # Сохраняем данные в состоянии
        if state:
            await state.update_data(marker_operation=operation_data)
            await state.set_state(MarkerOperationStates.waiting_confirmation)
        
        text += "\n**ПОДТВЕРДИТЕ ОПЕРАЦИЮ:**"
        
        await message.answer(text, reply_markup=create_marker_confirmation_keyboard())
        
    except Exception as e:
        logger.error(f"Ошибка формирования информации для маркировщика: {e}")
        await message.answer(
            "❌ Ошибка при обработке данных сборки.\nПопробуйте снова или обратитесь к администратору.",
            reply_markup=create_back_keyboard()
        )

async def send_admin_assembly_info(message: Message, assembly_info: Dict, user: Dict, scanned_code: str, state: FSMContext = None):    """Информация о сборке с возможностью внесения (для админов и специалистов)"""    try:        assembly_code = assembly_info['assembly_code']                # ПРОВЕРКА ДУБЛИКАТОВ перед показом информации        is_full_duplicate = await MarkerOperationsManager.check_full_assembly_duplicate(assembly_code)        duplicates = await MarkerOperationsManager.check_assembly_duplicates(assembly_code)        existing_codes = [dup['product_code'] for dup in duplicates]                text = f"🔍 **ПОДРОБНАЯ ИНФОРМАЦИЯ О СБОРКЕ**\n\n"        text += f"👑 **Режим: Администратор**\n"        text += f"🔢 **Код сборки:** `{assembly_code}`\n"        text += f"📷 **Отсканировано:** `{scanned_code}`\n"        text += f"📦 **Товаров в сборке:** {len(assembly_info['products'])}\n"        text += f"📊 **Общее количество:** {assembly_info['total_quantity']} шт.\n"                # Проверяем организацию пользователя        is_eurotorg = user["organization"] == "Евроторг"        if is_eurotorg:            text += f"💰 **Расчет зарплаты: ВКЛЮЧЕН (Евроторг)**\n"                # Показываем статус дубликатов        if is_full_duplicate:            duplicate_count = len(duplicates)            text += f"🚫 **СТАТУС: УЖЕ ВНЕСЕНО {duplicate_count}/{len(assembly_info['products'])} ТОВАРОВ**\n\n"                        if duplicates:                # Группируем по пользователям для краткости                users_count = {}                for dup in duplicates:                    user_name = dup['user']                    users_count[user_name] = users_count.get(user_name, 0) + 1                                text += "👤 **Внесено пользователями:**\n"                for user_name, count in users_count.items():                    text += f"• {user_name}: {count} товар(ов)\n"                text += "\n"                        text += "❌ **ПОВТОРНОЕ ВНЕСЕНИЕ ЗАПРЕЩЕНО!**\n\n"        else:            if duplicates:                duplicate_count = len(duplicates)                text += f"⚠️ **ВНИМАНИЕ:** {duplicate_count} товар(ов) уже внесены!\n\n"            else:                text += f"✅ **СТАТУС: ГОТОВА К ВНЕСЕНИЮ**\n\n"                if assembly_info['total_weight'] > 0:            text += f"⚖️ **Общий вес:** {assembly_info['total_weight']:.2f} кг\n"                text += f"\n**📋 ДЕТАЛЬНЫЙ СОСТАВ:**\n"                # Подготавливаем данные для сохранения        operation_data = {            'assembly_code': assembly_info['assembly_code'],            'products': []        }                total_stickers = 0        products_without_details = []        total_payment_for_eurotorg = 0.0                for i, product in enumerate(assembly_info['products'], 1):            # Получаем характеристику товара            product_details = await ProductManager.get_product_by_code(product['product_code'])                        # Инициализация переменных с значениями по умолчанию            stickers_count = product['quantity']            coefficient = 1.0            has_alcohol = False            has_ukz = False            only_ukz = False            marker_stickers_count = product['quantity']            price_per_unit = 0.0            product_payment = 0.0            marker_stickers_payment = 0.0            total_payment = 0.0                        if product_details:                # Получаем основные характеристики                coefficient = float(product_details.get('coefficient', 1.0))                has_alcohol = bool(product_details.get('alcohol', False))                has_ukz = bool(product_details.get('ukz', False))                only_ukz = bool(product_details.get('only_ukz', False))                                # Расчет стикеров (старая логика для всех)                stickers_count = int(product['quantity'] * coefficient)                                # Рассчитываем стикеры для маркировщика (старая логика)                quantity_in_package = product.get('quantity_in_package', 1)                marker_stickers_count = int(product['quantity'] / quantity_in_package) if quantity_in_package > 0 else product['quantity']                                # РАСЧЕТ ЗАРПЛАТЫ ТОЛЬКО ДЛЯ ЕВРОТОРГ                if is_eurotorg:                    # Получаем все характеристики товара для расчета                    unit_weight = float(product_details.get('unit_weight', 0.0))                    secondary_packing = bool(product_details.get('secondary_packing', False))                    sticker_35_plus = bool(product_details.get('sticker_35_plus', False))                    sticker_35_minus = bool(product_details.get('sticker_35_minus_or_ukz', False))                    flowers = bool(product_details.get('flowers', False))                    aggregation = bool(product_details.get('aggregation', False))                                        # 1. Рассчитываем расценку за 1 единицу товара                    flowers_str = str(flowers).lower().strip() if flowers else ""                    aggregation_str = str(aggregation).lower().strip() if aggregation else ""                                        true_values = ['да', 'yes', 'true', '1', '+', 'д', 'y', 't']                                        if (flowers_str in true_values) or (aggregation_str in true_values):                        logger.info(f"🔍 ПРИОРИТЕТНЫЕ КАТЕГОРИИ: flowers='{flowers_str}', aggregation='{aggregation_str}'")                        price_per_unit = 0.06                    else:                        logger.info(f"🔍 ОБЫЧНЫЙ РАСЧЕТ: flowers='{flowers_str}', aggregation='{aggregation_str}'")                        # обычный расчет                        logger.info(f"🔍 ОБЫЧНЫЙ: flowers='{flowers_str}', aggregation='{aggregation_str}'")                                            # Обычный товар                        base = 0.003                        packing_add = 0.002 if secondary_packing else 0                        sticker_plus_add = 0.01 if sticker_35_plus else 0                        sticker_minus_add = 0.005 if sticker_35_minus else 0                                                # Расчет весовых коэффициентов                        # quantity_in_package_product берется из product_properties                        quantity_in_package_product = int(product_details.get('quantity', 1))                        total_weight = quantity_in_package_product * unit_weight                                                # Коэффициент 1 по общему весу                        if total_weight < 7:                            weight_coef_1 = 0.002                        else:                            weight_coef_1 = 0.007                                                # Коэффициент 2 по весу единицы                        if 0.75 <= unit_weight < 1.5:                            weight_coef_2 = 0.005                        elif 1.5 <= unit_weight < 2.5:                            weight_coef_2 = 0.02                        elif 2.5 <= unit_weight <= 5.0:                            weight_coef_2 = 0.035                        elif unit_weight > 5.0:                            weight_coef_2 = 0.05                        else:                            weight_coef_2 = 0  # для веса до 0.75 кг                                                price_per_unit = base + packing_add + sticker_plus_add + sticker_minus_add + weight_coef_1 + weight_coef_2                                        # 2. Рассчитываем оплату за товар                    product_payment = price_per_unit * product['quantity']                                        # 3. Пересчитываем стикеры для маркировщика для точности                    quantity_in_package_assembly = product.get('quantity_in_package', 1)                    marker_stickers_count_raw = product['quantity'] / quantity_in_package_assembly                                        # Округление до целых в большую сторону                    marker_stickers_count = math.ceil(marker_stickers_count_raw)                                        # 4. Оплата за стикеры маркировщика                    marker_stickers_payment = marker_stickers_count * 0.01                                        # 5. Общая оплата                    total_payment = product_payment + marker_stickers_payment                    total_payment_for_eurotorg += total_payment            else:                # Если нет характеристик товара, сохраняем базовые значения                quantity_in_package = product.get('quantity_in_package', 1)                marker_stickers_count = int(product['quantity'] / quantity_in_package) if quantity_in_package > 0 else product['quantity']                products_without_details.append(product['product_code'])                        total_stickers += stickers_count                        # Формируем текст            text += f"\n{i}. **{product['product_code']}**"                        # Добавляем маркер дубликата            if product['product_code'] in existing_codes:                text += " 🚫"                        text += f"\n"                        product_name_display = product['product_name'][:50]            if len(product['product_name']) > 50:                product_name_display += "..."            text += f"   📝 **Наименование:** {product_name_display}\n"            text += f"   📦 **В сборке:** {product['quantity']} шт."                        if product['quantity_in_package'] and product['quantity_in_package'] != 1:                text += f" (в упаковке: {product['quantity_in_package']})"                        text += f"\n   🏷️ **Стикеров:** {stickers_count} шт."                        if coefficient != 1.0:                text += f" (коэф. {coefficient})"                        text += f"\n   👨‍🏭 **Маркировщику:** {marker_stickers_count} шт."                        # Показываем расчет зарплаты только для Евроторг            if is_eurotorg:                text += f"\n   💰 **Расчет зарплаты:**"                text += f"\n     • Расценка: {price_per_unit:.3f} руб./шт."                text += f"\n     • Товар: {product_payment:.2f} руб."                text += f"\n     • Стикеры: {marker_stickers_payment:.2f} руб."                text += f"\n     • ИТОГО: {total_payment:.2f} руб."                        # Добавляем информацию о дубликате            if product['product_code'] in existing_codes:                dup_info = next((dup for dup in duplicates if dup['product_code'] == product['product_code']), None)                if dup_info:                    text += f"\n   🚫 **Уже внесено:** {dup_info['user']} ({format_time_for_display(dup_info['operation_date'])})"                        # Дополнительная информация из характеристик            if product_details:                if product_details.get('unit_weight'):                    text += f"\n   ⚖️ **Вес ед.:** {product_details['unit_weight']} кг"                if product_details.get('secondary_packing'):                    text += f"\n   📦 **Упаковка 2-го ур.:** {product_details['secondary_packing']}"                if product_details.get('sticker_35_plus'):                    text += f"\n   🏷️ **Стикер (35+):** {product_details['sticker_35_plus']}"                if product_details.get('sticker_35_minus_or_ukz'):                    text += f"\n   🏷️ **Стикер (35-) или УКЗ:** {product_details['sticker_35_minus_or_ukz']}"                if has_alcohol:                    text += f"\n   🍷 **Алкоголь:** Да"                if has_ukz:                    text += f"\n   🏷️ **УКЗ:** {product_details['ukz'] if product_details.get('ukz') else 'Да'}"                if only_ukz:                    text += f"\n   ✅ **Только УКЗ:** Да"            else:                text += f"\n   ⚠️ **Характеристики товара не найдены в базе**"                        text += "\n"                        # Сохраняем данные для операции            operation_data['products'].append({                'product_code': product['product_code'],                'product_name': product['product_name'],                'product_quantity': product['quantity'],                'stickers_count': stickers_count,                'marker_stickers_count': marker_stickers_count,                'has_alcohol': has_alcohol,                'has_ukz': has_ukz,                'only_ukz': only_ukz,                'price_per_unit': price_per_unit,                'product_payment': product_payment,                'marker_stickers_payment': marker_stickers_payment,                'total_payment': total_payment            })                text += f"\n\n📊 **ИТОГО ПО СБОРКЕ:**\n"        text += f"• **Общее количество:** {assembly_info['total_quantity']} шт.\n"        text += f"• **Всего стикеров:** {total_stickers} шт.\n"                if assembly_info['total_weight'] > 0:            text += f"• **Общий вес:** {assembly_info['total_weight']:.2f} кг\n"                # Показываем итоговый расчет зарплаты для Евроторг        if is_eurotorg and total_payment_for_eurotorg > 0:            text += f"\n💰 **ИТОГО К ОПЛАТЕ (Евроторг): {total_payment_for_eurotorg:.2f} руб.**\n"                if products_without_details:            text += f"\n⚠️ **ВНИМАНИЕ:**\n"            text += f"Следующие товары не найдены в базе характеристик:\n"            for code in products_without_details:                text += f"• {code}\n"            text += f"Загрузите файл Лист1.csv для полной информации."                if duplicates and not is_full_duplicate:            text += f"\n\n⚠️ **НЕКОТОРЫЕ ТОВАРЫ УЖЕ ВНЕСЕНЫ!**\n"            text += f"При попытке внесения будут сохранены только новые товары."                # Сохраняем данные в состоянии для возможного внесения        if state:            await state.update_data(marker_operation=operation_data)                # Создаем клавиатуру для админа        keyboard_buttons = []                if not is_full_duplicate:            keyboard_buttons.append([KeyboardButton(text="✅ ВНЕСТИ ОПЕРАЦИЮ")])                keyboard_buttons.append([KeyboardButton(text="📦 ПОИСК ТОВАРА")])        keyboard_buttons.append([KeyboardButton(text="🔍 СКАНИРОВАТЬ ЕЩЁ")])        keyboard_buttons.append([KeyboardButton(text="🔙 НАЗАД")])                keyboard = ReplyKeyboardMarkup(            keyboard=keyboard_buttons,            resize_keyboard=True,            one_time_keyboard=True        )                await message.answer(text, reply_markup=keyboard)                # Устанавливаем состояние для админа        if state:            await state.set_state(AdminMarkerStates.viewing_operations)            logger.info(f"Установлено состояние: AdminMarkerStates.viewing_operations для кода {assembly_code}")            except Exception as e:        logger.error(f"Ошибка формирования информации для админа: {e}", exc_info=True)        await message.answer(            f"❌ **ОШИБКА ОБРАБОТКИ**\n\n"            f"Произошла ошибка при обработке данных сборки.\n"            f"🔢 Код: `{scanned_code}`\n\n"            f"Обратитесь к техническому специалисту.",            reply_markup=create_back_keyboard()        )

async def send_extended_assembly_info(message: Message, assembly_info: Dict, user: Dict, scanned_code: str):
    """Расширенная информация о сборке (для админов и специалистов)"""
    text = f"🔍 **ПОДРОБНАЯ ИНФОРМАЦИЯ О СБОРКЕ**\n\n"
    text += f"🔢 **Код сборки:** `{assembly_info['assembly_code']}`\n"
    text += f"📦 **Товаров в сборке:** {len(assembly_info['products'])}\n"
    text += f"📊 **Общее количество:** {assembly_info['total_quantity']} шт.\n"
    
    if assembly_info['total_weight'] > 0:
        text += f"⚖️ **Общий вес:** {assembly_info['total_weight']:.2f} кг\n"
    
    text += f"\n**📋 ДЕТАЛЬНЫЙ СОСТАВ:**\n"
    
    total_stickers = 0
    products_without_details = []
    
    for i, product in enumerate(assembly_info['products'], 1):
        # Получаем характеристику товара
        product_details = await ProductManager.get_product_by_code(product['product_code'])
        
        # Рассчитываем количество стикеров
        stickers_count = product['quantity']
        coefficient = 1.0
        
        if product_details:
            coefficient = float(product_details.get('coefficient', 1.0))
            stickers_count = int(product['quantity'] * coefficient)
        else:
            products_without_details.append(product['product_code'])
        
        total_stickers += stickers_count
        
        text += f"\n{i}. **{product['product_code']}**\n"
        text += f"   📝 **Наименование:** {product['product_name'][:50]}"
        if len(product['product_name']) > 50:
            text += "..."
        text += f"\n   📦 **В сборке:** {product['quantity']} шт."
        
        if product['quantity_in_package'] and product['quantity_in_package'] != 1:
            text += f" (в упаковке: {product['quantity_in_package']})"
        
        text += f"\n   🏷️ **Стикеров:** {stickers_count} шт."
        
        if coefficient != 1.0:
            text += f" (коэф. {coefficient})"
        
        # Дополнительная информация из характеристик
        
            text += f"\n   ⚠️ **Характеристики товара не найдены в базе**"
    
    text += f"\n\n📊 **ИТОГО:**\n"
    text += f"• **Общее количество:** {assembly_info['total_quantity']} шт.\n"
    text += f"• **Всего стикеров:** {total_stickers} шт.\n"
    
    if assembly_info['total_weight'] > 0:
        text += f"• **Общий вес:** {assembly_info['total_weight']:.2f} кг\n"
    
    if products_without_details:
        text += f"\n⚠️ **ВНИМАНИЕ:**\n"
        text += f"Следующие товары не найдены в базе характеристик:\n"
        for code in products_without_details:
            text += f"• {code}\n"
        text += f"Загрузите файл Лист1.csv для полной информации."
    
    # Добавляем кнопки действий для админов
    if user["role"] == "admin":
        keyboard = InlineKeyboardBuilder()
        keyboard.button(text="📦 Поиск товара", callback_data=f"search_product_{assembly_info['assembly_code']}")
        keyboard.button(text="🔍 Проверить другой код", callback_data="scan_another")
        keyboard.adjust(1)
        
        await message.answer(text, reply_markup=keyboard.as_markup())
    else:
        await message.answer(text, reply_markup=create_back_keyboard())

# ==================== ОБРАБОТЧИК МНОЖЕСТВЕННЫХ ФОТО ====================

@router.message(F.media_group_id, F.content_type.in_({'photo'}))
async def handle_media_group(message: Message, state: FSMContext):
    """Обработка группы фото (альбома)"""
    # Это будет обработано как несколько отдельных сообщений с фото
    # Каждое фото обрабатывается в handle_photo_scan
    pass

# ==================== ОБРАБОТЧИКИ МОИХ СКАНИРОВАНИЙ ====================

@router.message(F.text == "📋 ПОСЛЕДНИЕ ОПЕРАЦИИ")
async def handle_recent_operations(message: Message):
    """Обработка последних операций маркировщика"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    try:
        # Получаем последние 10 операций
        operations = await MarkerOperationsManager.get_user_operations(user['telegram_id'], limit=10)
        
        if not operations:
            await message.answer("📭 У вас еще нет внесенных операций")
            return
        
        text = f"📋 **ПОСЛЕДНИЕ ОПЕРАЦИИ**\n\n"
        
        for i, op in enumerate(operations, 1):
            date_str = format_time_for_display(op['operation_date'])
            product_name = op['product_name'][:30] + "..." if len(op['product_name']) > 30 else op['product_name']
            
            text += f"**{i}. {date_str}**\n"
            text += f"   📦 Товар: {op['product_code']} - {product_name}\n"
            text += f"   🔢 Сборка: {op['assembly_code']}\n"
            text += f"   🏷️ Количество: {op['product_quantity']} шт. (стикеров: {op['stickers_count']})\n"
            
            if op['has_alcohol']:
                text += "   🍷 Алкоголь\n"
            if op['has_ukz']:
                text += "   🏷️ УКЗ\n"
            
            text += "\n"
        
        # Добавляем быстрые ссылки на отчеты
        text += "📊 **БЫСТРЫЕ ОТЧЕТЫ:**\n"
        text += "• За сегодня\n"
        text += "• За неделю\n"
        text += "• За месяц\n\n"
        text += "Используйте **📄 ДЕТАЛЬНЫЙ ОТЧЕТ ЗА ПЕРИОД** для получения полного отчета в формате HTML"
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка получения операций маркировщика: {e}")
        await message.answer("❌ Ошибка при получении операций")

@router.message(F.text.in_(["За сегодня", "За неделю", "За месяц"]))
async def handle_quick_reports(message: Message):
    """Обработка быстрых отчетов за стандартные периоды"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        return
    
    from datetime import datetime, date, timedelta
    
    today = date.today()
    
    if message.text == "За сегодня":
        start_date = today
        end_date = today
        period_text = "сегодня"
    elif message.text == "За неделю":
        start_date = today - timedelta(days=7)
        end_date = today
        period_text = "последние 7 дней"
    elif message.text == "За месяц":
        start_date = today - timedelta(days=30)
        end_date = today
        period_text = "последние 30 дней"
    else:
        return
    
    await message.answer(f"📊 Генерация отчета за {period_text}...")
    
    try:
        html_file = await generate_marker_html_report(
            user['telegram_id'], 
            start_date, 
            end_date
        )
        
        # Отправляем файл
        with open(html_file, 'rb') as f:
            await message.answer_document(
                types.BufferedInputFile(f.read(), filename=f"отчет_{period_text}.html"),
                caption=f"📄 Отчет за {period_text}",
                reply_markup=ReplyKeyboardMarkup(
                    keyboard=[[KeyboardButton(text="🔙 НАЗАД")]],
                    resize_keyboard=True
                )
            )
        
        # Удаляем временный файл
        try:
            os.remove(html_file)
        except:
            pass
        
    except Exception as e:
        logger.error(f"Ошибка генерации быстрого отчета: {e}")
        await message.answer(f"❌ Ошибка при генерации отчета: {str(e)}")

@router.message(F.text == "📊 СТАТИСТИКА ПО ДНЯМ")
async def handle_daily_stats(message: Message):
    """Обработка статистики операций по дням"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    try:
        # Статистика операций по дням за последние 30 дней
        daily_stats = await Database.fetch_all('''
            SELECT 
                DATE(operation_date) as op_date,
                COUNT(*) as operations_count,
                SUM(product_quantity) as total_quantity,
                SUM(stickers_count) as total_stickers,
                SUM(marker_stickers_count) as total_marker_stickers
            FROM marker_operations 
            WHERE telegram_id = ?
            AND operation_date >= date('now', '-30 days')
            GROUP BY DATE(operation_date)
            ORDER BY op_date DESC
        ''', (user['telegram_id'],))
        
        if not daily_stats:
            await message.answer("📭 У вас нет операций за последние 30 дней")
            return
        
        text = f"📊 **СТАТИСТИКА ОПЕРАЦИЙ ПО ДНЯМ**\n\n"
        text += f"📅 **Последние 30 дней**\n\n"
        
        total_operations = 0
        total_quantity = 0
        total_stickers = 0
        total_marker_stickers = 0
        
        for stat in daily_stats:
            op_date, operations_count, day_quantity, day_stickers, day_marker_stickers = stat
            
            date_str = datetime.strptime(op_date, '%Y-%m-%d').strftime('%d.%m.%Y') if isinstance(op_date, str) else op_date.strftime('%d.%m.%Y')
            
            text += f"**{date_str}:**\n"
            text += f"• Операций: {operations_count}\n"
            text += f"• Товаров: {day_quantity} шт.\n"
            text += f"• Стикеров: {day_stickers} шт.\n"
            text += f"• Стикеров Маркировщик: {day_marker_stickers} шт.\n\n"
            
            total_operations += operations_count
            total_quantity += day_quantity
            total_stickers += day_stickers
            total_marker_stickers += day_marker_stickers
        
        text += f"📊 **ВСЕГО ЗА ПЕРИОД:**\n"
        text += f"• Операций: {total_operations}\n"
        text += f"• Товаров: {total_quantity} шт.\n"
        text += f"• Стикеров: {total_stickers} шт.\n"
        text += f"• Стикеров Маркировщик: {total_marker_stickers} шт.\n"
        text += f"📈 **Среднее в день:** {round(total_operations / len(daily_stats), 1)} операций"
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка получения статистики операций по дням: {e}")
        await message.answer("❌ Ошибка при получении статистики")

@router.message(F.text == "📄 ДЕТАЛЬНЫЙ ОТЧЕТ ЗА ПЕРИОД")
async def handle_detailed_report_request(message: Message, state: FSMContext):
    """Запрос периода для детального отчета"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    await message.answer(
        "📅 **ВЫБОР ПЕРИОДА ДЛЯ ОТЧЕТА**\n\n"
        "Введите начальную дату в формате **ДД.ММ.ГГГГ** (например, 01.12.2024):",
        reply_markup=ReplyKeyboardMarkup(
            keyboard=[[KeyboardButton(text="❌ ОТМЕНА")]],
            resize_keyboard=True
        )
    )
    await state.set_state(MarkerOperationStates.waiting_start_date)

@router.message(MarkerOperationStates.waiting_start_date)
async def handle_period_start_date(message: Message, state: FSMContext):
    """Обработка ввода начальной даты для отчета"""
    if message.text == "❌ ОТМЕНА":
        await state.clear()
        await show_marker_stats_menu(message)
        return
    
    try:
        start_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()
        await state.update_data(start_date=start_date)
        await message.answer(
            "Введите конечную дату в формате **ДД.ММ.ГГГГ**:",
            reply_markup=ReplyKeyboardMarkup(
                keyboard=[[KeyboardButton(text="❌ ОТМЕНА")]],
                resize_keyboard=True
            )
        )
        await state.set_state(MarkerOperationStates.waiting_end_date)
    except ValueError:
        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")

@router.message(MarkerOperationStates.waiting_end_date)
async def handle_period_end_date(message: Message, state: FSMContext):
    """Обработка ввода конечной даты для отчета"""
    if message.text == "❌ ОТМЕНА":
        await state.clear()
        await show_marker_stats_menu(message)
        return
    
    try:
        end_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()
        
        data = await state.get_data()
        start_date = data.get('start_date')
        
        if end_date < start_date:
            await message.answer("❌ Конечная дата должна быть позже начальной. Попробуйте снова:")
            return
        
        # Получаем пользователя
        user = await UserManager.get_user(message.from_user.id)
        if not user:
            await message.answer("❌ Пользователь не найден")
            await state.clear()
            return
        
        # Генерируем отчет
        await message.answer("📊 Генерация отчета...")
        
        try:
            html_file = await generate_marker_html_report(
                user['telegram_id'], 
                start_date, 
                end_date
            )
            
            # Отправляем файл пользователю
            with open(html_file, 'rb') as f:
                await message.answer_document(
                    types.BufferedInputFile(f.read(), filename=f"отчет_{start_date}_{end_date}.html"),
                    caption=f"📄 Отчет за период {start_date.strftime('%d.%m.%Y')} - {end_date.strftime('%d.%m.%Y')}",
                    reply_markup=ReplyKeyboardMarkup(
                        keyboard=[[KeyboardButton(text="🔙 НАЗАД")]],
                        resize_keyboard=True
                    )
                )
            
            # Удаляем временный файл
            try:
                os.remove(html_file)
            except:
                pass
            
            await state.clear()
            
        except ValueError as e:
            await message.answer(f"📭 {str(e)}")
            await state.clear()
        except Exception as e:
            logger.error(f"Ошибка генерации отчета: {e}")
            await message.answer(f"❌ Ошибка при генерации отчета: {str(e)}")
            await state.clear()
        
    except ValueError:
        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")
    except Exception as e:
        logger.error(f"Ошибка обработки даты: {e}")
        await message.answer("❌ Ошибка при обработке данных")
        await state.clear()

# ==================== ОБЩИЕ ОБРАБОТЧИКИ ====================

@router.message(Command("cancel"))
async def cmd_cancel(message: Message, state: FSMContext):
    """Отмена текущей операции"""
    current_state = await state.get_state()
    
    if current_state is None:
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        else:
            await message.answer("Нет активных операций для отмены")
        return
    
    await state.clear()
    
    # Показываем главное меню
    user = await UserManager.get_user(message.from_user.id)
    if user:
        await show_main_menu(message, user)
    else:
        await message.answer("✅ Операция отменена")

# ==================== ОБРАБОТЧИКИ ВВОДА КОДА ТОВАРА ====================

@router.message(F.text.startswith("📧 Отправить на"))
@router.message(F.text == "📧 Выслать на почту")async def handle_send_uch_report_new_email(message: Message, state: FSMContext):    """Обработка отправки отчета на новую почту"""    data = await state.get_data()    if not data.get('uch_excel_file'):        await message.answer("❌ Файл отчета не найден. Создайте отчет заново.")        return        # Вызываем функцию ТОЛЬКО с 2 аргументами:    await ask_for_email(message, state)

async def ask_for_email(message: Message, state: FSMContext):    """Запрашивает email у пользователя"""    # Получаем данные из состояния    data = await state.get_data()        # Проверяем, есть ли файл отчета в состоянии    if not data.get('uch_excel_file'):        await message.answer("❌ Файл отчета не найден. Создайте отчет заново.")        return        await message.answer(        "📧 **ВВЕДИТЕ АДРЕС ЭЛЕКТРОННОЙ ПОЧТЫ**\n\n"        "На этот адрес будет отправлен отчет.",        reply_markup=ReplyKeyboardMarkup(            keyboard=[[KeyboardButton(text="❌ Отмена")]],            resize_keyboard=True        )    )    await state.set_state(ProductStates.waiting_report_email)

async def send_uch_report_to_email(message: Message, state: FSMContext, email: str):    """Отправляет отчет участков на email"""    try:        data = await state.get_data()        excel_file = data.get('uch_excel_file')        section = data.get('uch_section', '')                # Проверяем, существует ли файл        if not excel_file or not os.path.exists(excel_file):            await message.answer("❌ Файл отчета не найден. Попробуйте снова.")            return                await message.answer(f"📧 Отправка отчета на {email}...")                # Отправляем файл        success = await send_email_with_report(excel_file, email)                if success:            # Сохраняем почту пользователя            await UserEmailManager.save_user_email(message.from_user.id, email)                        await message.answer(                f"✅ **Отчет отправлен на почту!**\n\n"                f"📧 Получатель: {email}\n"                f"📎 Файл: {os.path.basename(excel_file)}",                reply_markup=ReplyKeyboardMarkup(                    keyboard=[[KeyboardButton(text="🔙 В МЕНЮ")]],                    resize_keyboard=True                )            )        else:            await message.answer(                f"❌ **Ошибка отправки отчета**",                reply_markup=ReplyKeyboardMarkup(                    keyboard=[[KeyboardButton(text="🔙 В МЕНЮ")]],                    resize_keyboard=True                )            )                # Очищаем состояние после отправки        await state.clear()            except Exception as e:        logger.error(f"Ошибка отправки отчета: {e}", exc_info=True)        await message.answer(f"❌ Ошибка: {str(e)[:100]}")        await state.clear()

@router.message(ProductStates.waiting_report_email)async def handle_email_input(message: Message, state: FSMContext):    """Обработка ввода почты"""    if message.text == "❌ Отмена":        await state.clear()        await show_uch_report_actions(message, state)        return        email = message.text.strip().lower()        # Простая валидация email    if '@' not in email or '.' not in email:        await message.answer("❌ Неверный формат email. Пожалуйста, введите корректный адрес:")        return        # Отправляем отчет на почту    await send_uch_report_to_email(message, state, email)

async def ask_email_confirmation(message: Message, state: FSMContext, email: str):
    """Запрос подтверждения отправки на почту"""
    data = await state.get_data()
    section = data.get('report_section', '')
    
    await state.update_data(target_email=email)
    
    await message.answer(
        f"📧 **ПОДТВЕРЖДЕНИЕ ОТПРАВКИ**\n\n"
        f"Отчет для участка **{section.upper()}** будет отправлен на адрес:\n"
        f"**{email}**\n\n"
        f"Подтвердить отправку?",
        reply_markup=ReplyKeyboardMarkup(
            keyboard=[
                [KeyboardButton(text="✅ Да, отправить"), KeyboardButton(text="❌ Нет, отменить")],
                [KeyboardButton(text="✏️ Изменить почту")]
            ],
            resize_keyboard=True
        )
    )
    await state.set_state(ProductStates.waiting_email_confirmation)

@router.message(ProductStates.waiting_email_confirmation)
async def handle_email_confirmation(message: Message, state: FSMContext):
    """Обработка подтверждения отправки"""
    data = await state.get_data()
    email = data.get('target_email')
    html_file = data.get('current_html_file')
    
    if message.text == "✅ Да, отправить":
        if not html_file or not os.path.exists(html_file):
            await message.answer("❌ Файл отчета не найден")
            await state.clear()
            return
        
        await message.answer(f"📧 Отправка отчета на {email}...")
        
        try:
            # Отправляем отчет на почту
            success = await send_email_with_report(html_file, email)
            
            if success:
                await message.answer(f"✅ Отчет успешно отправлен на {email}")
            else:
                await message.answer(f"❌ Не удалось отправить отчет на {email}")
            
            # Очищаем состояние и возвращаемся к отчетам
            await state.clear()
            user = await UserManager.get_user(message.from_user.id)
            if user:
                await show_main_menu(message, user)
            
        except Exception as e:
            logger.error(f"Ошибка отправки отчета: {e}")
            await message.answer(f"❌ Ошибка при отправке: {str(e)}")
    
    elif message.text == "✏️ Изменить почту":
        await state.set_state(ProductStates.waiting_report_email)
        await message.answer(
            "Введите новый адрес электронной почты:",
            reply_markup=ReplyKeyboardMarkup(
                keyboard=[[KeyboardButton(text="❌ Отмена")]],
                resize_keyboard=True
            )
        )
    
    else:  # Отмена
        await state.clear()
        await show_report_actions_menu(message, state)

@router.message(F.text == "✏️ Изменить почту")
async def handle_change_email(message: Message, state: FSMContext):
    """Обработка изменения почты"""
    # Удаляем текущую почту
    await UserEmailManager.delete_user_email(message.from_user.id)
    
    await state.set_state(ProductStates.waiting_report_email)
    await message.answer(
        "✏️ **ИЗМЕНЕНИЕ ПОЧТЫ**\n\n"
        "Введите новый адрес электронной почты:",
        reply_markup=ReplyKeyboardMarkup(
            keyboard=[[KeyboardButton(text="❌ Отмена")]],
            resize_keyboard=True
        )
    )

@router.message(F.text == "❌ Отмена")
async def handle_cancel_report(message: Message, state: FSMContext):
    """Обработка отмены работы с отчетом"""
    current_state = await state.get_state()
    
    if current_state:
        await state.clear()
    
    # Возвращаемся в меню отчетов
    await message.answer(
        "📊 **МЕНЮ ОТЧЕТОВ**\n\n"
        "Выберите действие:",
        reply_markup=create_reports_menu_keyboard()
    )

@router.message(ProductStates.waiting_product_code)
async def handle_product_code_input(message: Message, state: FSMContext):
    """Обработка ввода кода товара для просмотра"""
    if not message.text:
        await message.answer("❌ Сообщение не содержит текста")
        return
    
    product_code = message.text.strip()
    data = await state.get_data()
    
    if data.get('edit_mode'):
        # Режим редактирования
        product = await ProductManager.get_product_by_code(product_code)
        
        if not product:
            await message.answer("❌ Товар не найден.")
            await state.update_data(edit_mode=False)
            return
        
        await message.answer(
            f"✏️ **РЕДАКТИРОВАНИЕ ТОВАРА**\n\n"
            f"Код товара: **{product_code}**\n"
            f"Наименование: {product['name']}\n\n"
            f"Выберите поле для редактирования:",
            reply_markup=create_product_edit_keyboard()
        )
        await state.update_data(current_product=product_code, edit_mode=False)
        await state.set_state(ProductStates.waiting_product_edit_field)
    else:
        # Режим просмотра
        await show_product_details(message, product_code, state)

async def process_product_edit(message: Message, product_code: str, state: FSMContext):
    """Процесс редактирования товара"""
    product = await ProductManager.get_product_by_code(product_code)
    
    if not product:
        await message.answer("❌ Товар не найден.")
        return
    
    await message.answer(
        f"✏️ **РЕДАКТИРОВАНИЕ ТОВАРА**\n\n"
        f"Код товара: **{product_code}**\n"
        f"Наименование: {product['name']}\n\n"
        f"Выберите поле для редактирования:",
        reply_markup=create_product_edit_keyboard()
    )
    await state.set_state(ProductStates.waiting_product_edit_field)

@router.message(F.text, ScanStates.waiting_photo)
async def handle_text_scan(message: Message, state: FSMContext):
    """Обработка текстового ввода кода"""
    if not message.text:
        await message.answer("❌ Сообщение не содержит текста")
        return
    
    text = message.text.strip()
    
    # Получаем пользователя
    user = await UserManager.get_user(message.from_user.id)
    if not user:
        await message.answer("❌ Пользователь не найден")
        return
    
    # Проверяем специальные команды/кнопки в первую очередь
    current_state = await state.get_state()
    logger.info(f"Текущее состояние: {current_state}, текст: '{text}'")
    
    # Сначала проверяем кнопку НАЗАД (должна работать всегда)
    if text == "🔙 НАЗАД":
        await handle_back_button(message, state)
        return
    
    # Если пользователь в состоянии просмотра операций админа, обрабатываем отдельно
    if current_state == AdminMarkerStates.viewing_operations:
        logger.info(f"Обработка кнопки админского просмотра: '{text}'")
        # Проверяем кнопки из этого состояния
        if text == "✅ ВНЕСТИ ОПЕРАЦИЮ":
            await handle_admin_confirm_operation(message, state)
            return
        elif text == "📦 ПОИСК ТОВАРА":
            await handle_admin_search_product(message, state)
            return
        elif text == "🔍 СКАНИРОВАТЬ ЕЩЁ":
            await handle_admin_scan_another(message, state)
            return
        elif text == "🔙 НАЗАД":
            await state.clear()
            await state.set_state(ScanStates.waiting_photo)
            await message.answer(
                "📷 **СКАНИРОВАНИЕ И ПРОВЕРКА КОДОВ**\n\n"
                "Отправьте фото или введите код сборки.\n"
                "Для возврата в главное меню нажмите 🔙 НАЗАД",
                reply_markup=create_back_keyboard()
            )
            return
    
    # Проверяем другие специальные состояния
    if current_state == MarkerOperationStates.waiting_confirmation:
        logger.info(f"Обработка кнопки подтверждения маркировщика: '{text}'")
        if text in ["✅ ВНЕСТИ", "✅ ДА, ВНЕСТИ"]:
            await handle_marker_confirm(message, state)
            return
        elif text == "❌ ОТМЕНА":
            await handle_marker_cancel(message, state)
            return
    
    # Если мы здесь, то это должен быть код для сканирования
    logger.info(f"Ручной ввод кода: '{text}' от пользователя {user['first_name']}")

    # Сохраняем сканирование как ручной ввод
    await Database.execute('''
        INSERT INTO scans (user_id, code_type, code_value)
        VALUES (?, ?, ?)
    ''', (user['id'], "Ручной ввод", text))
    
    # Обновляем активность
    await UserManager.update_activity(user['telegram_id'])
    
    # Проверяем код сборки
    is_admin = user["role"] in ["admin", "specialist"]
    await check_assembly_code(message, text, user, state, is_admin)
    
    # ВАЖНО: НЕ возвращаемся в ScanStates.waiting_photo!
    # Состояние должно остаться таким, каким его установила check_assembly_code

@router.message(AdminMarkerStates.waiting_organization_filter)
async def handle_organization_filter_selection(message: Message, state: FSMContext):
    """Обработка выбора организации для фильтра"""
    if message.text == "🔙 НАЗАД":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    organization = None if message.text == "Все организации" else message.text
    data = await state.get_data()
    
    await message.answer("🔄 **Формирую Excel-отчет...**")
    
    try:
        # Генерация отчета
        excel_file = await generate_excel_report(
            start_date=data['start_date'],
            end_date=data['end_date'],
            organization=organization
        )
        
        # Отправка файла пользователю
        with open(excel_file, 'rb') as file:
            await message.answer_document(
                types.BufferedInputFile(file.read(), filename=os.path.basename(excel_file)),
                caption=f"📊 **Полный отчет по операциям**\n"
                       f"Период: {data['start_date'].strftime('%d.%m.%Y')} - {data['end_date'].strftime('%d.%m.%Y')}\n"
                       f"Организация: {organization or 'Все'}"
            )
        
        # Сохраняем путь к файлу для возможной отправки на почту
        await state.update_data(excel_file_path=excel_file)
        
        # Предлагаем отправить на почту
        keyboard = ReplyKeyboardMarkup(
            keyboard=[
                [KeyboardButton(text="📧 ОТПРАВИТЬ НА ПОЧТУ")],
                [KeyboardButton(text="🔙 В МЕНЮ")]
            ],
            resize_keyboard=True
        )
        
        await message.answer(
            "✅ Отчет сформирован! Хотите отправить его на почту?",
            reply_markup=keyboard
        )
        
    except Exception as e:
        logger.error(f"Ошибка генерации отчета: {e}")
        await message.answer(f"❌ Ошибка при формировании отчета: {str(e)[:100]}")
        await state.clear()

# ==================== ОБРАБОТЧИКИ ОТЧЕТОВ МАРКИРОВЩИКА ====================

@router.message(F.text == "📄 ОТЧЕТ ЗА СЕГОДНЯ")
async def handle_today_report(message: Message):
    """Обработка отчета за сегодня"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    await message.answer("📊 Генерация отчета за сегодня...")
    
    try:
        # Сегодняшняя дата
        today = date.today()
        
        # Генерируем отчет
        html_file = await generate_marker_html_report(
            user['telegram_id'], 
            today, 
            today
        )
        
        # Отправляем файл пользователю
        with open(html_file, 'rb') as f:
            await message.answer_document(
                types.BufferedInputFile(f.read(), filename=f"отчет_за_сегодня_{today.strftime('%d.%m.%Y')}.html"),
                caption=f"📄 Отчет за сегодня ({today.strftime('%d.%m.%Y')})",
                reply_markup=ReplyKeyboardMarkup(
                    keyboard=[[KeyboardButton(text="🔙 НАЗАД")]],
                    resize_keyboard=True
                )
            )
        
        # Удаляем временный файл
        try:
            os.remove(html_file)
        except:
            pass
        
    except ValueError as e:
        await message.answer(f"📭 {str(e)}")
    except Exception as e:
        logger.error(f"Ошибка генерации отчета за сегодня: {e}")
        await message.answer(f"❌ Ошибка при генерации отчета: {str(e)}")

@router.message(F.text == "📅 ОТЧЕТ ЗА ТЕКУЩИЙ МЕСЯЦ")
async def handle_current_month_report(message: Message):
    """Обработка отчета за текущий месяц"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    await message.answer("📊 Генерация отчета за текущий месяц...")
    
    try:
        # Первое число текущего месяца
        today = date.today()
        first_day_of_month = today.replace(day=1)
        
        # Генерируем отчет
        html_file = await generate_marker_html_report(
            user['telegram_id'], 
            first_day_of_month, 
            today
        )
        
        # Отправляем файл пользователю
        with open(html_file, 'rb') as f:
            await message.answer_document(
                types.BufferedInputFile(f.read(), filename=f"отчет_за_месяц_{today.strftime('%m.%Y')}.html"),
                caption=f"📄 Отчет за текущий месяц ({first_day_of_month.strftime('%d.%m.%Y')} - {today.strftime('%d.%m.%Y')})",
                reply_markup=ReplyKeyboardMarkup(
                    keyboard=[[KeyboardButton(text="🔙 НАЗАД")]],
                    resize_keyboard=True
                )
            )
        
        # Удаляем временный файл
        try:
            os.remove(html_file)
        except:
            pass
        
    except ValueError as e:
        await message.answer(f"📭 {str(e)}")
    except Exception as e:
        logger.error(f"Ошибка генерации отчета за месяц: {e}")
        await message.answer(f"❌ Ошибка при генерации отчета: {str(e)}")

@router.message(F.text == "📆 ОТЧЕТ ЗА ПЕРИОД")
async def handle_period_report_request(message: Message, state: FSMContext):
    """Запрос периода для отчета"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    await message.answer(
        "📅 **ВЫБОР ПЕРИОДА ДЛЯ ОТЧЕТА**\n\n"
        "Введите начальную дату в формате **ДД.ММ.ГГГГ** (например, 01.12.2024):",
        reply_markup=ReplyKeyboardMarkup(
            keyboard=[[KeyboardButton(text="❌ ОТМЕНА")]],
            resize_keyboard=True
        )
    )
    await state.set_state(MarkerOperationStates.waiting_start_date)

@router.message(F.text == "🔙 В МЕНЮ")async def handle_back_to_menu(message: Message, state: FSMContext):    """Обработка кнопки возврата в главное меню"""    await state.clear()        user = await UserManager.get_user(message.from_user.id)    if user:        await show_main_menu(message, user)

@router.message(F.text == "📧 ОТПРАВИТЬ НА ПОЧТУ")
async def handle_send_to_email_button(message: Message):
    """Обработка отправки сформированного отчета на почту - БЕЗ ПРОВЕРКИ СОСТОЯНИЯ"""
    try:
        email_address = "shnyaka@eurotorg.by"
        
        # Ищем последний созданный Excel файл в папке excel_reports
        excel_reports_dir = 'excel_reports'
        if not os.path.exists(excel_reports_dir):
            await message.answer("❌ Папка с отчетами не найдена.")
            return
            
        # Ищем все Excel файлы
        excel_files = glob.glob(os.path.join(excel_reports_dir, '*.xlsx'))
        if not excel_files:
            await message.answer("❌ Excel файлы не найдены.")
            return
            
        # Берем самый свежий файл
        latest_file = max(excel_files, key=os.path.getmtime)
        
        await message.answer(f"📧 Отправка отчета на {email_address}...")
        
        success = await send_email_with_report(latest_file, email_address)
        
        if success:
            await message.answer(
                f"✅ **Отчет отправлен на почту!**\n\n"
                f"📧 Получатель: {email_address}\n"
                f"📎 Файл: {os.path.basename(latest_file)}",
                reply_markup=ReplyKeyboardMarkup(
                    keyboard=[[KeyboardButton(text="🔙 В МЕНЮ")]],
                    resize_keyboard=True
                )
            )
        else:
            await message.answer(
                f"❌ **Ошибка отправки отчета**",
                reply_markup=ReplyKeyboardMarkup(
                    keyboard=[[KeyboardButton(text="🔙 В МЕНЮ")]],
                    resize_keyboard=True
                )
            )
    
    except Exception as e:
        logger.error(f"Ошибка отправки отчета: {e}", exc_info=True)
        await message.answer(f"❌ Ошибка: {str(e)[:100]}")


# ==================== ПЛАНИРОВЩИКИ ====================

async def scheduled_email_check():
    """Планировщик проверки почты"""
    while True:
        try:
            now = datetime.now()
            check_time = config.get("email_check_time", "22:00")
            
            # Форматируем время для сравнения
            check_hour, check_minute = map(int, check_time.split(":"))
            check_datetime = now.replace(hour=check_hour, minute=check_minute, second=0, microsecond=0)
            
            # Если текущее время >= времени проверки
            if now >= check_datetime:
                logger.info("🕐 Проверяю почту на наличие отчетов и характеристик...")
                result = await EmailManager.check_all_emails()
                
                if result["status"] == "success":
                    logger.info(f"✅ Проверка почты завершена: {result['message']}")
                else:
                    logger.error(f"❌ Ошибка проверки почты: {result['message']}")
                
                # Ждем до следующего дня
                next_check = check_datetime + timedelta(days=1)
                wait_seconds = (next_check - now).total_seconds()
                logger.info(f"⏰ Следующая проверка через {wait_seconds/3600:.1f} часов")
                await asyncio.sleep(wait_seconds)
            else:
                # Ждем 1 минуту и проверяем снова
                await asyncio.sleep(60)
                
        except Exception as e:
            logger.error(f"Ошибка в планировщике: {e}")
            await asyncio.sleep(300)

async def scheduled_specs_check():
    """Планировщик проверки характеристик (упрощенный)"""
    while True:
        try:
            # Проверяем раз в 5 минут (настройка из конфига)
            interval = config.get("check_specs_interval", 300)
            
            logger.info("📦 Периодическая проверка характеристик...")
            
            # Просто ждем, основную проверку делает scheduled_email_check
            await asyncio.sleep(interval)
                
        except Exception as e:
            logger.error(f"Ошибка в планировщике характеристик: {e}")
            await asyncio.sleep(300)

# ==================== ЗАПУСК СИСТЕМЫ ====================

async def startup():
    """Запуск системы"""
    logger.info("🚀 Запуск системы...")
    
    try:
        # Инициализация БД (однократно)
        logger.info("🗄️ Инициализация базы данных...")
        await Database._initialize_db()
        
        # Проверяем наличие данных в БД для отчетов
        logger.info("🔄 Проверка данных отчетов в БД...")
        uch1_count = await Database.fetch_one("SELECT COUNT(*) FROM uch1_reports")
        uch2_count = await Database.fetch_one("SELECT COUNT(*) FROM uch2_reports")
        
        if uch1_count and uch1_count[0] > 0:
            logger.info(f"✅ В БД есть данные уч.1: {uch1_count[0]} записей")
        else:
            logger.info("⚠️ В БД нет данных уч.1")
            
        if uch2_count and uch2_count[0] > 0:
            logger.info(f"✅ В БД есть данные уч.2: {uch2_count[0]} записей")
        else:
            logger.info("⚠️ В БД нет данных уч.2")
        
        # Запуск планировщика проверки почты
        logger.info("📧 Запуск планировщика проверки почты...")
        asyncio.create_task(scheduled_email_check())
        
        # Запуск планировщика проверки характеристик товаров
        logger.info("📦 Запуск планировщика проверки характеристик...")
        asyncio.create_task(scheduled_specs_check())
        
        logger.info("✅ Система готова к работе")
        
    except Exception as e:
        logger.error(f"❌ Ошибка при запуске системы: {e}", exc_info=True)
        raise

async def shutdown():
    """Завершение работы системы"""
    logger.info("🛑 Завершение работы...")
    
    try:
        # Закрываем соединение с БД
        await Database.close()
        logger.info("✅ Соединение с БД закрыто")
        
        # Закрываем сессию бота
        await bot.session.close()
        logger.info("✅ Сессия бота закрыта")
        
    except Exception as e:
        logger.error(f"❌ Ошибка при завершении работы: {e}")
    
    logger.info("✅ Система остановлена")

@router.callback_query(F.data.startswith("details_"))async def handle_details_callback(callback_query: CallbackQuery, state: FSMContext):    """Обработка кнопок детализации - создает Excel"""    try:        data = callback_query.data                if data == "details_uch1":            section = "uch1"        elif data == "details_uch2":            section = "uch2"        elif data == "summary_details":            section = "summary"        else:            await callback_query.answer("❌ Неизвестный тип отчета")            return                await callback_query.answer("📊 Создание Excel отчета...")                # Генерируем Excel отчет        excel_file = await generate_uch_excel_report(section)                # Сохраняем путь к файлу и информацию об отчете        await state.update_data(            uch_excel_file=excel_file,            uch_section=section,            uch_file_saved=True  # Флаг, что файл сохранен        )                # Отправляем файл пользователю        with open(excel_file, 'rb') as f:            await callback_query.message.answer_document(                types.BufferedInputFile(f.read(), filename=os.path.basename(excel_file)),                caption=f"📊 Детальный отчет ({section})"            )                # Показываем кнопки действий        await show_uch_report_actions(callback_query.message, state)            except ValueError as e:        await callback_query.message.answer(f"📭 {str(e)}")        await callback_query.answer()    except Exception as e:        logger.error(f"Ошибка создания Excel отчета: {e}", exc_info=True)        await callback_query.message.answer(f"❌ Ошибка: {str(e)[:100]}")        await callback_query.answer()

# В методе show_uch_report_actions убираем кнопку промо:
async def show_uch_report_actions(message: Message, state: FSMContext):    """Показывает кнопки действий для отчетов участков"""    data = await state.get_data()    section = data.get('uch_section', '')        # Проверяем сохраненную почту пользователя    user_email = await UserEmailManager.get_user_email(message.from_user.id)        # Определяем текст для отчета    if section == "summary":        report_text = "сводный отчет"    elif section == "uch1":        report_text = "отчет Участка 1"    elif section == "uch2":        report_text = "отчет Участка 2"    else:        report_text = "отчет"        # Создаем клавиатуру    keyboard = []        # Кнопка отправки на почту    if user_email:        keyboard.append([KeyboardButton(text=f"📧 Отправить на {user_email}")])    else:        keyboard.append([KeyboardButton(text="📧 Выслать на почту")])        # Кнопка назад    keyboard.append([KeyboardButton(text="🔙 НАЗАД")])        reply_markup = ReplyKeyboardMarkup(        keyboard=keyboard,        resize_keyboard=True,        one_time_keyboard=True    )        await message.answer(        f"✅ **Excel {report_text} создан**\n\n"        f"Выберите действие:",        reply_markup=reply_markup    )

async def show_uch_report_actions(message: Message, state: FSMContext):
    """Показывает кнопки действий для отчетов участков"""
    data = await state.get_data()
    section = data.get('uch_section', '')
    
    # Проверяем сохраненную почту пользователя
    user_email = await UserEmailManager.get_user_email(message.from_user.id)
    
    text = f"📊 **ОТЧЕТ ДЛЯ УЧАСТКА {section.upper()} СОЗДАН**\n\n"
    
    # Создаем клавиатуру
    keyboard = []
   
    # Кнопка отправки на почту
    if user_email:
        keyboard.append([KeyboardButton(text=f"📧 Отправить на {user_email}")])
    else:
        keyboard.append([KeyboardButton(text="📧 Выслать на почту")])
    
    # Кнопка назад
    keyboard.append([KeyboardButton(text="🔙 НАЗАД")])
    
    reply_markup = ReplyKeyboardMarkup(
        keyboard=keyboard,
        resize_keyboard=True,
        one_time_keyboard=True
    )
    
    await message.answer(
        f"✅ **Excel отчет создан**\n\n"
        f"Выберите действие:",
        reply_markup=reply_markup
    )

@router.message(F.text == "📋 Детализация Уч.1")
async def handle_uch1_details_choice(message: Message, state: FSMContext):
    """Выбор детализации участка 1"""
    await state.update_data(report_section="uch1", report_promo=False)
    await generate_html_report_action(message, state)

@router.message(F.text == "📋 Детализация Уч.2")
async def handle_uch2_details_choice(message: Message, state: FSMContext):
    """Выбор детализации участка 2"""
    await state.update_data(report_section="uch2", report_promo=False)
    await generate_html_report_action(message, state)


async def show_uch1_details(message: Message, promo_only: bool = False):
    """Показать детализацию участка 1"""
    try:
        details = await CSVReportManager.get_uch1_details(promo_only)
        
        if not details:
            await message.answer("❌ Нет данных для отображения")
            return
        
        title = "📋 **ДЕТАЛИЗАЦИЯ УЧАСТОК 1**"
        if promo_only:
            title = "🎯 **ДЕТАЛИЗАЦИЯ ПРОМО УЧАСТОК 1**"
        
        text = f"{title}\n\n"
        
        total_quantity = 0
        for i, detail in enumerate(details[:50], 1):  # Ограничиваем 50 позициями
            product_name = detail['product_name'][:40] + "..." if len(detail['product_name']) > 40 else detail['product_name']
            text += f"{i}. **{detail['product_code']}**\n"
            text += f"   📝 {product_name}\n"
            text += f"   📦 {detail['quantity']:,} шт. | 📋 {detail['status']}\n".replace(',', ' ')
            if detail['promo'] and not promo_only:
                text += f"   🎯 Промо: {detail['promo']}\n"
            text += "\n"
            total_quantity += detail['quantity']
        
        if len(details) > 50:
            text += f"\n... и еще {len(details) - 50} позиций\n"
        
        text += f"\n📊 **ИТОГО:** {len(details)} позиций, {total_quantity:,} шт.".replace(',', ' ')
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка показа детализации уч.1: {e}")
        await message.answer("❌ Ошибка при получении детализации")

async def show_uch2_details(message: Message):
    """Показать детализацию участка 2"""
    try:
        details = await CSVReportManager.get_uch2_details()
        
        if not details:
            await message.answer("❌ Нет данных для отображения")
            return
        
        text = "📋 **ДЕТАЛИЗАЦИЯ УЧАСТОК 2**\n\n"
        
        total_quantity = 0
        for i, detail in enumerate(details[:50], 1):  # Ограничиваем 50 позициями
            product_name = detail['product_name'][:40] + "..." if len(detail['product_name']) > 40 else detail['product_name']
            text += f"{i}. **{detail['product_code']}**\n"
            text += f"   📝 {product_name}\n"
            text += f"   📦 {detail['quantity']:,} шт. | 📋 {detail['status']}\n".replace(',', ' ')
            if detail['end_date']:
                text += f"   📅 Окончание: {detail['end_date']}\n"
            text += "\n"
            total_quantity += detail['quantity']
        
        if len(details) > 50:
            text += f"\n... и еще {len(details) - 50} позиций\n"
        
        text += f"\n📊 **ИТОГО:** {len(details)} позиций, {total_quantity:,} шт.".replace(',', ' ')
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка показа детализации уч.2: {e}")
        await message.answer("❌ Ошибка при получении детализации")

@router.callback_query(F.data == "summary_details")async def handle_summary_details(callback_query: CallbackQuery, state: FSMContext):    """Обработка детализации сводного отчета"""    try:        await callback_query.answer("📊 Создание сводного отчета...")                # Генерируем Excel отчет        excel_file = await generate_uch_excel_report("summary")                # Сохраняем путь к файлу в состоянии        await state.update_data(            uch_excel_file=excel_file,            uch_section="summary",            uch_file_saved=True        )                # Отправляем файл пользователю        with open(excel_file, 'rb') as f:            await callback_query.message.answer_document(                types.BufferedInputFile(f.read(), filename=os.path.basename(excel_file)),                caption="📊 **ДЕТАЛЬНЫЙ СВОДНЫЙ ОТЧЕТ**"            )                # Показываем кнопки действий        await show_uch_report_actions(callback_query.message, state)            except ValueError as e:        await callback_query.message.answer(f"📭 {str(e)}")        await callback_query.answer()    except Exception as e:        logger.error(f"Ошибка создания сводного отчета: {e}", exc_info=True)        await callback_query.message.answer(f"❌ Ошибка: {str(e)[:100]}")        await callback_query.answer()

@router.callback_query(F.data == "summary_details")
async def handle_summary_details(callback_query: CallbackQuery, state: FSMContext):
    """Обработка детализации сводного отчета"""
    try:
        await callback_query.answer("Подготовка отчета...")
        
        # Проверяем сохраненную почту пользователя
        user_email = await UserEmailManager.get_user_email(callback_query.from_user.id)
        
        if user_email:
            # Предлагаем использовать сохраненную почту
            await callback_query.message.answer(
                f"📧 **ОТПРАВКА ОТЧЕТА НА ПОЧТУ**\n\n"
                f"Найдена ваша сохраненная почта: **{user_email}**\n\n"
                f"Отправить отчет на эту почту?",
                reply_markup=InlineKeyboardMarkup(
                    inline_keyboard=[
                        [
                            InlineKeyboardButton(text="✅ Да", callback_data="send_report_yes"),
                            InlineKeyboardButton(text="🔄 Изменить", callback_data="send_report_change")
                        ],
                        [
                            InlineKeyboardButton(text="❌ Отмена", callback_data="send_report_cancel")
                        ]
                    ]
                )
            )
        else:
            # Если почты нет, запрашиваем ее
            await callback_query.message.answer(
                "📧 **ОТПРАВКА ОТЧЕТА НА ПОЧТУ**\n\n"
                "Введите email для отправки отчета:",
                reply_markup=create_cancel_keyboard()
            )
            await state.set_state(ProductStates.waiting_report_email)
        
    except Exception as e:
        logger.error(f"Ошибка детализации сводного отчета: {e}")
        await callback_query.message.answer("❌ Ошибка при подготовке отчета")

@router.message(ProductStates.waiting_report_email)
async def handle_report_email_input(message: Message, state: FSMContext):
    """Обработка ввода email для отправки отчета"""
    if message.text == "❌ Отмена":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    email = message.text.strip().lower()
    
    # Простая валидация email
    if '@' not in email or '.' not in email:
        await message.answer("❌ Неверный формат email. Попробуйте снова:")
        return
    
    data = await state.get_data()
    report_type = data.get('report_type')
    
    if report_type == "uch":
        # Отправка отчета участков
        excel_file = data.get('uch_file')
        section = data.get('uch_section', '')
        promo_only = data.get('uch_promo_only', False)
        
        if not excel_file or not os.path.exists(excel_file):
            await message.answer("❌ Файл отчета не найден")
            await state.clear()
            return
        
        await send_uch_report_to_email(message, state, excel_file, email, section, promo_only)
    else:
        # Другие типы отчетов (если есть)
        await message.answer("❌ Неизвестный тип отчета")
    
    await state.clear()

async def main():
    """Главная функция"""
    # Проверка токена
    if not config["bot_token"]:
        logger.error("❌ Токен бота не указан в config.json")
        print("Создайте файл config.json с содержимым:")
        print(json.dumps({
            "bot_token": "ВАШ_ТОКЕН_БОТА",
            "admin_ids": [385691644],
            "email_check_time": "22:00",
            "cache_max_age_hours": 24,
            "auto_download_reports": True,
            "check_specs_interval": 300,
            "check_reports_interval": 86400,
            "email_settings": EMAIL_SETTINGS
        }, indent=2, ensure_ascii=False))
        sys.exit(1)
    
    try:
        await startup()
        
        # Запускаем бота
        await dp.start_polling(bot)
        
    except KeyboardInterrupt:
        logger.info("Получен сигнал завершения")
    except Exception as e:
        logger.error(f"Критическая ошибка: {e}", exc_info=True)
    finally:
        await shutdown()

# ==================== КОМАНДЫ АДМИНИСТРАТОРА ====================

@router.message(Command("check_duplicates"))
async def cmd_check_duplicates(message: Message):
    """Проверка дубликатов в базе (только для админов)"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "admin":
        await message.answer("❌ Команда доступна только администраторам")
        return
    
    try:
        # Находим дубликаты
        duplicates = await Database.fetch_all('''
            SELECT assembly_code, product_code, COUNT(*) as count,
                   GROUP_CONCAT(DISTINCT user_full_name) as users,
                   MIN(operation_date) as first_date,
                   MAX(operation_date) as last_date
            FROM marker_operations 
            GROUP BY assembly_code, product_code
            HAVING COUNT(*) > 1
            ORDER BY count DESC
            LIMIT 20
        ''')
        
        if not duplicates:
            await message.answer("✅ **ДУБЛИКАТОВ НЕ НАЙДЕНО**\n\nБаза данных чиста.")
            return
        
        duplicate_text = f"🔍 **НАЙДЕНО ДУБЛИКАТОВ:** {len(duplicates)}\n\n"
        
        for i, (assembly_code, product_code, count, users, first_date, last_date) in enumerate(duplicates, 1):
            first_str = format_time_for_display(first_date)
            last_str = format_time_for_display(last_date)
            
            duplicate_text += f"**{i}. {assembly_code} - {product_code}**\n"
            duplicate_text += f"   🚫 Копий: **{count}**\n"
            duplicate_text += f"   👤 Пользователи: {users[:50]}...\n" if len(users) > 50 else f"   👤 Пользователи: {users}\n"
            duplicate_text += f"   📅 Первый: {first_str}\n"
            duplicate_text += f"   📅 Последний: {last_str}\n\n"
        
        duplicate_text += "⚠️ **Уникальный индекс предотвращает новые дубликаты**"
        
        await message.answer(duplicate_text)
        
    except Exception as e:
        logger.error(f"Ошибка проверки дубликатов: {e}")
        await message.answer("❌ Ошибка при проверке дубликатов")
# В разделе с другими командами админа, например после cmd_check_duplicates@router.message(Command("recalc_product"))async def cmd_recalc_product(message: Message):    """Ручной перерасчет операций для товара"""    user = await UserManager.get_user(message.from_user.id)    if not user or user["role"] not in ["admin", "specialist"]:        await message.answer("❌ Команда доступна только администраторам и специалистам")        return        # Разбираем команду: /recalc_product <код товара>    args = message.text.split()    if len(args) < 2:        await message.answer("❌ Использование: /recalc_product <код товара>")        return        product_code = args[1]        await message.answer(f"🔄 Начинаю перерасчет операций для товара {product_code}...")        try:        success = await ProductManager.recalculate_marker_operations(product_code)                if success:            await message.answer(f"✅ Перерасчет операций для товара {product_code} завершен успешно")        else:            await message.answer(f"❌ Ошибка при перерасчете операций для товара {product_code}")                except Exception as e:        logger.error(f"Ошибка перерасчета: {e}")        await message.answer(f"❌ Ошибка: {str(e)}")        @router.message(Command("recalc_all"))async def cmd_recalc_all(message: Message):    """Массовый перерасчет всех операций"""    user = await UserManager.get_user(message.from_user.id)    if not user or user["role"] not in ["admin", "specialist"]:        await message.answer("❌ Команда доступна только администраторам и специалистам")        return        await message.answer("🔄 Начинаю массовый перерасчет всех операций...\nЭто может занять некоторое время.")        try:        # Получаем все уникальные коды товаров из операций        product_codes = await Database.fetch_all('''            SELECT DISTINCT product_code             FROM marker_operations            ORDER BY product_code        ''')                if not product_codes:            await message.answer("✅ Нет операций для перерасчета")            return                total_products = len(product_codes)        success_count = 0        error_count = 0                await message.answer(f"📊 Найдено товаров: {total_products}")                # Перерасчет по каждому товару        for idx, (product_code,) in enumerate(product_codes, 1):            try:                await message.answer(f"🔄 [{idx}/{total_products}] Обработка товара: {product_code}")                                success = await ProductManager.recalculate_marker_operations(product_code)                                if success:                    success_count += 1                else:                    error_count += 1                                    # Пауза чтобы не перегружать                await asyncio.sleep(0.5)                            except Exception as e:                logger.error(f"Ошибка перерасчета товара {product_code}: {e}")                error_count += 1                await message.answer(            f"📊 **МАССОВЫЙ ПЕРЕРАСЧЕТ ЗАВЕРШЕН**\n\n"            f"• Всего товаров: {total_products}\n"            f"• Успешно: {success_count}\n"            f"• С ошибками: {error_count}\n\n"            f"✅ Обновлены данные во всех операциях маркировщиков"        )            except Exception as e:        logger.error(f"Ошибка массового перерасчета: {e}")        await message.answer(f"❌ Ошибка: {str(e)}")
@router.message(Command("clean_duplicates"))
async def cmd_clean_duplicates(message: Message):
    """Очистка дубликатов (только для админов)"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "admin":
        await message.answer("❌ Команда доступна только администраторам")
        return
    
    try:
        # Сначала проверяем
        duplicates = await Database.fetch_all('''
            SELECT assembly_code, product_code, COUNT(*) as count
            FROM marker_operations 
            GROUP BY assembly_code, product_code
            HAVING COUNT(*) > 1
        ''')
        
        if not duplicates:
            await message.answer("✅ Дубликатов не найдено")
            return
        
        total_duplicates = len(duplicates)
        total_rows = sum(count for _, _, count in duplicates)
        
        # Создаем временную таблицу с уникальными записями
        await Database.execute('''
            CREATE TEMPORARY TABLE temp_unique_operations AS
            SELECT MIN(id) as keep_id
            FROM marker_operations 
            GROUP BY assembly_code, product_code
        ''')
        
        # Подсчитываем сколько будет удалено
        to_delete = total_rows - total_duplicates
        
        # Удаляем дубликаты
        await Database.execute('''
            DELETE FROM marker_operations 
            WHERE id NOT IN (SELECT keep_id FROM temp_unique_operations)
        ''')
        
        # Удаляем временную таблицу
        await Database.execute('DROP TABLE temp_unique_operations')
        
        await message.answer(
            f"✅ **ДУБЛИКАТЫ ОЧИЩЕНЫ**\n\n"
            f"📊 **СТАТИСТИКА:**\n"
            f"• Найдено дублирующих комбинаций: {total_duplicates}\n"
            f"• Всего записей до очистки: {total_rows}\n"
            f"• Удалено записей: {to_delete}\n"
            f"• Оставлено записей: {total_duplicates}\n\n"
            f"✅ База данных теперь содержит только уникальные записи."
        )
        
    except Exception as e:
        logger.error(f"Ошибка очистки дубликатов: {e}")
        await message.answer(f"❌ Ошибка при очистке дубликатов: {str(e)}")

if __name__ == "__main__":
    asyncio.run(main())# bot_enterprise_final.py
import os
import asyncio
import sys
import json
import logging
import glob
import openpyxl
import smtplib
import pandas as pd
from datetime import datetime, timedelta, date
from typing import Optional, Dict, List, Any, Tuple
import hashlib
import imaplib
import email
from email.header import decode_header
import time
import io
import aiofiles
import csv

# Основные библиотеки
import aiosqlite
from aiogram import Bot, Dispatcher, Router, types, F
from aiogram.filters import Command, StateFilter
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.context import FSMContext
from aiogram.fsm.storage.memory import MemoryStorage
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from aiogram.types import (
    BufferedInputFile, Message, CallbackQuery,
    InlineKeyboardMarkup, InlineKeyboardButton,
    ReplyKeyboardMarkup, ReplyKeyboardRemove,
    KeyboardButton
)
from aiogram.utils.keyboard import InlineKeyboardBuilder, ReplyKeyboardBuilder

# Для сканирования (опционально)
try:
    from pyzbar.pyzbar import decode
    from PIL import Image
    import cv2
    import numpy as np
    HAS_SCANNER = True
except ImportError:
    HAS_SCANNER = False

# Настройка логирования
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('bot.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# Константы
ROLES = {
    "marker": "Маркировщик",
    "specialist": "Специалист", 
    "admin": "Администратор"
}

ORGANIZATIONS = [
    "Евроторг",
    "Алгоритм", 
    "Неоальянс",
    "Паритет СВ"
]

SPECIALIST_PASSWORDS = ["harebovv", "mamchenkor"]
EMAIL_CHECK_TIME = "22:00"  # Время проверки почты для отчетов

# Настройки почты (заполни своими данными)
EMAIL_SETTINGS = {
    "imap_server": "imap.gmail.com",
    "email": "psppdbot@gmail.com",
    "password": "svrayxyskhfwojxx",
    "folder": "INBOX",
    "attachment_extensions": [".xls", ".xlsm", ".csv", ".xlsx"]
}

# Пути
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, 'users.db')
REPORTS_DIR = os.path.join(BASE_DIR, 'reports')
SPECS_DIR = os.path.join(BASE_DIR, 'specs_archive')
os.makedirs(REPORTS_DIR, exist_ok=True)
os.makedirs(SPECS_DIR, exist_ok=True)
REPORTS_DIR = os.path.join(BASE_DIR, 'reports')
SPECS_DIR = os.path.join(BASE_DIR, 'specs_archive')
os.makedirs(REPORTS_DIR, exist_ok=True)
os.makedirs(SPECS_DIR, exist_ok=True)

# ==================== КОНФИГУРАЦИЯ ====================

def load_config():
    """Загрузка конфигурации"""
    config_path = os.path.join(BASE_DIR, 'config.json')
    default_config = {
        "bot_token": "",
        #"admin_ids": [385691644],
        "email_check_time": "22:00",
        "cache_max_age_hours": 24,
        "auto_download_reports": True,
        "check_specs_interval": 300,  # Проверка характеристик каждые 5 минут
        "check_reports_interval": 86400,  # Проверка отчетов раз в день
        "email_settings": EMAIL_SETTINGS
    }
    
    try:
        if os.path.exists(config_path):
            with open(config_path, 'r', encoding='utf-8') as f:
                config = json.load(f)
                default_config.update(config)
    except Exception as e:
        logger.error(f"Ошибка загрузки конфигурации: {e}")
    
    return default_config

config = load_config()

# Инициализация бота
bot = Bot(token=config["bot_token"])
storage = MemoryStorage()
dp = Dispatcher(storage=storage)
router = Router()
dp.include_router(router)

# ==================== КЭШ ДАННЫХ ====================

class DataCache:
    """Кэш данных для быстрого доступа"""
    
    _instance = None
    _reports_cache = {
        "uch1": None,
        "uch2": None,
        "total": None,
        "last_update": None,
        "last_email_check": None,
        "email_status": "Не проверялась",
        "last_specs_check": None,
        "specs_status": "Не проверялась"
    }
    
    def __new__(cls):
        if cls._instance is None:
            cls._instance = super().__new__(cls)
        return cls._instance
    
    @classmethod
    def get_report(cls, section: str) -> Optional[Dict]:
        """Получение отчета из кэша"""
        return cls._reports_cache.get(section)
    
    @classmethod
    def set_report(cls, section: str, data: Dict):
        """Сохранение отчета в кэш"""
        cls._reports_cache[section] = data
        cls._reports_cache["last_update"] = datetime.now()
    
    @classmethod
    def get_total_report(cls) -> Optional[Dict]:
        """Получение сводного отчета из кэш"""
        return cls._reports_cache.get("total")
    
    @classmethod
    def set_total_report(cls, data: Dict):
        """Сохранение сводного отчета в кэш"""
        cls._reports_cache["total"] = data
    
    @classmethod
    def is_cache_stale(cls, hours: int = 24) -> bool:
        """Проверка устаревания кэша"""
        if not cls._reports_cache["last_update"]:
            return True
        
        time_diff = (datetime.now() - cls._reports_cache["last_update"]).total_seconds()
        return time_diff > (hours * 3600)
    
    @classmethod
    def update_email_status(cls, status: str, check_time: datetime = None, check_type: str = "reports"):
        """Обновление статуса проверки почты"""
        if check_type == "reports":
            cls._reports_cache["email_status"] = status
            if check_time:
                cls._reports_cache["last_email_check"] = check_time
        else:
            cls._reports_cache["specs_status"] = status
            if check_time:
                cls._reports_cache["last_specs_check"] = check_time
    
    @classmethod
    def get_email_status(cls) -> str:
        """Получение статуса почты"""
        return cls._reports_cache.get("email_status", "Не проверялась")
    
    @classmethod
    def get_specs_status(cls) -> str:
        """Получение статуса характеристик"""
        return cls._reports_cache.get("specs_status", "Не проверялась")
    
    @classmethod
    def get_last_email_check(cls) -> Optional[datetime]:
        """Получение времени последней проверки почты"""
        return cls._reports_cache.get("last_email_check")

# ==================== БАЗА ДАННЫХ ====================

class Database:
    """Менеджер базы данных"""
    
    _connection = None
    
    @classmethod
    async def get_connection(cls):
        """Получение соединения с БД"""
        if cls._connection is None:
            cls._connection = await aiosqlite.connect(DB_PATH)
            await cls._initialize_db()
        return cls._connection
    
    @staticmethod
    async def _initialize_db():
        """Инициализация структуры БД"""
        conn = await Database.get_connection()
    
        # Таблица пользователей
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                telegram_id INTEGER UNIQUE NOT NULL,
                username TEXT,
                first_name TEXT NOT NULL,
                last_name TEXT NOT NULL,
                middle_name TEXT NOT NULL,
                organization TEXT NOT NULL,
                role TEXT NOT NULL,
                permissions TEXT DEFAULT '{}',
                registered_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                last_activity DATETIME DEFAULT CURRENT_TIMESTAMP
            )
        ''')
    
        # Таблица сканирований
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS scans (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                code_type TEXT NOT NULL,
                code_value TEXT NOT NULL,
                scanned_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (user_id) REFERENCES users (id) ON DELETE CASCADE
            )
        ''')
    
        # Таблица характеристик товаров
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS product_properties (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                product_code TEXT NOT NULL UNIQUE,
                name TEXT NOT NULL,
                quantity INTEGER DEFAULT 0,
                unit_weight REAL DEFAULT 0.0,
                secondary_packing TEXT,
                sticker_35_plus TEXT,
                sticker_35_minus_or_ukz TEXT,
                aggregation TEXT,
                flowers TEXT,
                coefficient REAL DEFAULT 1.0,
                alcohol BOOLEAN DEFAULT FALSE,
                ukz TEXT,
                only_ukz BOOLEAN DEFAULT FALSE,
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
            )
        ''')
    
        # Таблица кодов сборок
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS assembly_codes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                assembly_code TEXT NOT NULL,
                product_code TEXT NOT NULL,
                product_name TEXT NOT NULL,
                quantity INTEGER DEFAULT 0,
                quantity_in_package INTEGER DEFAULT 1,
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (product_code) REFERENCES product_properties (product_code) ON DELETE CASCADE
            )
        ''')
    
        # Таблица истории загрузки характеристик
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS specs_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                file_name TEXT NOT NULL,
                file_hash TEXT NOT NULL,
                processed_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                products_processed INTEGER DEFAULT 0,
                assemblies_processed INTEGER DEFAULT 0
            )
        ''')
    
        # Таблица для отчетов Участка 1
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS uch1_reports (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                product_code TEXT NOT NULL,
                product_name TEXT NOT NULL,
                quantity INTEGER DEFAULT 0,
                status TEXT NOT NULL,
                promo TEXT,
                received_date DATETIME DEFAULT CURRENT_TIMESTAMP,
                report_date TEXT
            )
        ''')
    
        # Таблица для отчетов Участка 2
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS uch2_reports (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                product_code TEXT NOT NULL,
                product_name TEXT NOT NULL,
                quantity INTEGER DEFAULT 0,
                status TEXT NOT NULL,
                promo TEXT,
                received_date DATETIME DEFAULT CURRENT_TIMESTAMP,
                report_date TEXT
            )
        ''')
    
        # Таблица истории загрузки отчетов
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS reports_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                section TEXT NOT NULL,
                file_name TEXT NOT NULL,
                file_hash TEXT NOT NULL,
                rows_processed INTEGER DEFAULT 0,
                processed_at DATETIME DEFAULT CURRENT_TIMESTAMP
            )
        ''')
    
        # Таблица операций маркировщиков
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS marker_operations (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                operation_date DATETIME DEFAULT CURRENT_TIMESTAMP,
                user_full_name TEXT NOT NULL,
                user_organization TEXT NOT NULL,
                product_code TEXT NOT NULL,
                product_name TEXT NOT NULL,
                product_quantity INTEGER DEFAULT 0,
                stickers_count INTEGER DEFAULT 0,
                marker_stickers_count INTEGER DEFAULT 0,
                assembly_code TEXT NOT NULL,
                telegram_id INTEGER NOT NULL,
                has_alcohol BOOLEAN DEFAULT FALSE,
                has_ukz BOOLEAN DEFAULT FALSE,
                only_ukz BOOLEAN DEFAULT FALSE,
                user_id INTEGER NOT NULL,
                FOREIGN KEY (user_id) REFERENCES users (id) ON DELETE CASCADE
            )
        ''')
    
        # Таблица почт пользователей
        await conn.execute('''
            CREATE TABLE IF NOT EXISTS user_emails (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                telegram_id INTEGER UNIQUE NOT NULL,
                email TEXT NOT NULL,
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (telegram_id) REFERENCES users (telegram_id) ON DELETE CASCADE
            )
        ''')
        # Таблица заработной платы (только для Евроторг)        await conn.execute('''            CREATE TABLE IF NOT EXISTS salary_calculations (                id INTEGER PRIMARY KEY AUTOINCREMENT,                operation_id INTEGER NOT NULL,                calculation_date DATETIME DEFAULT CURRENT_TIMESTAMP,                user_full_name TEXT NOT NULL,                product_code TEXT NOT NULL,                product_name TEXT NOT NULL,                product_quantity INTEGER DEFAULT 0,                price_per_unit REAL DEFAULT 0.0,                product_payment REAL DEFAULT 0.0,                marker_stickers_count INTEGER DEFAULT 0,                marker_stickers_payment REAL DEFAULT 0.0,                total_payment REAL DEFAULT 0.0,                assembly_code TEXT NOT NULL,                operation_date DATETIME NOT NULL,                organization TEXT NOT NULL DEFAULT 'Евроторг',                FOREIGN KEY (operation_id) REFERENCES marker_operations (id) ON DELETE CASCADE            )        ''')    
        # Индексы для таблицы marker_operations
        await conn.execute('''
            CREATE UNIQUE INDEX IF NOT EXISTS idx_marker_operations_unique 
            ON marker_operations (assembly_code, product_code)
        ''')
    
        # Индекс для почт
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_user_emails_telegram ON user_emails (telegram_id)')
    
        # Остальные индексы
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_users_telegram_id ON users (telegram_id)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_users_role ON users (role)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_scans_user_date ON scans (user_id, scanned_at)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_product_properties_code ON product_properties (product_code)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_assembly_codes_assembly ON assembly_codes (assembly_code)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_assembly_codes_product ON assembly_codes (product_code)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_specs_history_hash ON specs_history (file_hash)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_marker_operations_date ON marker_operations (operation_date)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_marker_operations_user ON marker_operations (user_id)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_marker_operations_assembly ON marker_operations (assembly_code)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_marker_operations_product ON marker_operations (product_code)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_marker_operations_user_date ON marker_operations (user_id, operation_date)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_uch1_product_code ON uch1_reports (product_code)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_uch1_status ON uch1_reports (status)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_uch2_product_code ON uch2_reports (product_code)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_uch2_status ON uch2_reports (status)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_reports_history_section ON reports_history (section)')
        await conn.execute('CREATE INDEX IF NOT EXISTS idx_reports_history_hash ON reports_history (file_hash)')
        # Индекс для таблицы зарплаты        await conn.execute('CREATE INDEX IF NOT EXISTS idx_salary_calculations_date ON salary_calculations (calculation_date)')        await conn.execute('CREATE INDEX IF NOT EXISTS idx_salary_calculations_user ON salary_calculations (user_full_name)')        await conn.execute('CREATE INDEX IF NOT EXISTS idx_salary_calculations_operation ON salary_calculations (operation_id)')        
        await conn.commit()
        logger.info("✅ База данных инициализирована")
    
    @staticmethod
    async def execute(query: str, params: tuple = ()):
        """Выполнение запроса"""
        conn = await Database.get_connection()
        async with conn.execute(query, params) as cursor:
            await conn.commit()
            return cursor
    
    @staticmethod
    async def fetch_one(query: str, params: tuple = ()):
        """Получение одной записи"""
        conn = await Database.get_connection()
        async with conn.execute(query, params) as cursor:
            return await cursor.fetchone()
    
    @staticmethod
    async def fetch_all(query: str, params: tuple = ()):
        """Получение всех записей"""
        conn = await Database.get_connection()
        async with conn.execute(query, params) as cursor:
            return await cursor.fetchall()
    
    @staticmethod
    async def close():
        """Закрытие соединения"""
        if Database._connection:
            await Database._connection.close()
            Database._connection = None


# ==================== УТИЛИТЫ ====================

def parse_sqlite_datetime(dt_str: str) -> datetime:
    """Парсинг datetime из SQLite"""
    if not dt_str:
        return datetime.now()
    
    try:
        formats = [
            '%Y-%m-%d %H:%M:%S.%f',
            '%Y-%m-%d %H:%M:%S',
            '%Y-%m-%d'
        ]
        
        for fmt in formats:
            try:
                return datetime.strptime(dt_str, fmt)
            except ValueError:
                continue
        
        return datetime.now()
    except Exception:
        return datetime.now()

def format_time_for_display(dt_str: str) -> str:
    """Форматирование времени для отображения"""
    if not dt_str:
        return "недавно"
    
    dt = parse_sqlite_datetime(dt_str)
    now = datetime.now()
    
    diff = (now - dt).total_seconds()
    
    if diff < 60:
        return "только что"
    elif diff < 3600:
        minutes = int(diff // 60)
        return f"{minutes} мин назад"
    elif diff < 86400:
        hours = int(diff // 3600)
        return f"{hours} ч назад"
    else:
        days = diff // 86400
        if days < 2:
            return "вчера"
        elif days < 7:
            return f"{int(days)} дн. назад"
        else:
            return dt.strftime('%d.%m.%Y %H:%M')

def format_time_short(dt: datetime) -> str:
    """Короткое форматирование времени"""
    return dt.strftime('%H:%M')

def calculate_file_hash(filepath: str) -> str:
    """Вычисление хеша файла для проверки дубликатов"""
    hash_md5 = hashlib.md5()
    with open(filepath, "rb") as f:
        for chunk in iter(lambda: f.read(4096), b""):
            hash_md5.update(chunk)
    return hash_md5.hexdigest()

# ==================== ОБРАБОТКА CSV ФАЙЛОВ ====================

class CSVProcessor:
    """Класс для обработки CSV файлов с характеристиками товаров"""
    
    @staticmethod
    def detect_delimiter(filepath: str) -> str:
        """Определение разделителя в CSV файле"""
        try:
            with open(filepath, 'r', encoding='utf-8-sig') as f:
                first_line = f.readline()
            
            # Подсчитываем разные разделители
            semicolon_count = first_line.count(';')
            comma_count = first_line.count(',')
            tab_count = first_line.count('\t')
            pipe_count = first_line.count('|')
            
            # Выбираем разделитель с максимальным количеством
            delimiters = {';': semicolon_count, ',': comma_count, '\t': tab_count, '|': pipe_count}
            max_delimiter = max(delimiters, key=delimiters.get)
            
            # Если нет разделителей, используем точку с запятой по умолчанию
            if delimiters[max_delimiter] == 0:
                return ';'
            
            return max_delimiter
        except:
            return ';'  # По умолчанию точка с запятой
    
    @staticmethod
    def detect_encoding(filepath: str) -> str:
        """Определение кодировки файла"""
        encodings = ['utf-8-sig', 'utf-8', 'cp1251', 'windows-1251', 'iso-8859-1']
        
        for encoding in encodings:
            try:
                with open(filepath, 'r', encoding=encoding) as f:
                    f.read(1024)
                return encoding
            except UnicodeDecodeError:
                continue
        
        return 'utf-8-sig'
    
    @staticmethod
    def clean_value(value, field_type: str = 'string'):
        """Очистка значения в зависимости от типа поля"""
        if pd.isna(value) or value is None:
            if field_type == 'int':
                return 0
            elif field_type == 'float':
                return 0.0
            elif field_type == 'bool':
                return False
            else:
                return None
        
        value_str = str(value).strip()
        
        # Убираем лишние кавычки
        value_str = value_str.strip('"').strip("'")
        
        if value_str in ["", "нет", "отсутствует", "-", "0", "null", "None"]:
            if field_type == 'int':
                return 0
            elif field_type == 'float':
                return 0.0
            elif field_type == 'bool':
                return False
            else:
                return None
        
        if field_type == 'int':
            try:
                # Удаляем все нецифровые символы
                cleaned = ''.join(c for c in value_str if c.isdigit() or c in ',.')
                if cleaned:
                    # Заменяем запятую на точку
                    cleaned = cleaned.replace(',', '.')
                    return int(float(cleaned))
            except:
                return 0
            return 0
        
        elif field_type == 'float':
            try:
                cleaned = ''.join(c for c in value_str if c.isdigit() or c in ',.-')
                if cleaned:
                    cleaned = cleaned.replace(',', '.')
                    return float(cleaned)
            except:
                return 0.0
            return 0.0
        
        elif field_type == 'bool':
            value_lower = value_str.lower()
            true_values = ['да', 'yes', 'true', '1', '✓', '+', 'д', 'y', 't', '+']
            return value_lower in true_values
        
        else:  # string
            return value_str if value_str else None

# ==================== МЕНЕДЖЕР ХАРАКТЕРИСТИК ТОВАРОВ ====================

class ProductManager:
    """Управление характеристиками товаров"""
    
    @staticmethod
    def normalize_columns(df: pd.DataFrame, sheet_type: str = 'products') -> pd.DataFrame:
        """Нормализация названий колонок"""
        if df.empty:
            return df
            
        column_mapping = {}
        
        for col in df.columns:
            if pd.isna(col):
                continue
                
            col_str = str(col).strip().lower()
            
            # ФИКС: заменяем некорректные символы
            col_str = ''.join(c for c in col_str if c.isprintable())
            
            if sheet_type == 'products':
                # Маппинг для товаров
                if any(x in col_str for x in ['код', 'code']) and any(x in col_str for x in ['товар', 'product']):
                    column_mapping[col] = 'Код товара'
                elif 'наимен' in col_str or 'name' in col_str:
                    column_mapping[col] = 'Наименование'
                elif 'кол-во' in col_str or 'количество' in col_str:
                    column_mapping[col] = 'Кол-во'
                elif any(x in col_str for x in ['вес', 'weight']) and any(x in col_str for x in ['ед', 'unit']):
                    column_mapping[col] = 'Вес ед.'
                elif any(x in col_str for x in ['упаковк', 'pack']) and any(x in col_str for x in ['2', 'second']):
                    column_mapping[col] = 'Гр. упаковка 2-го ур.'
                elif 'стикер' in col_str and '35+' in col_str:
                    column_mapping[col] = 'Стикер (35+)'
                elif 'стикер' in col_str and '35-' in col_str:
                    column_mapping[col] = 'Стикер (35-) или УКЗ'
                elif 'агрегац' in col_str or 'aggregat' in col_str:
                    column_mapping[col] = 'Агрегация'
                elif 'цвет' in col_str or 'flower' in col_str:
                    column_mapping[col] = 'Цветы'
                elif 'алкоголь' in col_str or 'alcohol' in col_str:
                    column_mapping[col] = 'Алкоголь'
                elif 'укз' in col_str and 'только' not in col_str:
                    column_mapping[col] = 'УКЗ'
                elif 'только' in col_str and 'укз' in col_str:
                    column_mapping[col] = 'Только УКЗ'
                elif 'коэф' in col_str or 'coeff' in col_str:
                    column_mapping[col] = 'Коэф.'
            
            else:  # assemblies
                # Маппинг для сборок
                if any(x in col_str for x in ['код', 'code']) and any(x in col_str for x in ['сборк', 'assembly']):
                    column_mapping[col] = 'Код сборки'
                elif any(x in col_str for x in ['код', 'code']) and any(x in col_str for x in ['товар', 'product']):
                    column_mapping[col] = 'Код товара'
                elif 'наимен' in col_str or 'name' in col_str:
                    column_mapping[col] = 'Наименование'
                elif 'кол-во' in col_str or 'количество' in col_str:
                    if any(x in col_str for x in ['упаковк', 'pack', 'package']):
                        column_mapping[col] = 'Кол-во в упаковке'
                    else:
                        column_mapping[col] = 'Кол-во'
        
        if column_mapping:
            df = df.rename(columns=column_mapping)
            # ФИКС: удаляем возможные дубликаты колонок после переименования
            df = df.loc[:, ~df.columns.duplicated()]
        
        return df
    
    @staticmethod
    async def process_products_csv(filepath: str, filename: str) -> Dict:
        """Обработка CSV файла с характеристиками товаров (Лист1.csv)"""
        try:
            # Проверяем хеш файла для избежания дубликатов
            file_hash = calculate_file_hash(filepath)
            
            # Проверяем, не обрабатывали ли мы уже этот файл
            existing = await Database.fetch_one(
                "SELECT id FROM specs_history WHERE file_hash = ?",
                (file_hash,)
            )
            
            if existing:
                logger.info(f"Файл {filename} (товары) уже был обработан ранее (дубликат)")
                return {
                    "status": "skipped",
                    "message": "Файл уже был обработан ранее",
                    "products_processed": 0,
                    "products_skipped": 0
                }
            
            # Читаем CSV файл с товарами
            encoding = CSVProcessor.detect_encoding(filepath)
            delimiter = CSVProcessor.detect_delimiter(filepath)
            
            logger.info(f"Чтение файла товаров: {filename}, кодировка: {encoding}, разделитель: {repr(delimiter)}")
            
            try:
                df = pd.read_csv(
                    filepath,
                    delimiter=delimiter,
                    encoding=encoding,
                    dtype=str,
                    on_bad_lines='skip',
                    engine='python',
                    skip_blank_lines=True,
                    quotechar='"'
                )
            except Exception as e:
                logger.error(f"Ошибка чтения CSV файла товаров: {e}")
                return {"status": "error", "message": f"Ошибка чтения файла: {str(e)}"}
            
            if df.empty:
                logger.warning(f"Файл товаров {filename} пуст или имеет неверный формат")
                return {"status": "error", "message": "Файл пуст или имеет неверный формат"}
            
            logger.info(f"Прочитано строк в файле товаров: {len(df)}")
            
            # Удаляем пустые строки
            df = df.dropna(how='all')
            logger.info(f"Строк после удаления пустых: {len(df)}")
            
            # Нормализуем названия колонок
            df = ProductManager.normalize_columns(df, 'products')
            logger.info(f"Колонки после нормализации: {list(df.columns)}")
            
            # Проверяем наличие обязательной колонки "Код товара"
            if 'Код товара' not in df.columns:
                logger.error(f"В файле {filename} отсутствует обязательная колонка 'Код товара'")
                logger.error(f"Доступные колонки: {list(df.columns)}")
                return {"status": "error", "message": "Отсутствует колонка 'Код товара'"}
            
            # Обрабатываем товары
            products_processed = 0
            products_skipped = 0
            
            for idx, row in df.iterrows():
                try:
                    # Получаем код товара
                    product_code = None
                    product_code_val = row.get('Код товара')
                    if product_code_val is not None and pd.notna(product_code_val):
                        product_code = CSVProcessor.clean_value(str(product_code_val), 'string')
                    
                    if not product_code or product_code == '' or product_code == ';':
                        products_skipped += 1
                        continue
                    
                    # Проверяем существование товара
                    existing_product = await Database.fetch_one(
                        "SELECT id FROM product_properties WHERE product_code = ?",
                        (product_code,)
                    )
                    
                    if existing_product:
                        # Пропускаем дубликат (не обновляем)
                        products_skipped += 1
                        continue
                    
                    # ФИКС: безопасный доступ к значениям с проверкой на None
                    def safe_get(row, column_name, default=None, value_type='string'):
                        if column_name in df.columns:
                            val = row.get(column_name)
                            if pd.isna(val) or val is None:
                                return default
                            return CSVProcessor.clean_value(str(val), value_type)
                        return default
                    
                    # Подготавливаем данные для нового товара
                    product_data = {
                        'product_code': product_code,
                        'name': safe_get(row, 'Наименование', 'Не указано', 'string'),
                        'quantity': safe_get(row, 'Кол-во', 0, 'int'),
                        'unit_weight': safe_get(row, 'Вес ед.', 0.0, 'float'),
                        'secondary_packing': safe_get(row, 'Гр. упаковка 2-го ур.', None, 'string'),
                        'sticker_35_plus': safe_get(row, 'Стикер (35+)', None, 'string'),
                        'sticker_35_minus_or_ukz': safe_get(row, 'Стикер (35-) или УКЗ', None, 'string'),
                        'aggregation': safe_get(row, 'Агрегация', None, 'string'),
                        'flowers': safe_get(row, 'Цветы', None, 'string'),
                        'alcohol': safe_get(row, 'Алкоголь', False, 'bool'),
                        'ukz': safe_get(row, 'УКЗ', None, 'string'),
                        'only_ukz': safe_get(row, 'Только УКЗ', False, 'bool'),
                        'coefficient': safe_get(row, 'Коэф.', 1.0, 'float')
                    }
                    
                    # Создаем новый товар
                    await Database.execute('''
                        INSERT INTO product_properties 
                        (product_code, name, quantity, unit_weight, secondary_packing,
                         sticker_35_plus, sticker_35_minus_or_ukz, aggregation, flowers,
                         alcohol, ukz, only_ukz, coefficient)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ''', (
                        product_data['product_code'],
                        product_data['name'],
                        product_data['quantity'],
                        product_data['unit_weight'],
                        product_data['secondary_packing'],
                        product_data['sticker_35_plus'],
                        product_data['sticker_35_minus_or_ukz'],
                        product_data['aggregation'],
                        product_data['flowers'],
                        product_data['alcohol'],
                        product_data['ukz'],
                        product_data['only_ukz'],
                        product_data['coefficient']
                    ))
                    
                    products_processed += 1
                    
                    if products_processed % 50 == 0:
                        logger.info(f"Обработано товаров: {products_processed}")
                    
                except Exception as e:
                    logger.error(f"Ошибка обработки товара на строке {idx}: {e}")
                    products_skipped += 1
                    continue
            
            # Сохраняем историю обработки
            await Database.execute('''
                INSERT INTO specs_history 
                (file_name, file_hash, products_processed, assemblies_processed)
                VALUES (?, ?, ?, ?)
            ''', (filename, file_hash, products_processed, 0))
            
            logger.info(f"✅ Обработан файл товаров {filename}: новых - {products_processed}, пропущено - {products_skipped}")
            
            return {
                "status": "success",
                "message": f"Добавлено новых товаров: {products_processed}, пропущено: {products_skipped}",
                "products_processed": products_processed,
                "products_skipped": products_skipped
            }
            
        except Exception as e:
            logger.error(f"Ошибка обработки CSV файла товаров: {e}", exc_info=True)
            return {
                "status": "error",
                "message": f"Ошибка обработки товаров: {str(e)}"
            }
    
    @staticmethod
    async def process_assemblies_csv(filepath: str, filename: str) -> Dict:
        """Обработка CSV файла с кодами сборок (Лист2.csv)"""
        try:
            # Проверяем хеш файла для избежания дубликатов
            file_hash = calculate_file_hash(filepath)
            
            # Проверяем, не обрабатывали ли мы уже этот файл
            existing = await Database.fetch_one(
                "SELECT id FROM specs_history WHERE file_hash = ?",
                (file_hash,)
            )
            
            if existing:
                logger.info(f"Файл {filename} (сборки) уже был обработан ранее (дубликат)")
                return {
                    "status": "skipped",
                    "message": "Файл уже был обработан ранее",
                    "assemblies_processed": 0,
                    "assemblies_skipped": 0
                }
            
            # Читаем CSV файл со сборками
            encoding = CSVProcessor.detect_encoding(filepath)
            delimiter = CSVProcessor.detect_delimiter(filepath)
            
            logger.info(f"Чтение файла сборок: {filename}, кодировка: {encoding}, разделитель: {repr(delimiter)}")
            
            try:
                df = pd.read_csv(
                    filepath,
                    delimiter=delimiter,
                    encoding=encoding,
                    dtype=str,
                    on_bad_lines='skip',
                    engine='python',
                    skip_blank_lines=True,
                    quotechar='"'
                )
            except Exception as e:
                logger.error(f"Ошибка чтения CSV файла сборок: {e}")
                return {"status": "error", "message": f"Ошибка чтения файла: {str(e)}"}
            
            if df.empty:
                logger.warning(f"Файл сборок {filename} пуст или имеет неверный формат")
                return {"status": "error", "message": "Файл пуст или имеет неверный формат"}
            
            logger.info(f"Прочитано строк в файле сборок: {len(df)}")
            
            # Удаляем пустые строки
            df = df.dropna(how='all')
            logger.info(f"Строк после удаления пустых: {len(df)}")
            
            # Нормализуем названия колонок
            df = ProductManager.normalize_columns(df, 'assemblies')
            logger.info(f"Колонки после нормализации: {list(df.columns)}")
            
            # Проверяем наличие обязательных колонок
            if 'Код сборки' not in df.columns or 'Код товара' not in df.columns:
                logger.error(f"В файле {filename} отсутствуют обязательные колонки")
                logger.error(f"Доступные колонки: {list(df.columns)}")
                return {"status": "error", "message": "Отсутствуют обязательные колонки 'Код сборки' или 'Код товара'"}
            
            # Обрабатываем сборки
            assemblies_processed = 0
            assemblies_skipped = 0
            
            for idx, row in df.iterrows():
                try:
                    # Получаем код сборки и код товара
                    assembly_code = None
                    product_code = None
                    
                    # Безопасный доступ через .get()
                    assembly_val = row.get('Код сборки')
                    if assembly_val is not None and pd.notna(assembly_val):
                        assembly_code = CSVProcessor.clean_value(str(assembly_val), 'string')
                    
                    product_val = row.get('Код товара')
                    if product_val is not None and pd.notna(product_val):
                        product_code = CSVProcessor.clean_value(str(product_val), 'string')
                    
                    # Пропускаем пустые строки
                    if not assembly_code or not product_code or assembly_code == '' or product_code == '' or assembly_code == ';':
                        assemblies_skipped += 1
                        continue
                    
                    # Проверяем существование сборки
                    existing_assembly = await Database.fetch_one(
                        "SELECT id FROM assembly_codes WHERE assembly_code = ? AND product_code = ?",
                        (assembly_code, product_code)
                    )
                    
                    if existing_assembly:
                        # Пропускаем дубликат
                        assemblies_skipped += 1
                        continue
                    
                    # ФИКС: безопасный доступ с проверкой колонок
                    def safe_get_assembly(row, column_name, default=None, value_type='string'):
                        if column_name in df.columns:
                            val = row.get(column_name)
                            if pd.isna(val) or val is None:
                                return default
                            return CSVProcessor.clean_value(str(val), value_type)
                        return default
                    
                    # Подготавливаем данные для новой сборки
                    assembly_data = {
                        'assembly_code': assembly_code,
                        'product_code': product_code,
                        'product_name': safe_get_assembly(row, 'Наименование', 'Не указано', 'string'),
                        'quantity': safe_get_assembly(row, 'Кол-во', 0, 'int'),
                        'quantity_in_package': safe_get_assembly(row, 'Кол-во в упаковке', 1, 'int')
                    }
                    
                    # Создаем новую сборку
                    await Database.execute('''
                        INSERT INTO assembly_codes 
                        (assembly_code, product_code, product_name, quantity, quantity_in_package)
                        VALUES (?, ?, ?, ?, ?)
                    ''', (
                        assembly_data['assembly_code'],
                        assembly_data['product_code'],
                        assembly_data['product_name'],
                        assembly_data['quantity'],
                        assembly_data['quantity_in_package']
                    ))
                    
                    assemblies_processed += 1
                    
                    if assemblies_processed % 50 == 0:
                        logger.info(f"Обработано сборок: {assemblies_processed}")
                    
                except Exception as e:
                    logger.error(f"Ошибка обработки сборки на строке {idx}: {e}")
                    assemblies_skipped += 1
                    continue
            
            # Сохраняем историю обработки
            await Database.execute('''
                INSERT INTO specs_history 
                (file_name, file_hash, products_processed, assemblies_processed)
                VALUES (?, ?, ?, ?)
            ''', (filename, file_hash, 0, assemblies_processed))
            
            logger.info(f"✅ Обработан файл сборок {filename}: новых - {assemblies_processed}, пропущено - {assemblies_skipped}")
            
            return {
                "status": "success",
                "message": f"Добавлено новых сборок: {assemblies_processed}, пропущено: {assemblies_skipped}",
                "assemblies_processed": assemblies_processed,
                "assemblies_skipped": assemblies_skipped
            }
            
        except Exception as e:
            logger.error(f"Ошибка обработки CSV файла сборок: {e}", exc_info=True)
            return {
                "status": "error",
                "message": f"Ошибка обработки сборок: {str(e)}"
            }
    
    @staticmethod
    async def process_csv_file(filepath: str, filename: str) -> Dict:
        """Обработка CSV файла (определяет тип автоматически)"""
        try:
            # Пытаемся определить тип файла по имени
            filename_lower = filename.lower()
            
            if "лист1" in filename_lower or "sheet1" in filename_lower or "товар" in filename_lower:
                return await ProductManager.process_products_csv(filepath, filename)
            elif "лист2" in filename_lower or "sheet2" in filename_lower or "сбор" in filename_lower:
                return await ProductManager.process_assemblies_csv(filepath, filename)
            else:
                # Пробуем определить по содержимому
                try:
                    # Читаем первые несколько строк
                    with open(filepath, 'r', encoding='utf-8-sig', errors='ignore') as f:
                        first_lines = f.read(5000)
                    
                    first_lines_lower = first_lines.lower()
                    
                    # Проверяем наличие ключевых слов
                    if "код сборки" in first_lines_lower and "код товара" in first_lines_lower:
                        return await ProductManager.process_assemblies_csv(filepath, filename)
                    elif "код товара" in first_lines_lower and "наименование" in first_lines_lower:
                        return await ProductManager.process_products_csv(filepath, filename)
                    else:
                        # По умолчанию считаем файлом товаров
                        return await ProductManager.process_products_csv(filepath, filename)
                        
                except Exception as read_error:
                    logger.error(f"Ошибка определения типа файла: {read_error}")
                    # По умолчанию считаем файлом товаров
                    return await ProductManager.process_products_csv(filepath, filename)
                    
        except Exception as e:
            logger.error(f"Ошибка определения типа файла: {e}", exc_info=True)
            return {"status": "error", "message": f"Не удалось определить тип файла: {str(e)}"}
    
    @staticmethod
    async def get_product_by_code(product_code: str) -> Optional[Dict]:
        """Получение товара по коду"""
        try:
            product = await Database.fetch_one('''
                SELECT * FROM product_properties WHERE product_code = ?
            ''', (product_code,))
            
            if product:
                columns = ['id', 'product_code', 'name', 'quantity', 'unit_weight',
                          'secondary_packing', 'sticker_35_plus', 'sticker_35_minus_or_ukz',
                          'aggregation', 'flowers', 'coefficient', 'alcohol', 'ukz',
                          'only_ukz', 'created_at', 'updated_at']
                
                product_dict = dict(zip(columns, product))
                
                # ПРЕОБРАЗУЕМ ЧИСЛА
                try:
                    product_dict['quantity'] = int(product_dict['quantity']) if product_dict['quantity'] is not None else 0
                except:
                    product_dict['quantity'] = 0
                
                try:
                    product_dict['unit_weight'] = float(product_dict['unit_weight']) if product_dict['unit_weight'] is not None else 0.0
                except:
                    product_dict['unit_weight'] = 0.0
                
                try:
                    product_dict['coefficient'] = float(product_dict['coefficient']) if product_dict['coefficient'] is not None else 1.0
                except:
                    product_dict['coefficient'] = 1.0
                
                # ПРЕОБРАЗУЕМ BOOLEAN
                if isinstance(product_dict['alcohol'], str):
                    product_dict['alcohol'] = product_dict['alcohol'].lower() in ['да', 'yes', 'true', '1', '+']
                
                if isinstance(product_dict['only_ukz'], str):
                    product_dict['only_ukz'] = product_dict['only_ukz'].lower() in ['да', 'yes', 'true', '1', '+']
                
                return product_dict
            
            return None
        except Exception as e:
            logger.error(f"Ошибка получения товара: {e}")
            return None
    
    @staticmethod
    async def search_products(search_term: str, limit: int = 20) -> List[Dict]:
        """Поиск товаров по названию или коду"""
        try:
            results = await Database.fetch_all('''
                SELECT product_code, name, quantity, unit_weight 
                FROM product_properties 
                WHERE name LIKE ? OR product_code LIKE ?
                ORDER BY name
                LIMIT ?
            ''', (f'%{search_term}%', f'%{search_term}%', limit))
            
            return [
                {
                    'product_code': row[0],
                    'name': row[1],
                    'quantity': row[2],
                    'unit_weight': row[3]
                }
                for row in results
            ]
        except Exception as e:
            logger.error(f"Ошибка поиска товаров: {e}")
            return []
    
    @staticmethod
    async def get_assembly_info(assembly_code: str) -> Optional[Dict]:
        """Получение информации о сборке"""
        try:
            logger.info(f"🔍 ПОИСК СБОРКИ: '{assembly_code}'")
            
            if not assembly_code:
                return None
            
            # Прямой поиск
            assemblies = await Database.fetch_all('''
                SELECT ac.*, pp.name as product_full_name, pp.unit_weight, pp.secondary_packing
                FROM assembly_codes ac
                LEFT JOIN product_properties pp ON ac.product_code = pp.product_code
                WHERE ac.assembly_code = ?
                ORDER BY ac.id
            ''', (assembly_code,))
            
            if not assemblies:
                logger.warning(f"❌ Сборка '{assembly_code}' не найдена")
                return None
            
            logger.info(f"✅ Найдено сборок: {len(assemblies)}")
            
            assembly_info = {
                'assembly_code': str(assemblies[0][1]),
                'products': [],
                'total_quantity': 0,
                'total_weight': 0.0
            }
            
            for assembly in assemblies:
                # ПРЕОБРАЗУЕМ В ЧИСЛА
                quantity = 0
                try:
                    quantity = int(assembly[4]) if assembly[4] is not None else 0
                except (ValueError, TypeError):
                    quantity = 0
                
                unit_weight = 0.0
                try:
                    unit_weight = float(assembly[7]) if assembly[7] is not None else 0.0
                except (ValueError, TypeError):
                    unit_weight = 0.0
                
                product_info = {
                    'product_code': assembly[2],
                    'product_name': assembly[3],
                    'quantity': quantity,
                    'quantity_in_package': int(assembly[5]) if assembly[5] is not None else 1,
                    'unit_weight': unit_weight,
                    'secondary_packing': assembly[8]
                }
                
                assembly_info['products'].append(product_info)
                assembly_info['total_quantity'] += quantity
                assembly_info['total_weight'] += quantity * unit_weight
            
            return assembly_info
            
        except Exception as e:
            logger.error(f"❌ Ошибка поиска сборки '{assembly_code}': {e}", exc_info=True)
            return None

    @staticmethod
    async def get_database_stats() -> Dict:
        """Получение статистики базы данных"""
        try:
            product_count = await Database.fetch_one("SELECT COUNT(*) FROM product_properties")
            assembly_count = await Database.fetch_one("SELECT COUNT(*) FROM assembly_codes")
            last_update = await Database.fetch_one(
                "SELECT updated_at FROM product_properties ORDER BY updated_at DESC LIMIT 1"
            )
            last_file = await Database.fetch_one(
                "SELECT file_name, processed_at FROM specs_history ORDER BY processed_at DESC LIMIT 1"
            )
            
            return {
                'product_count': product_count[0] if product_count else 0,
                'assembly_count': assembly_count[0] if assembly_count else 0,
                'last_update': last_update[0] if last_update else None,
                'last_file': {
                    'name': last_file[0] if last_file else None,
                    'date': last_file[1] if last_file else None
                }
            }
        except Exception as e:
            logger.error(f"Ошибка получения статистики БД: {e}")
            return {}

    @staticmethod
    def parse_assembly_code(scanned_code: str) -> Optional[str]:
        """Парсинг кода сборки из сканированного значения"""
        try:
            # Логируем исходный код
            logger.info(f"ПАРСИНГ НАЧАЛО: '{scanned_code}'")
            
            # Убираем все кроме цифр
            digits = ''.join(c for c in scanned_code if c.isdigit())
            
            if not digits:
                logger.warning(f"Нет цифр в коде: '{scanned_code}'")
                return None
            
            logger.info(f"После очистки цифр: '{digits}' (длина: {len(digits)})")
            
            # Если 8 цифр или меньше - возвращаем как есть
            if len(digits) <= 8:
                result = digits
                logger.info(f"Код <= 8 цифр, возвращаем: '{result}'")
                return result
            
            # Если больше 8 цифр, пробуем стандартные форматы
            
            # Формат 1: XX12345678X (11 цифр)
            if len(digits) == 11:
                result = digits[2:10]  # позиции 2-9
                logger.info(f"Формат 11 цифр, извлечено: '{result}'")
                return result
            
            # Формат 2: X12345678X (10 цифр)  
            if len(digits) == 10:
                result = digits[1:9]  # позиции 1-8
                logger.info(f"Формат 10 цифр, извлечено: '{result}'")
                return result
            
            # Формат 3: любые другие - пробуем найти 8 цифр подряд
            for i in range(len(digits) - 7):
                candidate = digits[i:i+8]
                # Проверяем что это разумный код (не начинается с многих нулей)
                if candidate.lstrip('0'):
                    logger.info(f"Найден 8-значный код в позиции {i}: '{candidate}'")
                    return candidate
            
            # Если не нашли 8 цифр подряд, берем первые 8
            result = digits[:8]
            logger.info(f"Взяты первые 8 цифр: '{result}'")
            return result
            
        except Exception as e:
            logger.error(f"ОШИБКА ПАРСИНГА кода '{scanned_code}': {e}")
            return None    @staticmethod    async def recalculate_marker_operations(product_code: str) -> bool:        """Перерасчет операций маркировщиков при изменении характеристик товара"""        try:            logger.info(f"🔁 Перерасчет операций для товара {product_code}")                        # Получаем обновленные характеристики товара            product = await ProductManager.get_product_by_code(product_code)            if not product:                logger.error(f"Товар {product_code} не найден")                return False                        # Получаем все операции с этим товаром            operations = await Database.fetch_all('''                SELECT id, product_quantity, product_name, assembly_code                FROM marker_operations                 WHERE product_code = ?            ''', (product_code,))                        if not operations:                logger.info(f"Нет операций для товара {product_code}")                return True                        updated_count = 0                        for op_id, old_quantity, old_name, assembly_code in operations:                try:                    # Рассчитываем новое количество стикеров                    coefficient = float(product.get('coefficient', 1.0))                    new_stickers_count = int(old_quantity * coefficient)                                        # Рассчитываем стикеры для маркировщика                    # Нужно получить количество в упаковке из assembly_codes                    assembly_info = await Database.fetch_one('''                        SELECT quantity_in_package                         FROM assembly_codes                         WHERE assembly_code = ? AND product_code = ?                    ''', (assembly_code, product_code))                                        quantity_in_package = 1                    if assembly_info and assembly_info[0]:                        quantity_in_package = assembly_info[0]                                        new_marker_stickers_count = int(old_quantity / quantity_in_package) if quantity_in_package > 0 else old_quantity                                        # Обновляем операцию                    await Database.execute('''                        UPDATE marker_operations                         SET stickers_count = ?,                            marker_stickers_count = ?,                            product_name = ?,                            has_alcohol = ?,                            has_ukz = ?,                            only_ukz = ?                        WHERE id = ?                    ''', (                        new_stickers_count,                        new_marker_stickers_count,                        product['name'],                        product['alcohol'],                        bool(product['ukz']),                        product['only_ukz'],                        op_id                    ))                                        updated_count += 1                                        if updated_count % 10 == 0:                        logger.info(f"Обновлено операций: {updated_count}")                                        except Exception as op_error:                    logger.error(f"Ошибка обновления операции {op_id}: {op_error}")                    continue                        logger.info(f"✅ Перерасчет завершен: обновлено {updated_count} операций для товара {product_code}")            return True                    except Exception as e:            logger.error(f"❌ Ошибка перерасчета операций для {product_code}: {e}")            return False            from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

async def generate_excel_report(start_date: date, end_date: date, organization: str = None, recipient: str = None) -> Tuple[str, Optional[bool]]:    """    Создает Excel-файл с данными.    Если organization = 'Евроторг', использует таблицу salary_calculations с расчетами зарплаты.    """    try:        # 1. Определяем какую таблицу использовать        if organization == "Евроторг":            # Используем таблицу зарплаты с полными расчетами            query = '''                SELECT calculation_date, user_full_name, product_code, product_name,                       product_quantity, price_per_unit, product_payment,                       marker_stickers_count, marker_stickers_payment, total_payment,                       assembly_code                FROM salary_calculations                WHERE DATE(calculation_date) >= ? AND DATE(calculation_date) <= ?                ORDER BY calculation_date DESC            '''            params = [start_date.isoformat(), end_date.isoformat()]                        headers = ["Дата расчета", "ФИО сотрудника", "Код товара",                       "Наименование товара", "Количество", "Расценка (руб/шт)",                       "Оплата за товар (руб)", "Стикеров маркировщика",                       "Оплата за стикеры (руб)", "ВСЕГО к оплате (руб)", "Код сборки"]        else:            # Используем обычную таблицу операций (для всех организаций)            query = '''                SELECT mo.operation_date, mo.user_full_name, mo.user_organization,                       mo.product_code, mo.product_name, mo.product_quantity,                       mo.stickers_count, mo.marker_stickers_count, mo.assembly_code                FROM marker_operations mo                WHERE DATE(mo.operation_date) >= ? AND DATE(mo.operation_date) <= ?            '''            params = [start_date.isoformat(), end_date.isoformat()]                        if organization and organization != "Все":                query += " AND mo.user_organization = ?"                params.append(organization)                        query += " ORDER BY mo.operation_date DESC"            headers = ["Дата и время", "ФИО сотрудника", "Организация", "Код товара",                      "Наименование товара", "Количество", "Стикеры",                       "Стикеры (Марк.)", "Код сборки"]
        params = [start_date.isoformat(), end_date.isoformat()]

        if organization and organization != "Все":
            query += " AND mo.user_organization = ?"
            params.append(organization)

        query += " ORDER BY mo.operation_date DESC"
        operations = await Database.fetch_all(query, tuple(params))
        
        # 2. Создание книги Excel
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Отчет по операциям"

        # Стили для заголовков
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center")
        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                             top=Side(style='thin'), bottom=Side(style='thin'))

        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border

        # 4. Заполнение данными или сообщением об отсутствии данных
        if operations:
            for row_num, op in enumerate(operations, 2):
                op_date = parse_sqlite_datetime(op[0]).strftime('%d.%m.%Y %H:%M') if op[0] else 'N/A'
                ws.cell(row=row_num, column=1, value=op_date)
                ws.cell(row=row_num, column=2, value=op[1])
                ws.cell(row=row_num, column=3, value=op[2])
                ws.cell(row=row_num, column=4, value=op[3])
                ws.cell(row=row_num, column=5, value=op[4])
                ws.cell(row=row_num, column=6, value=op[5])
                ws.cell(row=row_num, column=7, value=op[6])
                ws.cell(row=row_num, column=8, value=op[7])
                ws.cell(row=row_num, column=9, value=op[8])

            # 5. Добавление строки итогов
            total_row = len(operations) + 3
            ws.cell(row=total_row, column=5, value="ВСЕГО:").font = Font(bold=True)
            ws.cell(row=total_row, column=6, value=sum(op[5] for op in operations)).font = Font(bold=True)
            ws.cell(row=total_row, column=7, value=sum(op[6] for op in operations)).font = Font(bold=True)
            ws.cell(row=total_row, column=8, value=sum(op[7] for op in operations)).font = Font(bold=True)
        else:
            # Если нет данных - сообщение в отчете
            ws.cell(row=3, column=1, value="Нет данных за указанный период").font = Font(bold=True, color="FF0000")
            ws.merge_cells('A3:I3')
            cell = ws.cell(row=3, column=1)
            cell.alignment = Alignment(horizontal="center")

        # 6. Настройка ширины столбцов
        column_widths = [20, 25, 15, 12, 40, 12, 12, 18, 15]
        for i, width in enumerate(column_widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width

        # 7. Сохранение файла
        os.makedirs('excel_reports', exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"excel_reports/report_{start_date.strftime('%Y%m%d')}_{end_date.strftime('%Y%m%d')}_{timestamp}.xlsx"
        wb.save(filename)
        
        logger.info(f"✅ Отчет создан: {filename}")
        
        # 8. Если указан получатель - отправляем на почту
        if recipient:
            logger.info(f"📧 Отправка отчета на почту: {recipient}")
            success = await send_email_with_report(filename, recipient)
            return filename, success
        else:
            return filename, None
        
    except Exception as e:
        logger.error(f"❌ Ошибка создания отчета: {e}")
        raise
async def get_grouped_employee_stats(start_date: date, end_date: date, organization: str = None):    """Получение сгруппированной статистики по сотрудникам"""    try:        query = '''            SELECT                 DATE(operation_date) as stat_date,                user_full_name,                user_organization,                SUM(product_quantity) as total_products,                SUM(stickers_count) as total_stickers_count,                SUM(marker_stickers_count) as total_marker_stickers,                SUM(CASE WHEN has_alcohol = 1 THEN stickers_count ELSE 0 END) as alcohol_stickers_raw,                SUM(CASE WHEN has_ukz = 1 AND only_ukz = 0 THEN stickers_count ELSE 0 END) as ukz_stickers_raw,                SUM(CASE WHEN only_ukz = 1 THEN stickers_count ELSE 0 END) as only_ukz_stickers_raw            FROM marker_operations            WHERE DATE(operation_date) >= ? AND DATE(operation_date) <= ?        '''        params = [start_date.isoformat(), end_date.isoformat()]                if organization and organization != "Все":            query += " AND user_organization = ?"            params.append(organization)                query += '''            GROUP BY DATE(operation_date), user_full_name, user_organization            ORDER BY stat_date DESC, user_organization, user_full_name        '''                raw_data = await Database.fetch_all(query, tuple(params))                grouped_stats = []        for row in raw_data:            stat_date, user_name, user_org, total_products, stickers_count, marker_stickers, alcohol_raw, ukz_raw, only_ukz_raw = row                        # Преобразуем None в 0            total_products = total_products or 0            stickers_count = stickers_count or 0            marker_stickers = marker_stickers or 0            alcohol_raw = alcohol_raw or 0            ukz_raw = ukz_raw or 0            only_ukz_raw = only_ukz_raw or 0                        total_stickers = stickers_count + marker_stickers                        if user_org in ["Евроторг", "Алгоритм"]:                # Для Евроторг и Алгоритм все стикеры обычные                regular = total_stickers                alcohol = 0                ukz = 0                            elif user_org in ["Неоальянс", "Паритет СВ"]:                # Для Неоальянс и Паритет СВ сложный расчет                if only_ukz_raw > 0:                    # Только УКЗ                    ukz = only_ukz_raw                    regular = marker_stickers                    alcohol = 0                elif ukz_raw > 0:                    # УКЗ товар (делим пополам)                    ukz = ukz_raw / 2                    regular = (ukz_raw / 2) + marker_stickers                    alcohol = 0                elif alcohol_raw > 0:                    # Алкоголь                    alcohol = alcohol_raw                    regular = marker_stickers                    ukz = 0                else:                    # Обычный товар                    regular = total_stickers                    alcohol = 0                    ukz = 0            else:                # Для других организаций (если появятся)                regular = total_stickers                alcohol = 0                ukz = 0                        grouped_stats.append({                'stat_date': stat_date,                'user_name': user_name,                'organization': user_org,                'total_products': total_products,                'total_stickers': total_stickers,                'regular_stickers': regular,                'alcohol_stickers': alcohol,                'ukz_stickers': ukz            })                return grouped_stats            except Exception as e:        logger.error(f"❌ Ошибка получения статистики по сотрудникам: {e}")        return []async def generate_employee_excel_report(start_date: date, end_date: date, organization: str = None):    """Генерация Excel-отчета по сотрудникам"""    try:        # Получаем сгруппированные данные        stats = await get_grouped_employee_stats(start_date, end_date, organization)                if not stats:            raise ValueError("Нет данных за указанный период")                # Создаем Excel файл        wb = openpyxl.Workbook()        ws = wb.active        ws.title = "Отчет по сотрудникам"                # Стили        header_font = Font(bold=True, color="FFFFFF")        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")        header_alignment = Alignment(horizontal="center", vertical="center")                # Заголовки        headers = ["Дата", "ФИО сотрудника", "Организация", "Кол-во товара",                   "Всего стикеров", "Обычные стикеры", "Алкогольные стикеры", "УКЗ стикеры"]                for col_num, header in enumerate(headers, 1):            cell = ws.cell(row=1, column=col_num, value=header)            cell.font = header_font            cell.fill = header_fill            cell.alignment = header_alignment                # Данные        for row_num, stat in enumerate(stats, 2):            ws.cell(row=row_num, column=1, value=stat['stat_date'])            ws.cell(row=row_num, column=2, value=stat['user_name'])            ws.cell(row=row_num, column=3, value=stat['organization'])            ws.cell(row=row_num, column=4, value=stat['total_products'])            ws.cell(row=row_num, column=5, value=stat['total_stickers'])            ws.cell(row=row_num, column=6, value=stat['regular_stickers'])            ws.cell(row=row_num, column=7, value=stat['alcohol_stickers'])            ws.cell(row=row_num, column=8, value=stat['ukz_stickers'])                # Итоговая строка        total_row = len(stats) + 3        ws.cell(row=total_row, column=1, value="ИТОГО:").font = Font(bold=True)        ws.cell(row=total_row, column=4, value=sum(s['total_products'] for s in stats)).font = Font(bold=True)        ws.cell(row=total_row, column=5, value=sum(s['total_stickers'] for s in stats)).font = Font(bold=True)        ws.cell(row=total_row, column=6, value=sum(s['regular_stickers'] for s in stats)).font = Font(bold=True)        ws.cell(row=total_row, column=7, value=sum(s['alcohol_stickers'] for s in stats)).font = Font(bold=True)        ws.cell(row=total_row, column=8, value=sum(s['ukz_stickers'] for s in stats)).font = Font(bold=True)                # Автонастройка ширины колонок        column_widths = [12, 25, 15, 12, 12, 12, 12, 12]        for i, width in enumerate(column_widths, 1):            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width                # Сохранение файла        os.makedirs('employee_reports', exist_ok=True)        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")        filename = f"employee_reports/employees_{start_date.strftime('%Y%m%d')}_{end_date.strftime('%Y%m%d')}_{timestamp}.xlsx"                wb.save(filename)        logger.info(f"✅ Отчет по сотрудникам создан: {filename}")        return filename            except Exception as e:        logger.error(f"❌ Ошибка создания отчета по сотрудникам: {e}", exc_info=True)        raise
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

async def send_email_with_report(filepath: str, recipient: str) -> bool:    """Отправляет отчет по email"""    try:        logger.info(f"📧 НАЧАЛО отправки отчета: {filepath} на {recipient}")                # Проверяем существует ли файл        if not os.path.exists(filepath):            logger.error(f"❌ Файл не найден: {filepath}")            logger.error(f"❌ Текущая директория: {os.getcwd()}")            logger.error(f"❌ Файлы в uch_reports: {os.listdir('uch_reports')}")            return False                    email_settings = config.get("email_settings", EMAIL_SETTINGS)        sender_email = email_settings.get("email")        sender_password = email_settings.get("password")                if not sender_email or not sender_password:            logger.error("❌ Не указаны настройки почты в config.json")            return False                # Получаем имя файла        filename = os.path.basename(filepath)                # Определяем тип отчета        if "uch1" in filename.lower():            report_type = "Участок 1"        elif "uch2" in filename.lower():            report_type = "Участок 2"        elif "summary" in filename.lower():            report_type = "Сводный"        else:            report_type = "Отчет"                # Создаем письмо        msg = MIMEMultipart()        msg['From'] = sender_email        msg['To'] = recipient        msg['Subject'] = f"Отчет маркировки {report_type} от {datetime.now().strftime('%d.%m.%Y')}"                # Текст письма        body = f"""        <html>          <body>            <p>Добрый день!</p>            <p>Во вложении к этому письму находится детальный отчет по маркировке.</p>            <p><strong>Тип отчета:</strong> {report_type}</p>            <p><strong>Дата формирования:</strong> {datetime.now().strftime('%d.%m.%Y %H:%M')}</p>            <br>            <p><em>Это письмо сгенерировано автоматически системой учета маркировки.</em></p>            <p><em>Пожалуйста, не отвечайте на это письмо.</em></p>          </body>        </html>        """        msg.attach(MIMEText(body, 'html'))                # Прикрепление файла        logger.info(f"📧 Прикрепляю файл: {filename}")        with open(filepath, "rb") as attachment:            part = MIMEBase("application", "octet-stream")            part.set_payload(attachment.read())                encoders.encode_base64(part)                # Устанавливаем заголовки        part.add_header(            "Content-Disposition",            f"attachment; filename={filename}",        )        part.add_header(            "Content-Type",            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"        )                msg.attach(part)                # Отправка через SMTP        try:            # Способ 1: SMTP_SSL с портом 465            logger.info("📧 Пробую SMTP_SSL порт 465...")            with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30) as server:                logger.info("📧 Подключение успешно, авторизуюсь...")                server.login(sender_email, sender_password)                logger.info("📧 Авторизация успешна, отправляю письмо...")                server.send_message(msg)                logger.info(f"✅ Письмо успешно отправлено на {recipient}")                return True                        except Exception as e1:            logger.warning(f"⚠️ Способ 1 не сработал: {e1}")                        # Способ 2: STARTTLS с портом 587            logger.info("📧 Пробую STARTTLS порт 587...")            try:                with smtplib.SMTP("smtp.gmail.com", 587, timeout=30) as server:                    logger.info("📧 Подключение успешно, начинаю TLS...")                    server.starttls()                    logger.info("📧 TLS успешно, авторизуюсь...")                    server.login(sender_email, sender_password)                    logger.info("📧 Авторизация успешна, отправляю письмо...")                    server.send_message(msg)                    logger.info(f"✅ Письмо успешно отправлено на {recipient}")                    return True            except Exception as e2:                logger.error(f"❌ Способ 2 не сработал: {e2}")                return False            except Exception as e:        logger.error(f"❌ Критическая ошибка в send_email_with_report: {e}", exc_info=True)        return False

async def generate_marker_html_report(telegram_id: int, start_date: date, end_date: date) -> str:
    """
    Генерирует HTML-отчет по операциям маркировщика за период.
    Возвращает путь к созданному файлу.
    """
    try:
        # 1. Получаем пользователя
        user = await UserManager.get_user(telegram_id)
        if not user:
            raise ValueError("Пользователь не найден")
        
        # 2. Получаем данные операций за период
        operations = await Database.fetch_all('''
            SELECT operation_date, product_code, product_name, product_quantity,
                   stickers_count, marker_stickers_count, assembly_code
            FROM marker_operations
            WHERE telegram_id = ? 
              AND DATE(operation_date) >= ? 
              AND DATE(operation_date) <= ?
            ORDER BY operation_date DESC
        ''', (telegram_id, start_date.isoformat(), end_date.isoformat()))
        
        if not operations:
            raise ValueError("Нет операций за указанный период")
        
        # 3. Рассчет итогов
        total_operations = len(operations)
        total_quantity = sum(op[3] for op in operations)  # product_quantity
        total_stickers = sum(op[4] for op in operations)  # stickers_count
        total_marker_stickers = sum(op[5] for op in operations)  # marker_stickers_count
        
        # 4. Создание HTML-структуры
        user_name = f"{user['last_name']} {user['first_name']} {user['middle_name']}"
        
        html_content = f"""
        <!DOCTYPE html>
        <html>
        <head>
            <meta charset="UTF-8">
            <title>Отчет маркировщика</title>
            <style>
                body {{ font-family: Arial, sans-serif; margin: 20px; }}
                h1, h2 {{ color: #333; }}
                .period {{ color: #666; margin-bottom: 30px; }}
                table {{ border-collapse: collapse; width: 100%; margin: 20px 0; font-size: 14px; }}
                th {{ background-color: #4CAF50; color: white; padding: 12px; text-align: left; }}
                td {{ border: 1px solid #ddd; padding: 10px; }}
                tr:nth-child(even) {{ background-color: #f9f9f9; }}
                .totals {{ background-color: #e8f5e9; padding: 15px; border-radius: 5px; margin-top: 30px; font-weight: bold; }}
                .footer {{ margin-top: 40px; font-size: 12px; color: #888; text-align: center; }}
            </style>
        </head>
        <body>
            <h1>📊 Детальный отчет по операциям</h1>
            <div class="period">
                <strong>Маркировщик:</strong> {user_name}<br>
                <strong>Организация:</strong> {user['organization']}<br>
                <strong>Период:</strong> {start_date.strftime('%d.%m.%Y')} - {end_date.strftime('%d.%m.%Y')}<br>
                <strong>Всего операций:</strong> {total_operations}
            </div>

            <table>
                <thead>
                    <tr>
                        <th>Дата и время</th>
                        <th>Код товара</th>
                        <th>Наименование</th>
                        <th>Кол-во (шт)</th>
                        <th>Стикеры</th>
                        <th>Стикеры (Марк.)</th>
                        <th>Код сборки</th>
                    </tr>
                </thead>
                <tbody>
        """
        
        # 5. Заполнение таблицы данными
        for op in operations:
            op_date = parse_sqlite_datetime(op[0]).strftime('%d.%m.%Y %H:%M') if op[0] else 'N/A'
            product_name = op[2][:50] + '...' if len(op[2]) > 50 else op[2]
            
            html_content += f"""
                    <tr>
                        <td>{op_date}</td>
                        <td>{op[1]}</td>
                        <td>{product_name}</td>
                        <td style="text-align: right;">{op[3]:,}</td>
                        <td style="text-align: right;">{op[4]:,}</td>
                        <td style="text-align: right;">{op[5]:,}</td>
                        <td>{op[6]}</td>
                    </tr>
            """
        
        # 6. Добавление блока с итогами
        html_content += f"""
                </tbody>
            </table>

            <div class="totals">
                <h3>📈 ИТОГО ЗА ПЕРИОД:</h3>
                <p>• Общее количество товаров: <strong>{total_quantity:,} шт.</strong></p>
                <p>• Всего стикеров: <strong>{total_stickers:,} шт.</strong></p>
                <p>• Всего стикеров для маркировщика: <strong>{total_marker_stickers:,} шт.</strong></p>
                <p>• Среднее количество за операцию: <strong>{total_quantity/total_operations:.1f} шт.</strong></p>
            </div>

            <div class="footer">
                Отчет сгенерирован автоматически {datetime.now().strftime('%d.%m.%Y %H:%M')}<br>
                Система маркировки продукции
            </div>
        </body>
        </html>
        """
        
        # 7. Сохранение файла
        os.makedirs('reports/markers', exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"reports/markers/report_{telegram_id}_{start_date}_{end_date}_{timestamp}.html"
        
        with open(filename, 'w', encoding='utf-8') as f:
            f.write(html_content)
        
        logger.info(f"✅ HTML отчет создан: {filename}")
        return filename
        
    except Exception as e:
        logger.error(f"❌ Ошибка генерации HTML отчета: {e}", exc_info=True)
        raise
# ==================== МЕНЕДЖЕР ПОЧТ ПОЛЬЗОВАТЕЛЕЙ ====================

class UserEmailManager:
    """Управление почтами пользователей"""
    
    @staticmethod
    async def save_user_email(telegram_id: int, email: str) -> bool:
        """Сохранение почты пользователя"""
        try:
            await Database.execute('''
                INSERT OR REPLACE INTO user_emails (telegram_id, email)
                VALUES (?, ?)
            ''', (telegram_id, email.lower().strip()))
            logger.info(f"✅ Почта сохранена для пользователя {telegram_id}: {email}")
            return True
        except Exception as e:
            logger.error(f"Ошибка сохранения почты: {e}")
            return False
    
    @staticmethod
    async def get_user_email(telegram_id: int) -> Optional[str]:
        """Получение почты пользователя"""
        try:
            result = await Database.fetch_one(
                "SELECT email FROM user_emails WHERE telegram_id = ?",
                (telegram_id,)
            )
            return result[0] if result else None
        except Exception as e:
            logger.error(f"Ошибка получения почты: {e}")
            return None
    
    @staticmethod
    async def delete_user_email(telegram_id: int) -> bool:
        """Удаление почты пользователя"""
        try:
            await Database.execute(
                "DELETE FROM user_emails WHERE telegram_id = ?",
                (telegram_id,)
            )
            return True
        except Exception as e:
            logger.error(f"Ошибка удаления почты: {e}")
            return False

# ==================== МЕНЕДЖЕР ОТЧЕТОВ CSV ====================

class CSVReportManager:
    """Управление CSV отчетами с участков"""
    
    @staticmethod    async def process_uch1_csv(filepath: str, filename: str) -> Dict:        """Обработка CSV файла участка 1 - ВСТАВЛЯЕТ ВСЕ ЗАПИСИ"""        try:            logger.info(f"📁 Начало обработки файла uch1: {filename}")                        # Проверяем хеш файла            file_hash = CSVReportManager.calculate_file_hash(filepath)            logger.info(f"📁 Хеш файла: {file_hash}")                        # Проверяем дубликат файла            existing = await Database.fetch_one(                "SELECT id FROM reports_history WHERE file_hash = ? AND section = 'uch1'",                (file_hash,)            )                        if existing:                logger.info(f"📁 Файл {filename} уже был обработан ранее (дубликат)")                return {"status": "skipped", "message": "Файл уже обработан", "rows_processed": 0}                        # ОЧИСТКА ТАБЛИЦЫ ПЕРЕД ЗАГРУЗКОЙ            logger.info("🧹 Очищаю таблицу uch1_reports...")            await Database.execute("DELETE FROM uch1_reports")            logger.info("✅ Таблица uch1_reports очищена")                        # Проверяем, что файл существует            if not os.path.exists(filepath):                logger.error(f"❌ Файл не найден: {filepath}")                return {"status": "error", "message": "Файл не найден", "rows_processed": 0}                        # Обработка файла            encoding = CSVProcessor.detect_encoding(filepath)            delimiter = CSVProcessor.detect_delimiter(filepath)                        logger.info(f"📄 Чтение uch1 CSV: {filename}, кодировка: {encoding}, разделитель: {repr(delimiter)}")                        # Пробуем прочитать файл            try:                df = pd.read_csv(filepath,                                delimiter=delimiter,                                encoding=encoding,                                dtype=str,                               on_bad_lines='skip',                               engine='python')            except Exception as e:                logger.error(f"❌ Ошибка чтения CSV: {e}")                # Пробуем другие кодировки                for enc in ['utf-8', 'cp1251', 'windows-1251', 'latin1']:                    try:                        df = pd.read_csv(filepath,                                        delimiter=';',                                        encoding=enc,                                        dtype=str,                                       on_bad_lines='skip',                                       engine='python')                        encoding = enc                        delimiter = ';'                        logger.info(f"📄 Успешно прочитано с кодировкой {enc}, разделитель ';'")                        break                    except:                        continue                        logger.info(f"📊 uch1 CSV прочитано строк: {len(df)}")            logger.info(f"📋 uch1 CSV колонки: {list(df.columns)}")                        if df.empty:                logger.warning("❌ CSV файл пуст")                return {"status": "error", "message": "CSV файл пуст", "rows_processed": 0}                        # Удаляем полностью пустые строки            df = df.dropna(how='all')            logger.info(f"📊 Строк после удаления пустых: {len(df)}")                        # Преобразуем все значения в строки и очищаем их            for col in df.columns:                df[col] = df[col].astype(str).str.strip()                        # Нормализация колонок            column_mapping = {}            for col in df.columns:                if pd.isna(col):                    continue                                    col_str = str(col).strip().lower()                                # Код товара                if any(x in col_str for x in ['код', 'code', 'артикул', 'арт.', 'т.']):                    column_mapping[col] = 'product_code'                                # Наименование товара                elif any(x in col_str for x in ['наимен', 'name', 'товар', 'название', 'описание']):                    column_mapping[col] = 'product_name'                                # Количество                elif any(x in col_str for x in ['кол-во', 'количество', 'quantity', 'шт', 'штук', 'кол.', 'к-во']):                    column_mapping[col] = 'quantity'                                # Статус                elif any(x in col_str for x in ['состоян', 'status', 'статус']):                    column_mapping[col] = 'status'                                # Промо                elif 'промо' in col_str or 'promo' in col_str or 'акция' in col_str:                    column_mapping[col] = 'promo'                        if column_mapping:                logger.info(f"📋 Найдены соответствия колонок: {column_mapping}")                df = df.rename(columns=column_mapping)                # Удаляем возможные дубликаты колонок после переименования                df = df.loc[:, ~df.columns.duplicated()]            else:                logger.warning("❌ Не удалось определить колонки")                # Если колонок нет, создаем стандартные                if len(df.columns) >= 1:                    df = df.rename(columns={df.columns[0]: 'product_code'})                if len(df.columns) >= 2:                    df = df.rename(columns={df.columns[1]: 'product_name'})                if len(df.columns) >= 3:                    df = df.rename(columns={df.columns[2]: 'quantity'})                        logger.info(f"📋 uch1 CSV колонки после нормализации: {list(df.columns)}")                        rows_processed = 0            rows_skipped = 0            rows_duplicate_in_file = 0                        # Отслеживаем коды в текущем файле только для логирования            processed_codes_in_file = set()                        for idx, row in df.iterrows():                try:                    # Безопасно получаем значения                    product_code = None                    if 'product_code' in df.columns:                        val = row.get('product_code')                        if val is not None and pd.notna(val) and str(val).strip():                            product_code = str(val).strip()                                        product_name = None                    if 'product_name' in df.columns:                        val = row.get('product_name')                        if val is not None and pd.notna(val) and str(val).strip():                            product_name = str(val).strip()                                        # Если нет ни кода, ни названия - пропускаем строку                    if (not product_code or product_code == '') and (not product_name or product_name == ''):                        rows_skipped += 1                        continue                                        # Создаем значения по умолчанию                    if not product_code or product_code.lower() in ['null', 'nan', 'нет', 'отсутствует']:                        product_code = f"NO_CODE_{idx}"                                        if not product_name or product_name.lower() in ['null', 'nan', 'нет', 'отсутствует']:                        product_name = f"Товар без названия {idx}"                                        # Логируем дубликаты в файле                    if product_code in processed_codes_in_file:                        rows_duplicate_in_file += 1                        logger.warning(f"⚠️ Дубликат кода в файле uch1: {product_code} (строка {idx})")                                        processed_codes_in_file.add(product_code)                                        # Очищаем количество                    quantity = 0                    if 'quantity' in df.columns:                        qty_val = row.get('quantity')                        if qty_val is not None and pd.notna(qty_val):                            try:                                qty_str = str(qty_val).strip()                                qty_str = ''.join(c for c in qty_str if c.isdigit() or c in ',.')                                if qty_str:                                    qty_str = qty_str.replace(',', '.')                                    quantity = int(float(qty_str))                            except:                                quantity = 0                                        # Статус                    status = "Не указан"                    if 'status' in df.columns:                        status_val = row.get('status')                        if status_val is not None and pd.notna(status_val):                            status_str = str(status_val).strip()                            if status_str:                                status = status_str                                        # Промо                    promo = ""                    if 'promo' in df.columns:                        promo_val = row.get('promo')                        if promo_val is not None and pd.notna(promo_val):                            promo_str = str(promo_val).strip()                            if promo_str:                                promo = promo_str                                        # ВСТАВКА БЕЗ ПРОВЕРКИ ДУБЛИКАТОВ В БД                    await Database.execute('''                        INSERT INTO uch1_reports                         (product_code, product_name, quantity, status, promo)                        VALUES (?, ?, ?, ?, ?)                    ''', (product_code, product_name, quantity, status, promo))                                        rows_processed += 1                                        if rows_processed % 10 == 0:                        logger.info(f"📊 uch1 обработано записей: {rows_processed}")                                    except Exception as row_error:                    logger.error(f"❌ Ошибка обработки строки {idx} в uch1: {row_error}")                    rows_skipped += 1                    continue                        # Проверяем результат в БД            count_after = await Database.fetch_one("SELECT COUNT(*) FROM uch1_reports")            logger.info(f"✅ Проверка: записей в uch1_reports после обработки: {count_after[0]}")                        # Сохраняем историю обработки            await Database.execute('''                INSERT INTO reports_history                 (section, file_name, file_hash, rows_processed)                VALUES (?, ?, ?, ?)            ''', ('uch1', filename, file_hash, rows_processed))                        logger.info(f"✅ uch1 CSV обработан:")            logger.info(f"  • Всего строк в файле: {len(df)}")            logger.info(f"  • Успешно вставлено: {rows_processed}")            logger.info(f"  • Пропущено (пустые): {rows_skipped}")            logger.info(f"  • Дубликатов в файле: {rows_duplicate_in_file}")                        return {                "status": "success",                "message": f"Обработано {rows_processed} записей, пропущено {rows_skipped}",                "rows_processed": rows_processed,                "rows_skipped": rows_skipped            }                    except Exception as e:            logger.error(f"❌ Критическая ошибка обработки uch1 CSV: {e}", exc_info=True)            return {"status": "error", "message": str(e)}                @staticmethod    async def process_uch2_csv(filepath: str, filename: str) -> Dict:        """Обработка CSV файла участка 2 - ВСТАВЛЯЕТ ВСЕ ЗАПИСИ"""        try:            logger.info(f"📁 Начало обработки файла uch2: {filename}")                        # Проверяем хеш файла            file_hash = CSVReportManager.calculate_file_hash(filepath)            logger.info(f"📁 Хеш файла: {file_hash}")                        # Проверяем дубликат файла            existing = await Database.fetch_one(                "SELECT id FROM reports_history WHERE file_hash = ? AND section = 'uch2'",                (file_hash,)            )                        if existing:                logger.info(f"📁 Файл {filename} уже был обработан ранее (дубликат)")                return {"status": "skipped", "message": "Файл уже обработан", "rows_processed": 0}                        # ОЧИСТКА ТАБЛИЦЫ ПЕРЕД ЗАГРУЗКОЙ            logger.info("🧹 Очищаю таблицу uch2_reports...")            await Database.execute("DELETE FROM uch2_reports")            logger.info("✅ Таблица uch2_reports очищена")                        # Проверяем, что файл существует            if not os.path.exists(filepath):                logger.error(f"❌ Файл не найден: {filepath}")                return {"status": "error", "message": "Файл не найден", "rows_processed": 0}                        # Обработка файла            encoding = CSVProcessor.detect_encoding(filepath)            delimiter = CSVProcessor.detect_delimiter(filepath)                        logger.info(f"📄 Чтение uch2 CSV: {filename}, кодировка: {encoding}, разделитель: {repr(delimiter)}")                        # Пробуем прочитать файл            try:                df = pd.read_csv(filepath,                                delimiter=delimiter,                                encoding=encoding,                                dtype=str,                               on_bad_lines='skip',                               engine='python')            except Exception as e:                logger.error(f"❌ Ошибка чтения CSV: {e}")                # Пробуем другие кодировки                for enc in ['utf-8', 'cp1251', 'windows-1251', 'latin1']:                    try:                        df = pd.read_csv(filepath,                                        delimiter=';',                                        encoding=enc,                                        dtype=str,                                       on_bad_lines='skip',                                       engine='python')                        encoding = enc                        delimiter = ';'                        logger.info(f"📄 Успешно прочитано с кодировкой {enc}, разделитель ';'")                        break                    except:                        continue                        logger.info(f"📊 uch2 CSV прочитано строк: {len(df)}")            logger.info(f"📋 uch2 CSV колонки: {list(df.columns)}")                        if df.empty:                logger.warning("❌ CSV файл пуст")                return {"status": "error", "message": "CSV файл пуст", "rows_processed": 0}                        # Удаляем полностью пустые строки            df = df.dropna(how='all')            logger.info(f"📊 Строк после удаления пустых: {len(df)}")                        # Преобразуем все значения в строки и очищаем их            for col in df.columns:                df[col] = df[col].astype(str).str.strip()                        # Нормализация колонок            column_mapping = {}            for col in df.columns:                if pd.isna(col):                    continue                                    col_str = str(col).strip().lower()                                # Код товара                if any(x in col_str for x in ['код', 'code', 'артикул', 'арт.', 'т.']):                    column_mapping[col] = 'product_code'                                # Наименование товара                elif any(x in col_str for x in ['наимен', 'name', 'товар', 'название', 'описание']):                    column_mapping[col] = 'product_name'                                # Количество                elif any(x in col_str for x in ['кол-во', 'количество', 'quantity', 'шт', 'штук', 'кол.', 'к-во']):                    column_mapping[col] = 'quantity'                                # Статус                elif any(x in col_str for x in ['состоян', 'status', 'статус']):                    column_mapping[col] = 'status'                                # Промо                elif 'промо' in col_str or 'promo' in col_str or 'акция' in col_str:                    column_mapping[col] = 'promo'                        if column_mapping:                logger.info(f"📋 Найдены соответствия колонок: {column_mapping}")                df = df.rename(columns=column_mapping)                df = df.loc[:, ~df.columns.duplicated()]            else:                logger.warning("❌ Не удалось определить колонки")                if len(df.columns) >= 1:                    df = df.rename(columns={df.columns[0]: 'product_code'})                if len(df.columns) >= 2:                    df = df.rename(columns={df.columns[1]: 'product_name'})                if len(df.columns) >= 3:                    df = df.rename(columns={df.columns[2]: 'quantity'})                        logger.info(f"📋 uch2 CSV колонки после нормализации: {list(df.columns)}")                        rows_processed = 0            rows_skipped = 0            rows_duplicate_in_file = 0                        processed_codes_in_file = set()                        for idx, row in df.iterrows():                try:                    # Безопасно получаем значения                    product_code = None                    if 'product_code' in df.columns:                        val = row.get('product_code')                        if val is not None and pd.notna(val) and str(val).strip():                            product_code = str(val).strip()                                        product_name = None                    if 'product_name' in df.columns:                        val = row.get('product_name')                        if val is not None and pd.notna(val) and str(val).strip():                            product_name = str(val).strip()                                        # Если нет ни кода, ни названия - пропускаем строку                    if (not product_code or product_code == '') and (not product_name or product_name == ''):                        rows_skipped += 1                        continue                                        # Создаем значения по умолчанию                    if not product_code or product_code.lower() in ['null', 'nan', 'нет', 'отсутствует']:                        product_code = f"NO_CODE_{idx}"                                        if not product_name or product_name.lower() in ['null', 'nan', 'нет', 'отсутствует']:                        product_name = f"Товар без названия {idx}"                                        # Логируем дубликаты в файле                    if product_code in processed_codes_in_file:                        rows_duplicate_in_file += 1                        logger.warning(f"⚠️ Дубликат кода в файле uch2: {product_code} (строка {idx})")                                        processed_codes_in_file.add(product_code)                                        # Очищаем количество                    quantity = 0                    if 'quantity' in df.columns:                        qty_val = row.get('quantity')                        if qty_val is not None and pd.notna(qty_val):                            try:                                qty_str = str(qty_val).strip()                                qty_str = ''.join(c for c in qty_str if c.isdigit() or c in ',.')                                if qty_str:                                    qty_str = qty_str.replace(',', '.')                                    quantity = int(float(qty_str))                            except:                                quantity = 0                                        # Статус                    status = "Не указан"                    if 'status' in df.columns:                        status_val = row.get('status')                        if status_val is not None and pd.notna(status_val):                            status_str = str(status_val).strip()                            if status_str:                                status = status_str                                        # Промо                    promo = ""                    if 'promo' in df.columns:                        promo_val = row.get('promo')                        if promo_val is not None and pd.notna(promo_val):                            promo_str = str(promo_val).strip()                            if promo_str:                                promo = promo_str                                        # ВСТАВКА БЕЗ ПРОВЕРКИ ДУБЛИКАТОВ В БД                    await Database.execute('''                        INSERT INTO uch2_reports                         (product_code, product_name, quantity, status, promo)                        VALUES (?, ?, ?, ?, ?)                    ''', (product_code, product_name, quantity, status, promo))                                        rows_processed += 1                                        if rows_processed % 10 == 0:                        logger.info(f"📊 uch2 обработано записей: {rows_processed}")                                    except Exception as row_error:                    logger.error(f"❌ Ошибка обработки строки {idx} в uch2: {row_error}")                    rows_skipped += 1                    continue                        # Проверяем результат в БД            count_after = await Database.fetch_one("SELECT COUNT(*) FROM uch2_reports")            logger.info(f"✅ Проверка: записей в uch2_reports после обработки: {count_after[0]}")                        # Сохраняем историю обработки            await Database.execute('''                INSERT INTO reports_history                 (section, file_name, file_hash, rows_processed)                VALUES (?, ?, ?, ?)            ''', ('uch2', filename, file_hash, rows_processed))                        logger.info(f"✅ uch2 CSV обработан:")            logger.info(f"  • Всего строк в файле: {len(df)}")            logger.info(f"  • Успешно вставлено: {rows_processed}")            logger.info(f"  • Пропущено (пустые): {rows_skipped}")            logger.info(f"  • Дубликатов в файле: {rows_duplicate_in_file}")                        return {                "status": "success",                "message": f"Обработано {rows_processed} записей, пропущено {rows_skipped}",                "rows_processed": rows_processed,                "rows_skipped": rows_skipped            }                    except Exception as e:            logger.error(f"❌ Критическая ошибка обработки uch2 CSV: {e}", exc_info=True)            return {"status": "error", "message": str(e)}            
    @staticmethod
    def calculate_file_hash(filepath: str) -> str:
        """Вычисление хеша файла"""
        hash_md5 = hashlib.md5()
        with open(filepath, "rb") as f:
            for chunk in iter(lambda: f.read(4096), b""):
                hash_md5.update(chunk)
        return hash_md5.hexdigest()
    
    @staticmethod    async def get_uch1_stats() -> Dict:        """Получение статистики по участку 1"""        try:            # Получаем основную статистику            result = await Database.fetch_one('''                SELECT                     COUNT(*) as total_positions,                    SUM(quantity) as total_quantity,                    MAX(received_date) as last_update                FROM uch1_reports                WHERE status != 'Завершено'                   AND status IS NOT NULL                  AND product_name IS NOT NULL                   AND product_name != ''            ''')                        # Получаем статистику по промо товарам            promo_stats = await Database.fetch_one('''                SELECT                     COUNT(*) as promo_positions,                    SUM(quantity) as promo_quantity                FROM uch1_reports                WHERE status != 'Завершено'                   AND status IS NOT NULL                  AND product_name IS NOT NULL                   AND product_name != ''                  AND (promo IS NOT NULL AND promo != '' AND promo NOT IN ('нет', 'nan', 'нету', 'отсутствует', '-', '0'))            ''')                        if result:                stats = {                    'total_positions': result[0] or 0,                    'total_quantity': result[1] or 0,                    'last_update': result[2]                }                                if promo_stats:                    stats['promo_positions'] = promo_stats[0] or 0                    stats['promo_quantity'] = promo_stats[1] or 0                else:                    stats['promo_positions'] = 0                    stats['promo_quantity'] = 0                                return stats            return {}        except Exception as e:            logger.error(f"Ошибка получения статистики уч.1: {e}")            return {}
    
    @staticmethod    async def get_uch2_stats() -> Dict:        """Получение статистики по участку 2"""        try:            # Получаем основную статистику            result = await Database.fetch_one('''                SELECT                     COUNT(*) as total_positions,                    SUM(quantity) as total_quantity,                    MAX(received_date) as last_update                FROM uch2_reports                WHERE status != 'Завершено'                   AND status IS NOT NULL                  AND product_name IS NOT NULL                   AND product_name != ''            ''')                        # Получаем статистику по промо товарам            promo_stats = await Database.fetch_one('''                SELECT                     COUNT(*) as promo_positions,                    SUM(quantity) as promo_quantity                FROM uch2_reports                WHERE status != 'Завершено'                   AND status IS NOT NULL                  AND product_name IS NOT NULL                   AND product_name != ''                  AND (promo IS NOT NULL AND promo != '' AND promo NOT IN ('нет', 'nan', 'нету', 'отсутствует', '-', '0'))            ''')                        if result:                stats = {                    'total_positions': result[0] or 0,                    'total_quantity': result[1] or 0,                    'last_update': result[2]                }                                if promo_stats:                    stats['promo_positions'] = promo_stats[0] or 0                    stats['promo_quantity'] = promo_stats[1] or 0                else:                    stats['promo_positions'] = 0                    stats['promo_quantity'] = 0                                return stats            return {}        except Exception as e:            logger.error(f"Ошибка получения статистики уч.2: {e}")            return {}
    
    @staticmethod    async def get_total_stats() -> Dict:        """Получение сводной статистики"""        try:            uch1_stats = await CSVReportManager.get_uch1_stats()            uch2_stats = await CSVReportManager.get_uch2_stats()                        total_positions = (uch1_stats.get('total_positions', 0) +                               uch2_stats.get('total_positions', 0))            total_quantity = (uch1_stats.get('total_quantity', 0) +                              uch2_stats.get('total_quantity', 0))            total_promo_positions = (uch1_stats.get('promo_positions', 0) +                                     uch2_stats.get('promo_positions', 0))            total_promo_quantity = (uch1_stats.get('promo_quantity', 0) +                                    uch2_stats.get('promo_quantity', 0))                        return {                'total_positions': total_positions,                'total_quantity': total_quantity,                'total_promo_positions': total_promo_positions,                'total_promo_quantity': total_promo_quantity,                'uch1': uch1_stats,                'uch2': uch2_stats            }        except Exception as e:            logger.error(f"Ошибка получения сводной статистики: {e}")            return {}
    
    @staticmethod    async def get_uch1_details() -> List[Dict]:        """Получение детализации по участку 1"""        try:            rows = await Database.fetch_all('''                SELECT product_code, product_name, quantity, status, promo                FROM uch1_reports                WHERE status != 'Завершено' AND status IS NOT NULL                ORDER BY product_name            ''')                        details = []            for row in rows:                details.append({                    'product_code': row[0],                    'product_name': row[1],                    'quantity': row[2] or 0,                    'status': row[3],                    'promo': row[4]  # Важно: возвращаем промо поле                })                        return details        except Exception as e:            logger.error(f"Ошибка получения детализации уч.1: {e}")            return []        @staticmethod    async def get_uch2_details() -> List[Dict]:        """Получение детализации по участку 2"""        try:            rows = await Database.fetch_all('''                SELECT product_code, product_name, quantity, status, promo                FROM uch2_reports                WHERE status != 'Завершено' AND status IS NOT NULL                ORDER BY product_name            ''')                        details = []            for row in rows:                details.append({                    'product_code': row[0],                    'product_name': row[1],                    'quantity': row[2] or 0,                    'status': row[3],                    'promo': row[4]  # Важно: возвращаем промо поле                })                        return details        except Exception as e:            logger.error(f"Ошибка получения детализации уч.2: {e}")            return []
    
    @staticmethod
    async def generate_uch1_excel_report(promo_only: bool = False, email: str = None):
        """Генерация Excel отчета для участка 1"""
        try:
            # Получаем данные
            details = await CSVReportManager.get_uch1_details(promo_only)
            
            if not details:
                raise ValueError("Нет данных для отчета участка 1")
            
            # Создаем Excel файл
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Участок 1" + (" (Промо)" if promo_only else "")
            
            # Заголовки
            headers = ["Код товара", "Наименование товара", "Количество", "Статус", "Промо"]
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=header)
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                cell.font = Font(color="FFFFFF", bold=True)
            
            # Данные
            for row, detail in enumerate(details, 2):
                ws.cell(row=row, column=1, value=detail['product_code'])
                ws.cell(row=row, column=2, value=detail['product_name'])
                ws.cell(row=row, column=3, value=detail['quantity'])
                ws.cell(row=row, column=4, value=detail['status'])
                ws.cell(row=row, column=5, value=detail['promo'] or "")
            
            # Автоматическая ширина колонок
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width
            
            # Сохраняем файл
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"uch1_report_{timestamp}.xlsx"
            if promo_only:
                filename = f"uch1_promo_report_{timestamp}.xlsx"
            
            filepath = os.path.join('excel_reports', filename)
            os.makedirs('excel_reports', exist_ok=True)
            wb.save(filepath)
            
            # Отправляем на почту, если указан email
            if email:
                await send_email_with_report(filepath, email)
            
            return filepath
            
        except Exception as e:
            logger.error(f"Ошибка генерации Excel отчета уч.1: {e}", exc_info=True)
            raise
    
    @staticmethod
    async def generate_uch2_excel_report(email: str = None):
        """Генерация Excel отчета для участка 2"""
        try:
            # Получаем данные
            details = await CSVReportManager.get_uch2_details()
            
            if not details:
                raise ValueError("Нет данных для отчета участка 2")
            
            # Создаем Excel файл
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Участок 2"
            
            # Заголовки
            headers = ["Код товара", "Наименование товара", "Количество", "Статус", "Дата окончания"]
            for col, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col, value=header)
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                cell.font = Font(color="FFFFFF", bold=True)
            
            # Данные
            for row, detail in enumerate(details, 2):
                ws.cell(row=row, column=1, value=detail['product_code'])
                ws.cell(row=row, column=2, value=detail['product_name'])
                ws.cell(row=row, column=3, value=detail['quantity'])
                ws.cell(row=row, column=4, value=detail['status'])
                ws.cell(row=row, column=5, value=detail['end_date'] or "")
            
            # Автоматическая ширина колонок
            for column in ws.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                ws.column_dimensions[column_letter].width = adjusted_width
            
            # Сохраняем файл
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"uch2_report_{timestamp}.xlsx"
            filepath = os.path.join('excel_reports', filename)
            os.makedirs('excel_reports', exist_ok=True)
            wb.save(filepath)
            
            # Отправляем на почту, если указан email
            if email:
                await send_email_with_report(filepath, email)
            
            return filepath
            
        except Exception as e:
            logger.error(f"Ошибка генерации Excel отчета уч.2: {e}", exc_info=True)
            raise
    
    @staticmethod
    async def generate_total_excel_report(email: str = None):
        """Генерация сводного Excel отчета"""
        try:
            # Получаем данные для обоих участков
            uch1_details = await CSVReportManager.get_uch1_details(promo_only=False)
            uch2_details = await CSVReportManager.get_uch2_details()
            
            if not uch1_details and not uch2_details:
                raise ValueError("Нет данных для сводного отчета")
            
            # Создаем Excel файл
            wb = openpyxl.Workbook()
            
            # Лист для участка 1
            ws1 = wb.active
            ws1.title = "Участок 1"
            
            # Заголовки для участка 1
            headers_uch1 = ["Код товара", "Наименование товара", "Количество", "Статус", "Промо"]
            for col, header in enumerate(headers_uch1, 1):
                cell = ws1.cell(row=1, column=col, value=header)
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                cell.font = Font(color="FFFFFF", bold=True)
            
            # Данные для участка 1
            for row, detail in enumerate(uch1_details, 2):
                ws1.cell(row=row, column=1, value=detail['product_code'])
                ws1.cell(row=row, column=2, value=detail['product_name'])
                ws1.cell(row=row, column=3, value=detail['quantity'])
                ws1.cell(row=row, column=4, value=detail['status'])
                ws1.cell(row=row, column=5, value=detail['promo'] or "")
            
            # Лист для участка 2
            ws2 = wb.create_sheet(title="Участок 2")
            
            # Заголовки для участка 2
            headers_uch2 = ["Код товара", "Наименование товара", "Количество", "Статус", "Дата окончания"]
            for col, header in enumerate(headers_uch2, 1):
                cell = ws2.cell(row=1, column=col, value=header)
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                cell.font = Font(color="FFFFFF", bold=True)
            
            # Данные для участка 2
            for row, detail in enumerate(uch2_details, 2):
                ws2.cell(row=row, column=1, value=detail['product_code'])
                ws2.cell(row=row, column=2, value=detail['product_name'])
                ws2.cell(row=row, column=3, value=detail['quantity'])
                ws2.cell(row=row, column=4, value=detail['status'])
                ws2.cell(row=row, column=5, value=detail['end_date'] or "")
            
            # Автоматическая ширина колонок для обоих листов
            for ws in [ws1, ws2]:
                for column in ws.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    adjusted_width = min(max_length + 2, 50)
                    ws.column_dimensions[column_letter].width = adjusted_width
            
            # Сохраняем файл
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"total_report_{timestamp}.xlsx"
            filepath = os.path.join('excel_reports', filename)
            os.makedirs('excel_reports', exist_ok=True)
            wb.save(filepath)
            
            # Отправляем на почту, если указан email
            if email:
                await send_email_with_report(filepath, email)
            
            return filepath
            
        except Exception as e:
            logger.error(f"Ошибка генерации сводного Excel отчета: {e}", exc_info=True)
            raise

# ==================== ФУНКЦИЯ ГЕНЕРАЦИИ EXCEL ОТЧЕТОВ УЧАСТКОВ ====================

@staticmethodasync def generate_uch_excel_report(section: str) -> str:    """    Генерирует Excel отчет с разделением на промо и не-промо позиции    """    try:        if section == "uch1":            # Получаем все данные для участка 1            details = await CSVReportManager.get_uch1_details()            title = "Участок 1"            sheet_title = "Участок 1"        elif section == "uch2":            # Получаем все данные для участка 2            details = await CSVReportManager.get_uch2_details()            title = "Участок 2"            sheet_title = "Участок 2"        elif section == "summary":            # Для сводного отчета получаем данные обоих участков            uch1_details = await CSVReportManager.get_uch1_details()            uch2_details = await CSVReportManager.get_uch2_details()                        if not uch1_details and not uch2_details:                raise ValueError("Нет данных для сводного отчета")                        title = "Сводный отчет"            sheet_title = "Сводный"                        # Объединяем данные с указанием участка            details = []            for item in uch1_details:                item_with_section = item.copy()                item_with_section['section'] = "Уч.1"                details.append(item_with_section)                            for item in uch2_details:                item_with_section = item.copy()                item_with_section['section'] = "Уч.2"                details.append(item_with_section)        else:            raise ValueError(f"Неизвестный участок: {section}")                if not details:            raise ValueError(f"Нет данных для {title}")                # Разделяем данные на промо и не-промо        promo_items = []        non_promo_items = []                for item in details:            promo_value = item.get('promo', '')            # Проверяем, является ли промо (не пустое и не "нет")            if promo_value and str(promo_value).strip().lower() not in ['', 'нет', 'no', 'null', 'nan', '0', '-']:                promo_items.append(item)            else:                non_promo_items.append(item)                wb = openpyxl.Workbook()        ws = wb.active        ws.title = sheet_title[:31]                # Стили        header_font = Font(bold=True, color="FFFFFF")        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")        header_alignment = Alignment(horizontal="center", vertical="center")        bold_font = Font(bold=True)                # Начальная строка        current_row = 1                # 1. Заголовок отчета        ws.cell(row=current_row, column=1, value=f"{title} - ОТЧЕТ ПО МАРКИРОВКЕ")        ws.cell(row=current_row, column=1).font = Font(bold=True, size=14)        current_row += 1                ws.cell(row=current_row, column=1, value=f"Дата формирования: {datetime.now().strftime('%d.%m.%Y %H:%M')}")        current_row += 2  # Пропуск строки                # 2. РАЗДЕЛ: НЕ-ПРОМО ТОВАРЫ        if non_promo_items:            ws.cell(row=current_row, column=1, value="НЕ-ПРОМО ТОВАРЫ")            ws.cell(row=current_row, column=1).font = Font(bold=True, size=12)            current_row += 1                        # Заголовки для не-промо раздела            if section == "summary":                headers = ["Участок", "Код товара", "Наименование товара", "Количество", "Статус"]                num_cols = 5            else:                headers = ["Код товара", "Наименование товара", "Количество", "Статус"]                num_cols = 4                        for col, header in enumerate(headers, 1):                cell = ws.cell(row=current_row, column=col, value=header)                cell.font = header_font                cell.fill = header_fill                cell.alignment = header_alignment                        current_row += 1                        # Данные не-промо товаров            for item in non_promo_items:                if section == "summary":                    ws.cell(row=current_row, column=1, value=item.get('section', ''))                    ws.cell(row=current_row, column=2, value=item['product_code'])                    ws.cell(row=current_row, column=3, value=item['product_name'])                    ws.cell(row=current_row, column=4, value=item['quantity'])                    ws.cell(row=current_row, column=5, value=item['status'])                else:                    ws.cell(row=current_row, column=1, value=item['product_code'])                    ws.cell(row=current_row, column=2, value=item['product_name'])                    ws.cell(row=current_row, column=3, value=item['quantity'])                    ws.cell(row=current_row, column=4, value=item['status'])                current_row += 1                        # Итоги по не-промо            non_promo_total = sum(item['quantity'] for item in non_promo_items)            current_row += 1            ws.cell(row=current_row, column=1, value="ИТОГО (не-промо):").font = bold_font            if section == "summary":                ws.cell(row=current_row, column=4, value=non_promo_total).font = bold_font            else:                ws.cell(row=current_row, column=3, value=non_promo_total).font = bold_font                        current_row += 2  # Двойной пропуск перед следующим разделом        else:            # Если нет не-промо товаров            ws.cell(row=current_row, column=1, value="НЕ-ПРОМО ТОВАРЫ: НЕТ")            ws.cell(row=current_row, column=1).font = Font(bold=True, italic=True)            current_row += 2                # 3. РАЗДЕЛ: ПРОМО ТОВАРЫ        if promo_items:            ws.cell(row=current_row, column=1, value="ПРОМО ТОВАРЫ")            ws.cell(row=current_row, column=1).font = Font(bold=True, size=12, color="FF0000")  # Красный для промо            current_row += 1                        # Заголовки для промо раздела            if section == "summary":                headers = ["Участок", "Код товара", "Наименование товара", "Количество", "СтатуС"]                num_cols = 5            else:                headers = ["Код товара", "Наименование товара", "Количество", "СтатуС"]                num_cols = 4                        for col, header in enumerate(headers, 1):                cell = ws.cell(row=current_row, column=col, value=header)                cell.font = header_font                cell.fill = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")  # Светло-красный фон                cell.alignment = header_alignment                        current_row += 1                        # Данные промо товаров            for item in promo_items:                if section == "summary":                    ws.cell(row=current_row, column=1, value=item.get('section', ''))                    ws.cell(row=current_row, column=2, value=item['product_code'])                    ws.cell(row=current_row, column=3, value=item['product_name'])                    ws.cell(row=current_row, column=4, value=item['quantity'])                    ws.cell(row=current_row, column=5, value=item['status'])                else:                    ws.cell(row=current_row, column=1, value=item['product_code'])                    ws.cell(row=current_row, column=2, value=item['product_name'])                    ws.cell(row=current_row, column=3, value=item['quantity'])                    ws.cell(row=current_row, column=4, value=item['status'])                current_row += 1                        # Итоги по промо            promo_total = sum(item['quantity'] for item in promo_items)            current_row += 1            ws.cell(row=current_row, column=1, value="ИТОГО (промо):").font = Font(bold=True, color="FF0000")            if section == "summary":                ws.cell(row=current_row, column=4, value=promo_total).font = Font(bold=True, color="FF0000")            else:                ws.cell(row=current_row, column=3, value=promo_total).font = Font(bold=True, color="FF0000")                        current_row += 2        else:            # Если нет промо товаров            ws.cell(row=current_row, column=1, value="ПРОМО ТОВАРЫ: НЕТ")            ws.cell(row=current_row, column=1).font = Font(bold=True, italic=True)            current_row += 2                # 4. ОБЩИЕ ИТОГИ        current_row += 1        ws.cell(row=current_row, column=1, value="ОБЩИЕ ИТОГИ").font = Font(bold=True, size=12)        current_row += 1                if non_promo_items:            ws.cell(row=current_row, column=1, value=f"Не-промо позиций: {len(non_promo_items)}")            ws.cell(row=current_row, column=2, value=f"Количество: {non_promo_total}")            current_row += 1                if promo_items:            ws.cell(row=current_row, column=1, value=f"Промо позиций: {len(promo_items)}")            ws.cell(row=current_row, column=2, value=f"Количество: {promo_total}")            current_row += 1                ws.cell(row=current_row, column=1, value=f"Всего позиций: {len(details)}").font = bold_font        ws.cell(row=current_row, column=2, value=f"Общее количество: {non_promo_total + promo_total}").font = bold_font                # Автоматическая ширина колонок        for col_idx in range(1, 6):  # Максимум 5 колонок для сводного отчета            max_length = 0            column_letter = openpyxl.utils.get_column_letter(col_idx)                        for row in ws.iter_rows(min_row=1, max_row=current_row, min_col=col_idx, max_col=col_idx):                cell = row[0]                try:                    if cell.value:                        cell_length = len(str(cell.value))                        if cell_length > max_length:                            max_length = cell_length                except:                    pass                        if max_length > 0:                adjusted_width = min(max_length + 2, 50)                ws.column_dimensions[column_letter].width = adjusted_width                # Создаем папку для отчетов, если ее нет        reports_dir = 'uch_reports'        os.makedirs(reports_dir, exist_ok=True)                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")        filename = f"report_{section}_{timestamp}.xlsx"        filepath = os.path.join(reports_dir, filename)                wb.save(filepath)                logger.info(f"✅ Excel отчет создан: {filepath}")        logger.info(f"📊 Статистика: не-промо: {len(non_promo_items)} позиций, промо: {len(promo_items)} позиций")                return filepath            except Exception as e:        logger.error(f"❌ Ошибка создания Excel отчета: {e}", exc_info=True)        raise
# ==================== МЕНЕДЖЕР ОПЕРАЦИЙ МАРКИРОВЩИКОВ ====================

class MarkerOperationsManager:
    """Управление операциями маркировщиков"""
    @staticmethod    async def get_salary_report(start_date: date, end_date: date, user_name: str = None) -> List[Dict]:        """Получение отчета по зарплате для Евроторг"""        try:            query = '''                SELECT calculation_date, user_full_name, product_code, product_name,                       product_quantity, price_per_unit, product_payment,                       marker_stickers_count, marker_stickers_payment, total_payment,                       assembly_code                FROM salary_calculations                WHERE DATE(calculation_date) >= ? AND DATE(calculation_date) <= ?            '''            params = [start_date.isoformat(), end_date.isoformat()]                        if user_name:                query += " AND user_full_name = ?"                params.append(user_name)                        query += " ORDER BY calculation_date DESC"                        salary_data = await Database.fetch_all(query, tuple(params))                        result = []            for row in salary_data:                result.append({                    'calculation_date': row[0],                    'user_full_name': row[1],                    'product_code': row[2],                    'product_name': row[3],                    'product_quantity': row[4],                    'price_per_unit': row[5],                    'product_payment': row[6],                    'marker_stickers_count': row[7],                    'marker_stickers_payment': row[8],                    'total_payment': row[9],                    'assembly_code': row[10]                })                        return result                    except Exception as e:            logger.error(f"Ошибка получения отчета по зарплате: {e}")            return []
    @staticmethod    async def save_operation(        user_id: int,        product_code: str,        product_name: str,        product_quantity: int,        stickers_count: int,        marker_stickers_count: int,        assembly_code: str,        telegram_id: int,        has_alcohol: bool,        has_ukz: bool,        only_ukz: bool,        user_full_name: str,        user_organization: str,        price_per_unit: float = 0.0,        product_payment: float = 0.0,        marker_stickers_payment: float = 0.0,        total_payment: float = 0.0    ) -> Dict:
        """Сохранение операции маркировщика с абсолютным запретом дубликатов"""
        try:
            # ПРОВЕРКА ДУБЛИКАТА: проверяем, была ли уже внесена эта сборка ЛЮБЫМ пользователем
            existing_operation = await Database.fetch_one('''
                SELECT id, user_full_name, operation_date 
                FROM marker_operations 
                WHERE assembly_code = ? AND product_code = ?
                ORDER BY operation_date DESC
                LIMIT 1
            ''', (assembly_code, product_code))
            
            if existing_operation:
                logger.warning(f"🚫 АБСОЛЮТНЫЙ ДУБЛИКАТ! Сборка {assembly_code}, товар {product_code}")
                op_id, op_user, op_date = existing_operation
                op_date_str = format_time_for_display(op_date)
                
                return {
                    "status": "duplicate",
                    "message": f"Товар {product_code} в сборке {assembly_code} уже был внесен",
                    "assembly_code": assembly_code,
                    "product_code": product_code,
                    "duplicate_info": {
                        "id": op_id,
                        "user": op_user,
                        "date": op_date_str
                    }
                }
            
            # Сохраняем операцию
            await Database.execute('''
                INSERT INTO marker_operations 
                (user_id, user_full_name, user_organization, product_code, product_name,
                 product_quantity, stickers_count, marker_stickers_count, assembly_code,
                 telegram_id, has_alcohol, has_ukz, only_ukz)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (
                user_id,
                user_full_name,
                user_organization,
                product_code,
                product_name,
                product_quantity,
                stickers_count,
                marker_stickers_count,
                assembly_code,
                telegram_id,
                has_alcohol,
                has_ukz,
                only_ukz
            ))
            # ======= ДОБАВЬ ЭТОТ БЛОК ПОСЛЕ INSERT ========            # Если сотрудник из Евроторг, сохраняем расчет в таблицу зарплаты            if user_organization == "Евроторг":                # Получаем ID только что сохраненной операции                operation_id_result = await Database.fetch_one(                    "SELECT last_insert_rowid()"                )                operation_id = operation_id_result[0] if operation_id_result else None                                if operation_id:                    # Вставляем расчет в таблицу зарплаты                    await Database.execute('''                        INSERT INTO salary_calculations                         (operation_id, user_full_name, product_code, product_name,                         product_quantity, price_per_unit, product_payment,                         marker_stickers_count, marker_stickers_payment, total_payment,                         assembly_code, operation_date, organization)                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)                    ''', (                        operation_id,                        user_full_name,                        product_code,                        product_name,                        product_quantity,                        price_per_unit,            # Эти параметры нужно добавить в сигнатуру метода                        product_payment,           # (см. пункт 4)                        marker_stickers_count,                        marker_stickers_payment,                           total_payment,                                     assembly_code,                        datetime.now().strftime('%Y-%m-%d %H:%M:%S'),                        user_organization                    ))            # ======= КОНЕЦ ДОБАВЛЕНИЯ ========            
            logger.info(f"✅ Операция маркировщика сохранена: {product_code} - {product_name} в сборке {assembly_code}")
            
            return {
                "status": "success",
                "message": f"Операция успешно сохранена",
                "assembly_code": assembly_code,
                "product_code": product_code
            }
            
        except Exception as e:
            logger.error(f"❌ Ошибка сохранения операции маркировщика: {e}")
            return {
                "status": "error",
                "message": f"Ошибка сохранения: {str(e)}"
            }
    
    @staticmethod
    async def get_user_operations(telegram_id: int, limit: int = 50) -> List[Dict]:
        """Получение операций пользователя"""
        try:
            operations = await Database.fetch_all('''
                SELECT 
                    operation_date,
                    product_code,
                    product_name,
                    product_quantity,
                    stickers_count,
                    marker_stickers_count,
                    assembly_code,
                    has_alcohol,
                    has_ukz,
                    only_ukz
                FROM marker_operations 
                WHERE telegram_id = ?
                ORDER BY operation_date DESC
                LIMIT ?
            ''', (telegram_id, limit))
            
            result = []
            for op in operations:
                result.append({
                    'operation_date': op[0],
                    'product_code': op[1],
                    'product_name': op[2],
                    'product_quantity': op[3],
                    'stickers_count': op[4],
                    'marker_stickers_count': op[5],
                    'assembly_code': op[6],
                    'has_alcohol': bool(op[7]),
                    'has_ukz': bool(op[8]),
                    'only_ukz': bool(op[9])
                })
            
            return result
        except Exception as e:
            logger.error(f"Ошибка получения операций пользователя: {e}")
            return []
    
    @staticmethod
    async def get_total_stats(telegram_id: int) -> Dict:
        """Получение статистики операций пользователя"""
        try:
            stats = await Database.fetch_one('''
                SELECT 
                    COUNT(*) as total_operations,
                    SUM(product_quantity) as total_quantity,
                    SUM(stickers_count) as total_stickers,
                    SUM(marker_stickers_count) as total_marker_stickers,
                    MIN(operation_date) as first_operation,
                    MAX(operation_date) as last_operation
                FROM marker_operations 
                WHERE telegram_id = ?
            ''', (telegram_id,))
            
            if stats:
                return {
                    'total_operations': stats[0] or 0,
                    'total_quantity': stats[1] or 0,
                    'total_stickers': stats[2] or 0,
                    'total_marker_stickers': stats[3] or 0,
                    'first_operation': stats[4],
                    'last_operation': stats[5]
                }
            return {}
        except Exception as e:
            logger.error(f"Ошибка получения статистики операций: {e}")
            return {}
    
    @staticmethod
    async def check_assembly_duplicates(assembly_code: str) -> List[Dict]:
        """Проверка дубликатов всей сборки"""
        try:
            # Получаем все товары из этой сборки, которые уже были внесены
            duplicates = await Database.fetch_all('''
                SELECT 
                    product_code,
                    product_name,
                    user_full_name,
                    operation_date,
                    product_quantity,
                    stickers_count
                FROM marker_operations 
                WHERE assembly_code = ?
                ORDER BY operation_date DESC
            ''', (assembly_code,))
            
            result = []
            for dup in duplicates:
                result.append({
                    'product_code': dup[0],
                    'product_name': dup[1],
                    'user': dup[2],
                    'operation_date': dup[3],
                    'product_quantity': dup[4],
                    'stickers_count': dup[5]
                })
            
            return result
            
        except Exception as e:
            logger.error(f"Ошибка проверки дубликатов сборки: {e}")
            return []
    
    @staticmethod
    async def check_full_assembly_duplicate(assembly_code: str) -> bool:
        """Проверяет, была ли уже внесена вся сборка целиком"""
        try:
            # Получаем все уникальные товары из этой сборки в базе данных
            existing_products = await Database.fetch_all('''
                SELECT DISTINCT product_code 
                FROM marker_operations 
                WHERE assembly_code = ?
            ''', (assembly_code,))
            
            # Получаем все товары из этой сборки (из assembly_codes)
            assembly_products = await Database.fetch_all('''
                SELECT DISTINCT product_code 
                FROM assembly_codes 
                WHERE assembly_code = ?
            ''', (assembly_code,))
            
            # Если количество существующих товаров >= количеству товаров в сборке
            # значит сборка уже была внесена (может быть частично)
            existing_count = len(existing_products)
            total_count = len(assembly_products)
            
            logger.info(f"🔍 Проверка сборки {assembly_code}: внесено {existing_count}/{total_count} товаров")
            
            return existing_count > 0
            
        except Exception as e:
            logger.error(f"Ошибка проверки полного дубликата сборки: {e}")
            return False


# ==================== МЕНЕДЖЕР ПОЧТЫ ====================

class EmailManager:
    """Управление проверкой почты"""
    
    @staticmethod
    async def check_all_emails() -> Dict:
        """Проверка всех писем на наличие отчетов и характеристик"""
        try:
            # Проверяем, что методы существуют
            logger.info(f"Проверка методов CSVReportManager:")
            logger.info(f"  process_uch1_csv: {hasattr(CSVReportManager, 'process_uch1_csv')}")
            logger.info(f"  process_uch2_csv: {hasattr(CSVReportManager, 'process_uch2_csv')}")
            logger.info(f"  get_total_stats: {hasattr(CSVReportManager, 'get_total_stats')}")
            
            if not hasattr(CSVReportManager, 'process_uch1_csv'):
                raise AttributeError("CSVReportManager.process_uch1_csv не найден!")
                
            email_settings = config.get("email_settings", EMAIL_SETTINGS)
            
            if not email_settings.get("email") or not email_settings.get("password"):
                return {"status": "error", "message": "Настройки почты не указаны"}
            
            # Подключаемся к почтовому серверу
            mail = imaplib.IMAP4_SSL(email_settings["imap_server"])
            mail.login(email_settings["email"], email_settings["password"])
            mail.select(email_settings["folder"])
            
            # Ищем ВСЕ письма
            result, data = mail.search(None, 'UNSEEN')
            
            if result != 'OK':
                return {"status": "error", "message": "Ошибка поиска писем"}
            
            email_ids = data[0].split()
            
            if not email_ids:
                DataCache.update_email_status("Нет писем", datetime.now(), "reports")
                return {
                    "status": "success", 
                    "message": "Нет писем", 
                    "count": 0,
                    "specs_results": {},
                    "reports_results": {}
                }
            
            # Списки для файлов разных типов
            spec_files = {"Лист1.csv": None, "Лист2.csv": None}
            report_files = {"uch1": None, "uch2": None}
            
            for email_id in email_ids:
                try:
                    result, msg_data = mail.fetch(email_id, '(RFC822)')
                    if result != 'OK':
                        continue
                    
                    msg = email.message_from_bytes(msg_data[0][1])
                    
                    # Проверяем тему письма
                    subject_header = decode_header(msg["Subject"])
                    subject = ""
                    for part, encoding in subject_header:
                        if isinstance(part, bytes):
                            try:
                                subject += part.decode(encoding or 'utf-8')
                            except:
                                subject += str(part)
                        else:
                            subject += str(part)
                    
                    logger.info(f"Письмо: {subject[:100]}")
                    
                    # Проверяем вложения
                    for part in msg.walk():
                        if part.get_content_maintype() == 'multipart':
                            continue
                        
                        filename = part.get_filename()
                        if not filename:
                            continue
                        
                        # Декодируем имя файла
                        filename_header = decode_header(filename)
                        decoded_filename = ""
                        for part_bytes, encoding in filename_header:
                            if isinstance(part_bytes, bytes):
                                try:
                                    decoded_filename += part_bytes.decode(encoding or 'utf-8')
                                except:
                                    try:
                                        decoded_filename += part_bytes.decode('cp1251')
                                    except:
                                        decoded_filename += part_bytes.decode('latin-1', errors='ignore')
                            else:
                                decoded_filename += str(part_bytes)
                        
                        filename = decoded_filename
                        
                        # Логируем имя файла
                        logger.info(f"Найден файл: {filename}")
                        
                        # Проверяем, что это CSV файл
                        if not filename.lower().endswith('.csv'):
                            continue
                        
                        # Проверяем тип файла
                        file_data = part.get_payload(decode=True)
                        if not file_data:
                            continue
                        
                        # ТОЧНАЯ ПРОВЕРКА ИМЕНИ ФАЙЛА
                        filename_lower = filename.lower()
                        
                        # 1. Проверяем характеристики товаров (ТОЧНОЕ СОВПАДЕНИЕ)
                        if filename == "Лист1.csv" or filename_lower == "лист1.csv":
                            # Сохраняем файл характеристик товаров
                            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                            unique_filename = f"Лист1_{timestamp}.csv"
                            filepath = os.path.join(SPECS_DIR, unique_filename)
                            
                            with open(filepath, 'wb') as f:
                                f.write(file_data)
                            
                            spec_files["Лист1.csv"] = filepath
                            logger.info(f"✅ Найден файл характеристик товаров: {filename}")
                            
                        elif filename == "Лист2.csv" or filename_lower == "лист2.csv":
                            # Сохраняем файл кодов сборок
                            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                            unique_filename = f"Лист2_{timestamp}.csv"
                            filepath = os.path.join(SPECS_DIR, unique_filename)
                            
                            with open(filepath, 'wb') as f:
                                f.write(file_data)
                            
                            spec_files["Лист2.csv"] = filepath
                            logger.info(f"✅ Найден файл кодов сборок: {filename}")
                        
                        # 2. Проверяем отчеты участков (ПО ШАБЛОНУ)
                        elif filename_lower.startswith('uch1_report_') and filename_lower.endswith('.csv'):
                            # Сохраняем файл отчета уч.1
                            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                            unique_filename = f"uch1_{timestamp}.csv"
                            filepath = os.path.join(REPORTS_DIR, unique_filename)
                            
                            with open(filepath, 'wb') as f:
                                f.write(file_data)
                            
                            report_files["uch1"] = filepath
                            logger.info(f"✅ Найден файл отчета уч.1: {filename}")
                            
                        elif filename_lower.startswith('uch2_report_') and filename_lower.endswith('.csv'):
                            # Сохраняем файл отчета уч.2
                            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                            unique_filename = f"uch2_{timestamp}.csv"
                            filepath = os.path.join(REPORTS_DIR, unique_filename)
                            
                            with open(filepath, 'wb') as f:
                                f.write(file_data)
                            
                            report_files["uch2"] = filepath
                            logger.info(f"✅ Найден файл отчета уч.2: {filename}")
                        
                        else:
                            logger.info(f"Пропускаем неизвестный файл: {filename}")
                
                except Exception as e:
                    logger.error(f"Ошибка обработки письма {email_id}: {e}", exc_info=True)
                    continue
            
            mail.close()
            mail.logout()
            
            # Обрабатываем файлы характеристик
            specs_results = {}
            
            # Обрабатываем Лист1.csv (товары)
            if spec_files["Лист1.csv"] and os.path.exists(spec_files["Лист1.csv"]):
                try:
                    result = await ProductManager.process_products_csv(
                        spec_files["Лист1.csv"], 
                        os.path.basename(spec_files["Лист1.csv"])
                    )
                    specs_results["products"] = result
                    
                    # Архивируем файл
                    archive_dir = os.path.join(SPECS_DIR, "processed")
                    os.makedirs(archive_dir, exist_ok=True)
                    archive_path = os.path.join(archive_dir, os.path.basename(spec_files["Лист1.csv"]))
                    os.rename(spec_files["Лист1.csv"], archive_path)
                    logger.info(f"Файл товаров архивирован: {archive_path}")
                except Exception as e:
                    logger.error(f"Ошибка обработки файла товаров: {e}", exc_info=True)
                    specs_results["products"] = {"status": "error", "message": str(e)}
            
            # Обрабатываем Лист2.csv (сборки)
            if spec_files["Лист2.csv"] and os.path.exists(spec_files["Лист2.csv"]):
                try:
                    result = await ProductManager.process_assemblies_csv(
                        spec_files["Лист2.csv"], 
                        os.path.basename(spec_files["Лист2.csv"])
                    )
                    specs_results["assemblies"] = result
                    
                    # Архивируем файл
                    archive_dir = os.path.join(SPECS_DIR, "processed")
                    os.makedirs(archive_dir, exist_ok=True)
                    archive_path = os.path.join(archive_dir, os.path.basename(spec_files["Лист2.csv"]))
                    os.rename(spec_files["Лист2.csv"], archive_path)
                    logger.info(f"Файл сборок архивирован: {archive_path}")
                except Exception as e:
                    logger.error(f"Ошибка обработки файла сборок: {e}", exc_info=True)
                    specs_results["assemblies"] = {"status": "error", "message": str(e)}
            
            # Обрабатываем файлы отчетов
            reports_results = {}
            
            # Обрабатываем файл уч.1
            if report_files["uch1"] and os.path.exists(report_files["uch1"]):
                try:
                    # Проверяем существование метода перед вызовом
                    if not hasattr(CSVReportManager, 'process_uch1_csv'):
                        logger.error("❌ Метод CSVReportManager.process_uch1_csv не найден!")
                        reports_results["uch1"] = {"status": "error", "message": "Метод process_uch1_csv не найден"}
                    else:
                        result = await CSVReportManager.process_uch1_csv(
                            report_files["uch1"], 
                            os.path.basename(report_files["uch1"])
                        )
                        reports_results["uch1"] = result
                        
                        # Удаляем временный файл
                        os.remove(report_files["uch1"])
                        logger.info(f"Удален временный файл отчета: {report_files['uch1']}")
                except Exception as e:
                    logger.error(f"❌ Ошибка обработки файла уч.1: {e}", exc_info=True)
                    reports_results["uch1"] = {"status": "error", "message": str(e)}
            
            # Обрабатываем файл уч.2
            if report_files["uch2"] and os.path.exists(report_files["uch2"]):
                try:
                    # Проверяем существование метода перед вызовом
                    if not hasattr(CSVReportManager, 'process_uch2_csv'):
                        logger.error("❌ Метод CSVReportManager.process_uch2_csv не найден!")
                        reports_results["uch2"] = {"status": "error", "message": "Метод process_uch2_csv не найден"}
                    else:
                        result = await CSVReportManager.process_uch2_csv(
                            report_files["uch2"], 
                            os.path.basename(report_files["uch2"])
                        )
                        reports_results["uch2"] = result
                        
                        # Удаляем временный файл
                        os.remove(report_files["uch2"])
                        logger.info(f"Удален временный файл отчета: {report_files['uch2']}")
                except Exception as e:
                    logger.error(f"❌ Ошибка обработки файла уч.2: {e}", exc_info=True)
                    reports_results["uch2"] = {"status": "error", "message": str(e)}
            
            # Формируем общий статус
            status_parts = []
            
            # Статус для характеристик
            if "products" in specs_results:
                if specs_results["products"]["status"] == "success":
                    rows = specs_results["products"].get('products_processed', 0)
                    status_parts.append(f"товаров: {rows}")
                elif specs_results["products"]["status"] == "skipped":
                    status_parts.append("товары: дубликат")
            
            if "assemblies" in specs_results:
                if specs_results["assemblies"]["status"] == "success":
                    rows = specs_results["assemblies"].get('assemblies_processed', 0)
                    status_parts.append(f"сборок: {rows}")
                elif specs_results["assemblies"]["status"] == "skipped":
                    status_parts.append("сборки: дубликат")
            
            # Статус для отчетов
            if "uch1" in reports_results:
                if reports_results["uch1"]["status"] == "success":
                    rows = reports_results["uch1"].get('rows_processed', 0)
                    status_parts.append(f"уч.1: {rows} зап.")
                elif reports_results["uch1"]["status"] == "skipped":
                    status_parts.append("уч.1: дубликат")
            
            if "uch2" in reports_results:
                if reports_results["uch2"]["status"] == "success":
                    rows = reports_results["uch2"].get('rows_processed', 0)
                    status_parts.append(f"уч.2: {rows} зап.")
                elif reports_results["uch2"]["status"] == "skipped":
                    status_parts.append("уч.2: дубликат")
            
            if not status_parts:
                status = "Нет новых файлов"
            else:
                status = f"Обработано: {', '.join(status_parts)}"
            
            DataCache.update_email_status(status, datetime.now(), "all")
            
            return {
                "status": "success", 
                "message": status,
                "emails_count": len(email_ids),
                "specs_results": specs_results,
                "reports_results": reports_results
            }
                
        except Exception as e:
            logger.error(f"Ошибка проверки почты: {e}", exc_info=True)
            DataCache.update_email_status(f"Ошибка: {str(e)[:50]}", datetime.now(), "all")
            return {"status": "error", "message": f"Ошибка: {str(e)}"}
    
    # Старые методы для обратной совместимости
    @staticmethod
    async def check_email_for_specs() -> Dict:
        """Проверка почты на наличие характеристик (устаревший метод)"""
        result = await EmailManager.check_all_emails()
        return {
            "status": result["status"],
            "message": result["message"],
            "results": result.get("specs_results", {})
        }
    
    @staticmethod
    async def check_email_for_reports() -> Dict:
        """Проверка почты на наличие отчетов (устаревший метод)"""
        result = await EmailManager.check_all_emails()
        return {
            "status": result["status"],
            "message": result["message"],
            "results": result.get("reports_results", {})
        }

# ==================== МЕНЕДЖЕР ОТЧЕТОВ ====================

class ReportManager:
    """Управление отчетами Excel"""
    
    @staticmethod
    def clean_quantity(value) -> int:
        """Очистка значения количества"""
        if pd.isna(value):
            return 0
        
        s = str(value).strip()
        
        if s in ["", "нет", "отсутствует", "-", "0"]:
            return 0
        
        s = s.replace(',', '.')
        cleaned = ''.join(ch for ch in s if ch.isdigit() or ch == '.')
        
        if not cleaned:
            return 0
        
        try:
            return int(float(cleaned))
        except:
            return 0
    
    @staticmethod
    async def load_excel_data(section: str, force_reload: bool = False) -> Optional[Dict]:
        """Загрузка данных из Excel файла"""
        try:
            pattern = os.path.join(REPORTS_DIR, f"{section}_*.xls*")
            files = glob.glob(pattern)
            
            if not files:
                logger.warning(f"Файлы для {section} не найдены")
                return None
            
            latest_file = max(files, key=os.path.getmtime)
            logger.info(f"Чтение файла: {os.path.basename(latest_file)}")
            
            # Определяем настройки для каждого участка
            if section == "uch1":
                settings = {
                    "sheet": "Маркировка.",
                    "usecols": ["К. т.", "Наименование товара", "Кол-во", "Состояние", "Промо", "Фактическая дата окончания маркировки"],
                    "quantity_col": "Кол-во"
                }
            else:  # uch2
                settings = {
                    "sheet": "Маркировка товара",
                    "usecols": ["Код товара", "Наименование товара", "Количество", "Состояние", "Промо", "Фактическая дата окончания маркировки"],
                    "quantity_col": "Количество"
                }
            
            try:
                # Пытаемся прочитать файл
                df = pd.read_excel(
                    latest_file,
                    sheet_name=settings["sheet"],
                    header=0,
                    engine='openpyxl',
                    dtype=str
                )
                
                # Проверяем наличие всех необходимых колонок
                required_cols = ["Наименование товара", "Состояние", "Фактическая дата окончания маркировки", "Промо", settings["quantity_col"]]
                missing_cols = [col for col in required_cols if col not in df.columns]
                
                if missing_cols:
                    logger.warning(f"В файле отсутствуют колонки: {missing_cols}")
                    logger.info(f"Доступные колонки: {list(df.columns)}")
                    
                    # Пробуем найти похожие колонки
                    col_mapping = {}
                    for required in required_cols:
                        for actual in df.columns:
                            if required.lower() in actual.lower() or actual.lower() in required.lower():
                                col_mapping[required] = actual
                                break
                    
                    if "Наименование товара" not in col_mapping:
                        logger.error(f"Не найдена обязательная колонка 'Наименование товара'")
                        return None
                    
                    # Переименовываем колонки
                    df = df.rename(columns=col_mapping)
                
            except Exception as e:
                logger.error(f"Ошибка чтения Excel файла: {e}")
                return None
            
            # Удаляем пустые строки
            df = df.dropna(subset=["Наименование товара"], how="all")
            
            # Очищаем количество
            if settings["quantity_col"] in df.columns:
                df[settings["quantity_col"]] = df[settings["quantity_col"]].apply(
                    ReportManager.clean_quantity
                )
            else:
                df[settings["quantity_col"]] = 0
            
            # Проверяем наличие колонки "Промо"
            if "Промо" not in df.columns:
                df["Промо"] = pd.NA
            
            # Фильтры
            base_mask = (
                (~df["Состояние"].astype(str).str.contains("Завершено", case=False, na=True)) &
                (df["Фактическая дата окончания маркировки"].isna())
            )
            
            promo_mask = base_mask & df["Промо"].notna()
            
            base_df = df[base_mask]
            promo_df = df[promo_mask]
            
            # Сохраняем в БД
            await ReportManager.save_report_to_db(
                section=section,
                file_name=os.path.basename(latest_file),
                positions=len(base_df),
                quantity=int(base_df[settings["quantity_col"]].sum()) if not base_df.empty else 0,
                promo_positions=len(promo_df),
                promo_quantity=int(promo_df[settings["quantity_col"]].sum()) if not promo_df.empty else 0
            )
            
            # Формируем результат
            result = {
                "base": {
                    "positions": len(base_df),
                    "quantity": int(base_df[settings["quantity_col"]].sum()) if not base_df.empty else 0,
                    "source_file": os.path.basename(latest_file),
                    "file_time": os.path.getmtime(latest_file),
                    "file_date": datetime.fromtimestamp(os.path.getmtime(latest_file))
                },
                "promo": {
                    "positions": len(promo_df),
                    "quantity": int(promo_df[settings["quantity_col"]].sum()) if not promo_df.empty else 0
                },
                "details": {
                    "base": base_df.head(100).values.tolist() if not base_df.empty else [],
                    "promo": promo_df.head(100).values.tolist() if not promo_df.empty else []
                }
            }
            
            # Сохраняем в кэш
            DataCache.set_report(section, result)
            
            logger.info(f"✅ Отчет {section} загружен в кэш")
            return result
            
        except Exception as e:
            logger.error(f"Ошибка загрузки {section}: {e}", exc_info=True)
            return None
    
    @staticmethod
    async def save_report_to_db(
        section: str,
        file_name: str,
        positions: int,
        quantity: int,
        promo_positions: int = 0,
        promo_quantity: int = 0
    ):
        """Сохранение отчета в БД"""
        try:
            await Database.execute('''
                INSERT INTO reports 
                (section, file_name, positions, quantity, promo_positions, promo_quantity)
                VALUES (?, ?, ?, ?, ?, ?)
            ''', (section, file_name, positions, quantity, promo_positions, promo_quantity))
        except Exception as e:
            logger.error(f"Ошибка сохранения отчета: {e}")
    
    @staticmethod
    async def get_latest_report(section: str) -> Optional[Dict]:
        """Получение последнего отчета"""
        try:
            # Пробуем получить из кэша
            cached = DataCache.get_report(section)
            if cached:
                return cached
            
            # Если в кэше нет, загружаем из файла
            logger.info(f"Загрузка отчета {section} из файла...")
            data = await ReportManager.load_excel_data(section, force_reload=True)
            
            if data:
                return data
            
            # Если файла нет, пробуем получить из БД
            report = await Database.fetch_one('''
                SELECT * FROM reports 
                WHERE section = ? 
                ORDER BY created_at DESC 
                LIMIT 1
            ''', (section,))
            
            if report:
                columns = ['id', 'section', 'file_name', 'file_date', 
                          'positions', 'quantity', 'promo_positions', 
                          'promo_quantity', 'created_at']
                report_dict = dict(zip(columns, report))
                
                # Преобразуем в формат, совместимый с кэшем
                result = {
                    "base": {
                        "positions": report_dict['positions'],
                        "quantity": report_dict['quantity'],
                        "source_file": report_dict['file_name'],
                        "file_time": None,
                        "file_date": parse_sqlite_datetime(report_dict['file_date']) if report_dict['file_date'] else None
                    },
                    "promo": {
                        "positions": report_dict['promo_positions'],
                        "quantity": report_dict['promo_quantity']
                    },
                    "details": {
                        "base": [],
                        "promo": []
                    }
                }
                
                DataCache.set_report(section, result)
                return result
                
        except Exception as e:
            logger.error(f"Ошибка получения отчета: {e}")
        return None
    
    @staticmethod
    async def get_total_report() -> Dict:
        """Получение сводного отчета"""
        try:
            # Пробуем получить из кэша
            cached = DataCache.get_total_report()
            if cached:
                return cached
            
            uch1 = await ReportManager.get_latest_report("uch1")
            uch2 = await ReportManager.get_latest_report("uch2")
            
            total_positions = (uch1['base']['positions'] if uch1 else 0) + (uch2['base']['positions'] if uch2 else 0)
            total_quantity = (uch1['base']['quantity'] if uch1 else 0) + (uch2['base']['quantity'] if uch2 else 0)
            total_promo_positions = (uch1['promo']['positions'] if uch1 else 0) + (uch2['promo']['positions'] if uch2 else 0)
            total_promo_quantity = (uch1['promo']['quantity'] if uch1 else 0) + (uch2['promo']['quantity'] if uch2 else 0)
            
            result = {
                "total_positions": total_positions,
                "total_quantity": total_quantity,
                "total_promo_positions": total_promo_positions,
                "total_promo_quantity": total_promo_quantity,
                "uch1": uch1,
                "uch2": uch2
            }
            
            DataCache.set_total_report(result)
            return result
            
        except Exception as e:
            logger.error(f"Ошибка сводного отчета: {e}")
            return {
                "total_positions": 0,
                "total_quantity": 0,
                "total_promo_positions": 0,
                "total_promo_quantity": 0
            }

# ==================== ОБРАБОТКА ФОТО ====================

def decode_barcode_from_image(image_data: bytes) -> Optional[str]:
    """Декодирование штрих-кода или QR-кода из изображения"""
    if not HAS_SCANNER:
        return None
    
    try:
        # Преобразуем байты в изображение
        image = Image.open(io.BytesIO(image_data))
        
        # Увеличиваем размер для лучшего распознавания
        width, height = image.size
        if width < 400 or height < 400:
            new_width = max(width * 2, 400)
            new_height = max(height * 2, 400)
            image = image.resize((new_width, new_height), Image.Resampling.LANCZOS)
        
        # Конвертируем в оттенки серого для лучшего распознавания
        if image.mode != 'L':
            image = image.convert('L')
        
        # Преобразуем в numpy array для OpenCV
        np_image = np.array(image)
        
        # Улучшаем контраст
        np_image = cv2.convertScaleAbs(np_image, alpha=1.5, beta=0)
        
        # Применяем пороговую обработку для черно-белого изображения
        _, np_image = cv2.threshold(np_image, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
        
        # Распознаем коды
        decoded_objects = decode(np_image)
        
        if decoded_objects:
            # Берем первый распознанный код
            decoded_obj = decoded_objects[0]
            code_type = decoded_obj.type
            code_data = decoded_obj.data.decode('utf-8')
            
            logger.info(f"Распознан код типа {code_type}: {code_data}")
            return code_data
        
        # Пробуем распознать без пороговой обработки
        np_image = np.array(image.convert('L'))
        decoded_objects = decode(np_image)
        
        if decoded_objects:
            decoded_obj = decoded_objects[0]
            code_data = decoded_obj.data.decode('utf-8')
            logger.info(f"Распознан код (без обработки): {code_data}")
            return code_data
        
        return None
        
    except Exception as e:
        logger.error(f"Ошибка декодирования кода: {e}")
        return None

# ==================== МЕНЕДЖЕР ПОЛЬЗОВАТЕЛЕЙ ====================

class UserManager:
    """Управление пользователями"""
    
    @staticmethod
    async def get_user(telegram_id: int):
        """Получение пользователя из БД"""
        try:
            user = await Database.fetch_one(
                "SELECT * FROM users WHERE telegram_id = ?",
                (telegram_id,)
            )
            
            if user:
                columns = ['id', 'telegram_id', 'username', 'first_name', 'last_name',
                          'middle_name', 'organization', 'role', 'permissions',
                          'registered_at', 'last_activity']
                return dict(zip(columns, user))
            
            return None
        except Exception as e:
            logger.error(f"Ошибка получения пользователя: {e}")
            return None
    
    @staticmethod
    async def update_activity(telegram_id: int):
        """Обновление времени последней активности"""
        try:
            await Database.execute(
                "UPDATE users SET last_activity = CURRENT_TIMESTAMP WHERE telegram_id = ?",
                (telegram_id,)
            )
        except Exception as e:
            logger.error(f"Ошибка обновления активности: {e}")
    
    @staticmethod
    async def get_user_stats(telegram_id: int) -> Dict:
        """Получение статистики пользователя"""
        try:
            # Получаем пользователя
            user = await UserManager.get_user(telegram_id)
            if not user:
                return {}
            
            # Получаем количество сканирований
            scans = await Database.fetch_one(
                "SELECT COUNT(*) as total_scans FROM scans WHERE user_id = ?",
                (user['id'],)
            )
            
            return {
                "user": user,
                "total_scans": scans[0] if scans else 0
            }
        except Exception as e:
            logger.error(f"Ошибка получения статистики: {e}")
            return {}
    
    @staticmethod
    async def get_all_users_stats():
        """Получение статистики всех пользователей"""
        try:
            # Получаем всех пользователей с их сканированиями
            users_stats = await Database.fetch_all('''
                SELECT 
                    u.id,
                    u.telegram_id,
                    u.first_name,
                    u.last_name,
                    u.role,
                    u.organization,
                    COUNT(s.id) as total_scans,
                    MAX(s.scanned_at) as last_scan
                FROM users u
                LEFT JOIN scans s ON u.id = s.user_id
                GROUP BY u.id
                ORDER BY u.role, u.last_name
            ''')
            
            # Получаем общую статистику
            total_stats = await Database.fetch_one('''
                SELECT 
                    COUNT(DISTINCT u.id) as total_users,
                    COUNT(s.id) as total_scans,
                    COUNT(DISTINCT CASE WHEN u.role = 'admin' THEN u.id END) as admin_count,
                    COUNT(DISTINCT CASE WHEN u.role = 'specialist' THEN u.id END) as specialist_count,
                    COUNT(DISTINCT CASE WHEN u.role = 'marker' THEN u.id END) as marker_count
                FROM users u
                LEFT JOIN scans s ON u.id = s.user_id
            ''')
            
            return {
                "users_stats": users_stats,
                "total_stats": total_stats
            }
        except Exception as e:
            logger.error(f"Ошибка получения статистики всех пользователей: {e}")
            return {}
    
    @staticmethod
    async def change_user_role(telegram_id: int, new_role: str) -> bool:
        """Изменение роли пользователя"""
        try:
            await Database.execute(
                "UPDATE users SET role = ? WHERE telegram_id = ?",
                (new_role, telegram_id)
            )
            return True
        except Exception as e:
            logger.error(f"Ошибка изменения роли: {e}")
            return False
    
    @staticmethod
    async def get_all_users():
        """Получение всех пользователей"""
        try:
            users = await Database.fetch_all('''
                SELECT telegram_id, first_name, last_name, role, organization
                FROM users ORDER BY role, last_name
            ''')
            return users
        except Exception as e:
            logger.error(f"Ошибка получения пользователей: {e}")
            return []

# ==================== СОСТОЯНИЯ ====================

class RegistrationStates(StatesGroup):
    """Состояния регистрации"""
    waiting_role = State()
    waiting_specialist_password = State()
    waiting_last_name = State()
    waiting_first_name = State()
    waiting_middle_name = State()
    waiting_organization = State()

class ScanStates(StatesGroup):
    """Состояния сканирования"""
    waiting_photo = State()

class AdminStates(StatesGroup):
    """Состояния админ-панели"""
    waiting_user_for_role_change = State()
    waiting_new_role = State()

class ProductStates(StatesGroup):
    """Состояния работы с товарами"""
    waiting_product_search = State()
    waiting_product_code = State()
    waiting_assembly_code = State()
    waiting_product_edit_field = State()
    waiting_product_edit_value = State()
    waiting_report_email = State()  # <-- НОВОЕ состояние для ввода почты
    waiting_email_confirmation = State()  # <-- НОВОЕ состояние для подтверждения почты

class MarkerOperationStates(StatesGroup):
    """Состояния операций маркировщиков"""
    waiting_confirmation = State()
    processing_operation = State()
    waiting_start_date = State()
    waiting_end_date = State()

class AdminMarkerStates(StatesGroup):
    """Состояния админ-просмотра операций маркировщиков"""
    waiting_date = State()
    waiting_user_selection = State()
    waiting_assembly_code = State()
    viewing_operations = State()  # <- ОЧЕНЬ ВАЖНО! Это состояние используем
    waiting_period_type = State()
    waiting_admin_start_date = State()
    waiting_admin_end_date = State()
    waiting_organization_filter = State()    employees_waiting_period_type = State()    employees_waiting_start_date = State()    employees_waiting_end_date = State()    employees_waiting_organization = State()

# ==================== КЛАВИАТУРЫ ====================

def create_main_menu_keyboard(role: str):
    """Создание главного меню в зависимости от роли"""
    if role == "admin":
        keyboard = [
            [KeyboardButton(text="📊 ОТЧЕТЫ")],
            [KeyboardButton(text="👥 ПОЛЬЗОВАТЕЛИ")],
            [KeyboardButton(text="📦 БАЗА ТОВАРОВ")],
            [KeyboardButton(text="📈 СТАТИСТИКА")],
            [KeyboardButton(text="📷 СКАНИРОВАТЬ")],
            [KeyboardButton(text="⚙️ НАСТРОЙКИ")]
        ]
    elif role == "specialist":
        keyboard = [
            [KeyboardButton(text="📊 ОТЧЕТЫ")],
            [KeyboardButton(text="📦 БАЗА ТОВАРОВ")],
            [KeyboardButton(text="📈 СТАТИСТИКА")],
            [KeyboardButton(text="📷 СКАНИРОВАТЬ")],
            [KeyboardButton(text="⚙️ НАСТРОЙКИ")]
        ]
    else:  # marker
        keyboard = [
            [KeyboardButton(text="📷 СКАНИРОВАТЬ")],
            [KeyboardButton(text="📈 МОЯ СТАТИСТИКА")],  # <-- Изменено с МОИ СКАНИРОВАНИЯ на МОЯ СТАТИСТИКА
        ]
    
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_reports_menu_keyboard():
    """Создание меню отчетов"""
    keyboard = [
        [KeyboardButton(text="📊 СВОДНЫЙ ОТЧЕТ")],
        [KeyboardButton(text="📈 УЧАСТОК 1")],
        [KeyboardButton(text="📉 УЧАСТОК 2")],
        [KeyboardButton(text="📧 ПРОВЕРИТЬ ПОЧТУ")],
        [KeyboardButton(text="🔄 ОБНОВИТЬ ОТЧЕТЫ")],
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_admin_stats_menu_keyboard():
    """Создание меню административной статистики"""
    keyboard = [
        [KeyboardButton(text="📈 ПОЛНЫЙ ОТЧЕТ ПО ОПЕРАЦИЯМ")],  # Новая кнопка        [KeyboardButton(text="👥 ОТЧЕТ ПО СОТРУДНИКАМ")],  # Новая кнопка
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)
def create_users_menu_keyboard():
    """Создание меню пользователей"""
    keyboard = [
        [KeyboardButton(text="👥 СПИСОК ПОЛЬЗОВАТЕЛЕЙ")],
        [KeyboardButton(text="📊 СТАТИСТИКА ПОЛЬЗОВАТЕЛЕЙ")],
        [KeyboardButton(text="👑 ИЗМЕНИТЬ ПРАВА")],
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_stats_menu_keyboard():
    """Создание меню статистики"""
    keyboard = [
        [KeyboardButton(text="📊 ОБЩАЯ СТАТИСТИКА")],
        [KeyboardButton(text="📈 МОЯ СТАТИСТИКА")],
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_settings_menu_keyboard(role: str):
    """Создание меню настроек"""
    keyboard = [
        [KeyboardButton(text="ℹ️ ПОМОЩЬ")],
        [KeyboardButton(text="🔄 ОБНОВИТЬ ДАННЫЕ")]
    ]
    if role == "admin":
        keyboard.insert(0, [KeyboardButton(text="📧 НАСТРОЙКИ ПОЧТЫ")])
    keyboard.append([KeyboardButton(text="🔙 НАЗАД")])
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_products_menu_keyboard():
    """Создание меню товаров"""
    keyboard = [
        [KeyboardButton(text="🔍 ПОИСК ТОВАРА")],
        [KeyboardButton(text="📦 ПОИСК СБОРКИ")],
        [KeyboardButton(text="📊 СТАТИСТИКА БАЗЫ")],
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_back_keyboard():
    """Создание клавиатуры только с кнопкой назад"""
    keyboard = [[KeyboardButton(text="🔙 НАЗАД")]]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=True)

def create_my_scans_menu_keyboard():
    """Создание меню моих сканирований"""
    keyboard = [
        [KeyboardButton(text="📋 ПОСЛЕДНИЕ СКАНИРОВАНИЯ")],
        [KeyboardButton(text="📊 СТАТИСТИКА ПО ДНЯМ")],
        [KeyboardButton(text="📄 ДЕТАЛЬНЫЙ ОТЧЕТ ЗА ПЕРИОД")], # Новая кнопка
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_organizations_keyboard():
    """Создание клавиатуры для выбора организации"""
    keyboard = []
    for org in ORGANIZATIONS:
        keyboard.append([KeyboardButton(text=org)])
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_organizations_keyboard_with_all():
    """Создание клавиатуры для выбора организации с опцией 'Все'"""
    keyboard = [[KeyboardButton(text="Все организации")]]
    for org in ORGANIZATIONS:
        keyboard.append([KeyboardButton(text=org)])
    keyboard.append([KeyboardButton(text="🔙 НАЗАД")])
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_cancel_keyboard():
    """Создание клавиатуры с кнопкой отмены"""
    keyboard = [[KeyboardButton(text="❌ ОТМЕНА")]]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=True)

def create_product_actions_keyboard():
    """Создание клавиатуры действий с товаром"""
    keyboard = [
        [KeyboardButton(text="✏️ РЕДАКТИРОВАТЬ")],
        [KeyboardButton(text="📋 ПОДРОБНО")],
        [KeyboardButton(text="📦 СБОРКИ")],
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=False)

def create_product_edit_keyboard():
    """Создание клавиатуры для редактирования товара"""
    keyboard = [
        [KeyboardButton(text="📝 НАИМЕНОВАНИЕ")],
        [KeyboardButton(text="📦 КОЛИЧЕСТВО")],
        [KeyboardButton(text="⚖️ ВЕС ЕД.")],
        [KeyboardButton(text="📦 УПАКОВКА 2-ГО УР.")],
        [KeyboardButton(text="🏷️ СТИКЕР 35+")],
        [KeyboardButton(text="🏷️ СТИКЕР 35- ИЛИ УКЗ")],
        [KeyboardButton(text="🔗 АГРЕГАЦИЯ")],
        [KeyboardButton(text="🌸 ЦВЕТЫ")],
        [KeyboardButton(text="🍷 АЛКОГОЛЬ")],
        [KeyboardButton(text="🏷️ УКЗ")],
        [KeyboardButton(text="✅ ТОЛЬКО УКЗ")],
        [KeyboardButton(text="📊 КОЭФФИЦИЕНТ")],
        [KeyboardButton(text="🔙 НАЗАД")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=True)

def create_marker_confirmation_keyboard():
    """Создание клавиатуры подтверждения для маркировщиков"""
    keyboard = [
        [KeyboardButton(text="✅ ВНЕСТИ")],
        [KeyboardButton(text="❌ ОТМЕНА")]
    ]
    return ReplyKeyboardMarkup(keyboard=keyboard, resize_keyboard=True, one_time_keyboard=True)
# ==================== ГЛАВНЫЕ ОБРАБОТЧИКИ ====================

@router.message(Command("start"))
async def cmd_start(message: Message, state: FSMContext):
    """Обработка команды /start"""
    telegram_id = message.from_user.id
    username = message.from_user.username or ""
    
    # Обновляем активность при любом старте
    await UserManager.update_activity(telegram_id)
    
    # Проверяем, зарегистрирован ли пользователь
    user = await UserManager.get_user(telegram_id)
    
    if user:
        # Пользователь зарегистрирован - показываем меню
        await show_main_menu(message, user)
        return
    
    # Новый пользователь - начинаем регистрацию
    await state.update_data(
        telegram_id=telegram_id,
        username=username
    )
    
    # Проверяем, является ли пользователь админом из конфига
    if telegram_id in config["admin_ids"]:
        # Администратор - сразу регистрируем
        await message.answer(
            "👑 **ДОБРО ПОЖАЛОВАТЬ, АДМИНИСТРАТОР!**\n\n"
            "Начинаем регистрацию...\n\n"
            "📝 Введите вашу **ФАМИЛИЮ**:",
            reply_markup=ReplyKeyboardRemove()
        )
        await state.set_state(RegistrationStates.waiting_last_name)
        await state.update_data(role="admin")
    else:
        # Обычный пользователь - выбираем роль
        builder = InlineKeyboardBuilder()
        builder.button(text="🎯 Маркировщик", callback_data="role_marker")
        builder.button(text="👨‍💼 Специалист", callback_data="role_specialist")
        builder.adjust(1)
        
        await message.answer(
            "👋 **ДОБРО ПОЖАЛОВАТЬ!**\n\n"
            "Для использования бота необходимо пройти регистрацию.\n\n"
            "🎯 **Выберите вашу роль:**\n\n"
            "**Маркировщик** - сканирование штрих-кодов и QR-кодов\n"
            "**Специалист** - требуется пароль доступа",
            reply_markup=builder.as_markup()
        )
        await state.set_state(RegistrationStates.waiting_role)

@router.callback_query(F.data.startswith("role_"))
async def handle_role_selection(callback_query: types.CallbackQuery, state: FSMContext):
    """Обработка выбора роли через инлайн-кнопки"""
    try:
        role = callback_query.data.replace("role_", "")
        
        if role not in ["marker", "specialist"]:
            await callback_query.answer("Неверный выбор роли")
            return
        
        # Сохраняем выбранную роль в состояние
        await state.update_data(role=role)
        
        if role == "specialist":
            # Для специалиста запрашиваем пароль
            await callback_query.message.answer(
                "🔒 **ВВЕДИТЕ ПАРОЛЬ ДЛЯ СПЕЦИАЛИСТА:**\n\n"
                "Введите пароль для доступа к роли специалиста:",
                reply_markup=ReplyKeyboardRemove()
            )
            await state.set_state(RegistrationStates.waiting_specialist_password)
        else:
            # Для маркировщика сразу запрашиваем фамилию
            await callback_query.message.answer(
                "✅ **ВЫБРАНА РОЛЬ: МАРКИРОВЩИК**\n\n"
                "📝 Введите вашу **ФАМИЛИЮ**:",
                reply_markup=ReplyKeyboardRemove()
            )
            await state.set_state(RegistrationStates.waiting_last_name)
        
        # Подтверждаем обработку callback
        await callback_query.answer()
        
    except Exception as e:
        logger.error(f"Ошибка выбора роли: {e}")
        await callback_query.message.answer(
            "❌ Ошибка при выборе роли. Попробуйте снова командой /start"
        )

@router.message(Command("help"))
async def cmd_help(message: Message):
    """Команда помощи"""
    text = "ℹ️ **СПРАВКА ПО БОТУ**\n\n"
    
    text += "**👑 Администратор:**\n"
    text += "• ОТЧЕТЫ - сводные данные, участки, почта\n"
    text += "• ПОЛЬЗОВАТЕЛИ - список, статистика, права\n"
    text += "• БАЗА ТОВАРОВ - поиск и управление товарами\n"
    text += "• СТАТИСТИКА - общая и персональная\n"
    text += "• СКАНИРОВАТЬ - режим сканирования\n"
    text += "• НАСТРОЙКИ - помощь и обновления\n\n"
    
    text += "**👨‍💼 Специалист:**\n"
    text += "• ОТЧЕТЫ - сводные данные, участки, почта\n"
    text += "• БАЗА ТОВАРОВ - поиск и управление товарами\n"
    text += "• СТАТИСТИКА - общая статистика\n"
    text += "• СКАНИРОВАТЬ - режим сканирования\n"
    text += "• НАСТРОЙКИ - помощь и обновления\n\n"
    
    text += "**🎯 Маркировщик:**\n"
    text += "• СКАНИРОВАТЬ - режим сканирования\n"
    text += "• МОИ СКАНИРОВАНИЯ - история работы\n"
    text += "• МОЯ СТАТИСТИКА - персональная статистика\n\n"
    
    text += "**⚙️ Основные команды:**\n"
    text += "• /start - запустить бота\n"
    text += "• /help - показать справку\n"
    text += "• /stats - показать статистику\n"
    text += "• /scan - начать сканирование\n"
    
    await message.answer(text)

@router.message(F.text == "📊 ОБЩАЯ СТАТИСТИКА")
async def handle_general_stats_button(message: Message):
    """Обработка общей статистики для админа"""
    await handle_general_stats(message)

@router.message(Command("stats"))
async def cmd_stats(message: Message):
    """Команда статистики"""
    telegram_id = message.from_user.id
    user = await UserManager.get_user(telegram_id)
    
    if not user:
        await message.answer("❌ Сначала зарегистрируйтесь командой /start")
        return
    
    if user["role"] == "marker":
        # Для маркировщика показываем меню его статистики
        await show_marker_stats_menu(message)
    else:
        # Для админов/специалистов - показываем меню статистики
        await message.answer(
            "📈 **МЕНЮ СТАТИСТИКИ**\n\n"
            "Выберите действие:",
            reply_markup=ReplyKeyboardMarkup(
                keyboard=[
                    [KeyboardButton(text="📊 ОБЩАЯ СТАТИСТИКА")],
                    [KeyboardButton(text="🔙 НАЗАД")]
                ],
                resize_keyboard=True
            )
        )

@router.message(Command("scan"))
async def cmd_scan(message: Message, state: FSMContext):
    """Команда сканирования"""
    user = await UserManager.get_user(message.from_user.id)
    if not user:
        await message.answer("❌ Сначала зарегистрируйтесь командой /start")
        return
    
    await handle_scan_menu(message, state)

# ==================== ГЛАВНОЕ МЕНЮ ====================

async def show_main_menu(message: Message, user: Dict):    """Показ главного меню"""    role_display = ROLES.get(user["role"], user["role"])        await message.answer(        f"👋 **ДОБРО ПОЖАЛОВАТЬ, {user['first_name']}!**\n\n"        f"🎯 Роль: **{role_display}**\n"        f"🏢 Организация: **{user['organization']}**\n",        reply_markup=create_main_menu_keyboard(user["role"])    )

# ==================== ОБРАБОТЧИКИ ГЛАВНОГО МЕНЮ ====================

@router.message(F.text == "📊 ОТЧЕТЫ")
async def handle_reports_menu(message: Message):
    """Обработка меню отчетов"""
    await message.answer(
        "📊 **МЕНЮ ОТЧЕТОВ**\n\n"
        "Выберите действие:",
        reply_markup=create_reports_menu_keyboard()
    )

@router.message(F.text == "👥 ПОЛЬЗОВАТЕЛИ")
async def handle_users_menu(message: Message):
    """Обработка меню пользователей"""
    user = await UserManager.get_user(message.from_user.id)
    if user and user["role"] == "admin":
        await message.answer(
            "👥 **МЕНЮ ПОЛЬЗОВАТЕЛЕЙ**\n\n"
            "Выберите действие:",
            reply_markup=create_users_menu_keyboard()
        )
    else:
        await message.answer("❌ Доступ запрещен. Только администраторы могут управлять пользователями.")

@router.message(F.text == "📈 ПОЛНЫЙ ОТЧЕТ ПО ОПЕРАЦИЯМ")async def handle_admin_full_operations_report(message: Message, state: FSMContext):    """Обработка запроса полного отчета по операциям"""    user = await UserManager.get_user(message.from_user.id)    if not user or user["role"] != "admin":        await message.answer("❌ Доступ запрещен. Только администраторы.")        return        await message.answer(        "📈 **ПОЛНЫЙ ОТЧЕТ ПО ОПЕРАЦИЯМ МАРКИРОВЩИКОВ**\n\n"        "Выберите период:",        reply_markup=ReplyKeyboardMarkup(            keyboard=[                [KeyboardButton(text="📅 ОТЧЕТ ЗА ПЕРИОД")],                [KeyboardButton(text="📊 ОТЧЕТ ЗА ВСЕ ВРЕМЯ")],                [KeyboardButton(text="🔙 НАЗАД")]            ],            resize_keyboard=True        )    )    await state.set_state(AdminMarkerStates.waiting_period_type)    await state.update_data(report_type="operations")  # <-- ВАЖНО: указываем тип отчета
@router.message(F.text == "👥 ОТЧЕТ ПО СОТРУДНИКАМ")async def handle_employees_report(message: Message, state: FSMContext):    """Обработка запроса отчета по сотрудникам"""    user = await UserManager.get_user(message.from_user.id)    if not user or user["role"] != "admin":        await message.answer("❌ Доступ запрещен. Только администраторы.")        return        await message.answer(        "👥 **ОТЧЕТ ПО СОТРУДНИКАМ**\n\n"        "Генерирует сводный отчет с группировкой по дате и сотруднику.\n\n"        "Выберите период:",        reply_markup=ReplyKeyboardMarkup(            keyboard=[                [KeyboardButton(text="📅 ОТЧЕТ ЗА ПЕРИОД")],                [KeyboardButton(text="📊 ОТЧЕТ ЗА ВСЕ ВРЕМЯ")],                [KeyboardButton(text="🔙 НАЗАД")]            ],            resize_keyboard=True        )    )    # ИСПОЛЬЗУЕМ ОТДЕЛЬНОЕ СОСТОЯНИЕ    await state.set_state(AdminMarkerStates.employees_waiting_period_type)    @router.message(AdminMarkerStates.employees_waiting_period_type)async def handle_employees_period_type(message: Message, state: FSMContext):    """Обработка выбора периода для отчета по сотрудникам"""    if message.text == "🔙 НАЗАД":        await state.clear()        user = await UserManager.get_user(message.from_user.id)        if user and user["role"] == "admin":            await message.answer(                "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"                "Выберите действие:",                reply_markup=create_admin_stats_menu_keyboard()            )        return        if message.text == "📊 ОТЧЕТ ЗА ВСЕ ВРЕМЯ":        # За все время        from datetime import date        start_date = date(2020, 1, 1)        end_date = date.today()                await state.update_data(            employees_start_date=start_date,             employees_end_date=end_date        )        await message.answer(            "Выберите организацию для фильтрации (или 'Все'):",            reply_markup=create_organizations_keyboard_with_all()        )        await state.set_state(AdminMarkerStates.employees_waiting_organization)            elif message.text == "📅 ОТЧЕТ ЗА ПЕРИОД":        # Запросим даты        await message.answer(            "Введите начальную дату в формате **ДД.ММ.ГГГГ**:",            reply_markup=create_cancel_keyboard()        )        await state.set_state(AdminMarkerStates.employees_waiting_start_date)        @router.message(AdminMarkerStates.employees_waiting_start_date)async def handle_employees_start_date(message: Message, state: FSMContext):    """Обработка ввода начальной даты для отчета по сотрудникам"""    if message.text == "❌ ОТМЕНА":        await state.clear()        user = await UserManager.get_user(message.from_user.id)        if user and user["role"] == "admin":            await message.answer(                "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"                "Выберите действие:",                reply_markup=create_admin_stats_menu_keyboard()            )        return        try:        start_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()        await state.update_data(employees_start_date=start_date)        await message.answer(            "Введите конечную дату в формате **ДД.ММ.ГГГГ**:",            reply_markup=create_cancel_keyboard()        )        await state.set_state(AdminMarkerStates.employees_waiting_end_date)    except ValueError:        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")@router.message(AdminMarkerStates.employees_waiting_organization)async def handle_employees_organization(message: Message, state: FSMContext):    """Обработка выбора организации для отчета по сотрудникам"""    if message.text == "🔙 НАЗАД":        await state.clear()        user = await UserManager.get_user(message.from_user.id)        if user and user["role"] == "admin":            await message.answer(                "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"                "Выберите действие:",                reply_markup=create_admin_stats_menu_keyboard()            )        return        # Получаем выбранную организацию    selected_text = message.text.strip()    organization = None if selected_text == "Все организации" else selected_text        # Получаем данные из состояния    data = await state.get_data()    start_date = data.get('employees_start_date')    end_date = data.get('employees_end_date')        await message.answer("📊 Генерация отчета по сотрудникам...")        try:        # Генерация ОТЧЕТА ПО СОТРУДНИКАМ        excel_file = await generate_employee_excel_report(            start_date=start_date,            end_date=end_date,            organization=organization        )                # Отправляем файл пользователю        with open(excel_file, 'rb') as file:            await message.answer_document(                types.BufferedInputFile(file.read(), filename=os.path.basename(excel_file)),                caption=f"👥 Отчет по сотрудникам\nПериод: {start_date.strftime('%d.%m.%Y')} - {end_date.strftime('%d.%m.%Y')}"            )                # Простая клавиатура с двумя кнопками        keyboard = ReplyKeyboardMarkup(            keyboard=[                [KeyboardButton(text="📧 ОТПРАВИТЬ НА ПОЧТУ")],                [KeyboardButton(text="🔙 В МЕНЮ")]            ],            resize_keyboard=True        )                await message.answer(            "✅ Отчет по сотрудникам сформирован! Хотите отправить его на почту?",            reply_markup=keyboard        )        await state.update_data(excel_file_path=excel_file)                # Очищаем состояние        await state.clear()            except Exception as e:        logger.error(f"Ошибка генерации отчета по сотрудникам: {e}")        await message.answer(f"❌ Ошибка: {str(e)[:100]}")        await state.clear()@router.message(AdminMarkerStates.employees_waiting_end_date)async def handle_employees_end_date(message: Message, state: FSMContext):    """Обработка ввода конечной даты для отчета по сотрудникам"""    if message.text == "❌ ОТМЕНА":        await state.clear()        user = await UserManager.get_user(message.from_user.id)        if user and user["role"] == "admin":            await message.answer(                "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"                "Выберите действие:",                reply_markup=create_admin_stats_menu_keyboard()            )        return        try:        end_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()                data = await state.get_data()        start_date = data.get('employees_start_date')                if end_date < start_date:            await message.answer("❌ Конечная дата должна быть позже начальной. Попробуйте снова:")            return                await state.update_data(employees_end_date=end_date)        await message.answer(            "Выберите организацию для фильтрации (или 'Все'):",            reply_markup=create_organizations_keyboard_with_all()        )        await state.set_state(AdminMarkerStates.employees_waiting_organization)    except ValueError:        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")        
@router.message(F.text == "📧 ОТПРАВИТЬ ОТЧЕТ НА ПОЧТУ")
async def handle_admin_send_report_email(message: Message, state: FSMContext):
    """Обработка отправки отчета на почту"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "admin":
        await message.answer("❌ Доступ запрещен. Только администраторы.")
        return
    
    await message.answer(
        "📧 **ОТПРАВКА ОТЧЕТА НА ПОЧТУ**\n\n"
        "Эта функция отправит Excel отчет на почту shnyaka@eurotorg.by\n\n"
        "Выберите период для отчета:",
        reply_markup=ReplyKeyboardMarkup(
            keyboard=[
                [KeyboardButton(text="📅 ОТЧЕТ ЗА ПЕРИОД")],
                [KeyboardButton(text="📊 ОТЧЕТ ЗА ВСЕ ВРЕМЯ")],
                [KeyboardButton(text="🔙 НАЗАД")]
            ],
            resize_keyboard=True
        )
    )
    await state.set_state(AdminMarkerStates.waiting_period_type)
    await state.update_data(email_report=True)  # Флаг, что это отправка на почту

@router.message(F.text == "📦 БАЗА ТОВАРОВ")
async def handle_products_menu(message: Message):
    """Обработка меню товаров"""
    user = await UserManager.get_user(message.from_user.id)
    if user and user["role"] in ["admin", "specialist"]:
        await message.answer(
            "📦 **БАЗА ТОВАРОВ**\n\n"
            "Выберите действие:",
            reply_markup=create_products_menu_keyboard()
        )
    else:
        await message.answer("❌ Доступ запрещен. Только администраторы и специалисты могут работать с базой товаров.")

@router.message(F.text == "📈 СТАТИСТИКА")
async def handle_stats_menu(message: Message):
    """Обработка меню статистики"""
    user = await UserManager.get_user(message.from_user.id)
    
    if not user:
        await message.answer("❌ Пользователь не найден")
        return
    
    # Для админа показываем расширенное меню статистики
    if user["role"] == "admin":
        await message.answer(
            "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"
            "Выберите действие:",
            reply_markup=create_admin_stats_menu_keyboard()  # Используем специальную клавиатуру для админа
        )
    else:
        # Для других ролей показываем обычное меню
        await message.answer(
            "📈 **МЕНЮ СТАТИСТИКИ**\n\n"
            "Выберите действие:",
            reply_markup=create_stats_menu_keyboard()  # Обычная клавиатура
        )

@router.message(F.text == "📷 СКАНИРОВАТЬ")
async def handle_scan_menu(message: Message, state: FSMContext):
    """Обработка меню сканирования"""
    user = await UserManager.get_user(message.from_user.id)
    if not user:
        await message.answer("❌ Пользователь не найден")
        return
    
    if user["role"] == "marker":
        await message.answer(
            "📷 **СКАНИРОВАНИЕ КОДОВ СБОРОК**\n\n"
            "Вы можете:\n"
            "• Сделать фото штрих-кода\n"
            "• Выбрать фото из галереи\n"
            "Бот автоматически проверит код сборки в базе и покажет:\n"
            "✅ Код товара и наименование\n"
            "✅ Количество в сборке\n"
            "✅ Количество стикеров\n\n"
            "Сделайте фото или выберите из галереи.\n"
            "Для возврата в главное меню нажмите 🔙 НАЗАД",
            reply_markup=create_back_keyboard()
        )
    else:
        await message.answer(
            "📷 **СКАНИРОВАНИЕ И ПРОВЕРКА КОДОВ**\n\n"
            "**Для админов и специалистов:**\n"
            "• Проверка кодов сборок\n"
            "• Детальная информация о товарах\n"
            "• Проверка наличия характеристик\n"
            "• Расчет количества стикеров\n\n"
            "**Формат кода сборки:** XX12345678X\n"
            "(удаляются первые 2 и последняя 1 цифра)\n\n"
            "Отправьте фото или введите код сборки.\n"
            "Для возврата в главное меню нажмите 🔙 НАЗАД",
            reply_markup=create_back_keyboard()
        )
    
    await state.set_state(ScanStates.waiting_photo)

@router.message(F.text == "⚙️ НАСТРОЙКИ")
async def handle_settings_menu(message: Message):
    """Обработка меню настроек"""
    user = await UserManager.get_user(message.from_user.id)
    if user:
        await message.answer(
            "⚙️ **МЕНЮ НАСТРОЕК**\n\n"
            "Выберите действие:",
            reply_markup=create_settings_menu_keyboard(user["role"])
        )
    else:
        await message.answer("❌ Пользователь не найден")

@router.message(F.text == "📊 МОИ СКАНИРОВАНИЯ")
async def handle_my_scans_menu(message: Message):
    """Обработка меню моих сканирований"""
    user = await UserManager.get_user(message.from_user.id)
    if user and user["role"] == "marker":
        await message.answer(
            "📊 **МОИ СКАНИРОВАНИЯ**\n\n"
            "Выберите действие:",
            reply_markup=create_my_scans_menu_keyboard()
        )
    else:
        await message.answer("❌ Эта функция доступна только маркировщикам")

@router.message(F.text == "📈 МОЯ СТАТИСТИКА")
async def handle_my_stats_button(message: Message):
    """Обработка кнопки моей статистики (только для маркировщиков)"""
    user = await UserManager.get_user(message.from_user.id)
    
    if not user:
        await message.answer("❌ Пользователь не найден")
        return
    
    if user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    await show_marker_stats_menu(message)

async def show_marker_stats_menu(message: Message):
    """Показать меню статистики маркировщика"""
    keyboard = ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="📄 ОТЧЕТ ЗА СЕГОДНЯ")],
            [KeyboardButton(text="📅 ОТЧЕТ ЗА ТЕКУЩИЙ МЕСЯЦ")],
            [KeyboardButton(text="📆 ОТЧЕТ ЗА ПЕРИОД")],
            [KeyboardButton(text="🔙 НАЗАД")]
        ],
        resize_keyboard=True
    )
    
    await message.answer(
        "📈 **МОЯ СТАТИСТИКА**\n\n"
        "Выберите тип отчета:\n\n"
        "📄 **Отчет за сегодня** - все операции за сегодняшний день\n"
        "📅 **Отчет за текущий месяц** - с 1 числа текущего месяца\n"
        "📆 **Отчет за период** - выберите начальную и конечную даты",
        reply_markup=keyboard
    )

# ==================== ОБРАБОТЧИКИ КНОПКИ НАЗАД ====================

@router.message(F.text == "🔙 НАЗАД")
async def handle_back_button(message: Message, state: FSMContext):
    """Обработка кнопки назад"""
    current_state = await state.get_state()
    
    # Проверяем, если мы в состоянии ввода дат для отчета маркировщика
    if current_state in [MarkerOperationStates.waiting_start_date, MarkerOperationStates.waiting_end_date]:
        await state.clear()
        await show_marker_stats_menu(message)
        return
    
    # Проверяем, если мы в состоянии админского просмотра
    if current_state == AdminMarkerStates.viewing_operations:
        await state.clear()
        await state.set_state(ScanStates.waiting_photo)
        await message.answer(
            "📷 **СКАНИРОВАНИЕ И ПРОВЕРКА КОДОВ**\n\n"
            "Отправьте фото или введите код сборки.\n"
            "Для возврата в главное меню нажмите 🔙 НАЗАД",
            reply_markup=create_back_keyboard()
        )
        return
    
    if current_state is not None:
        # Если есть активное состояние, очищаем его
        await state.clear()
    
    user = await UserManager.get_user(message.from_user.id)
    if user:
        await show_main_menu(message, user)
    else:
        await message.answer("❌ Пользователь не найден")

@router.message(F.text == "✅ ВНЕСТИ ОПЕРАЦИЮ")
async def handle_admin_confirm_operation(message: Message, state: FSMContext):
    """Обработка подтверждения операции админом"""
    try:
        current_state = await state.get_state()
        logger.info(f"✅ Кнопка 'ВНЕСТИ ОПЕРАЦИЮ' нажата в состоянии {current_state}")
        
        user = await UserManager.get_user(message.from_user.id)
        if not user:
            await message.answer("❌ Пользователь не найден")
            await state.clear()
            return
        
        data = await state.get_data()
        operation_data = data.get('marker_operation')
        
        if not operation_data or 'products' not in operation_data:
            await message.answer("❌ Данные операции не найдены")
            await state.clear()
            return
        
        # Спрашиваем подтверждение
        await message.answer(
            f"⚠️ **ПОДТВЕРЖДЕНИЕ ОПЕРАЦИИ**\n\n"
            f"Вы собираетесь внести операцию как администратор:\n"
            f"🔢 Код сборки: **{operation_data['assembly_code']}**\n"
            f"📦 Товаров: **{len(operation_data['products'])}**\n\n"
            f"**Это действие сохранит операцию в базу данных.**\n\n"
            f"Подтвердить?",
            reply_markup=ReplyKeyboardMarkup(
                keyboard=[
                    [KeyboardButton(text="✅ ДА, ВНЕСТИ")],
                    [KeyboardButton(text="❌ ОТМЕНА")]
                ],
                resize_keyboard=True,
                one_time_keyboard=True
            )
        )
        
        await state.set_state(MarkerOperationStates.waiting_confirmation)
        
    except Exception as e:
        logger.error(f"Ошибка подтверждения операции админом: {e}", exc_info=True)
        await message.answer("❌ Ошибка при обработке операции")
        await state.clear()

@router.message(F.text.in_(["✅ ВНЕСТИ", "✅ ДА, ВНЕСТИ"]), MarkerOperationStates.waiting_confirmation)
async def handle_marker_confirm(message: Message, state: FSMContext):
    """Обработка подтверждения операции маркировщиком или админом"""
    try:
        user = await UserManager.get_user(message.from_user.id)
        if not user:
            await message.answer("❌ Пользователь не найден")
            await state.clear()
            return
        
        data = await state.get_data()
        operation_data = data.get('marker_operation')
        
        if not operation_data or 'products' not in operation_data:
            await message.answer("❌ Данные операции не найдены")
            await state.clear()
            return
        
        assembly_code = operation_data['assembly_code']
        
        # Определяем, кто вносит операцию
        is_admin = user["role"] in ["admin", "specialist"]
        role_text = "администратора" if is_admin else "маркировщика"
        
        # ПРОВЕРКА 1: Проверяем, была ли уже внесена вся сборка
        is_full_duplicate = await MarkerOperationsManager.check_full_assembly_duplicate(assembly_code)
        
        if is_full_duplicate:
            # Получаем информацию о дубликатах
            duplicates = await MarkerOperationsManager.check_assembly_duplicates(assembly_code)
            
            if duplicates:
                duplicate_text = f"🚫 **СБОРКА УЖЕ БЫЛА ВНЕСЕНА!**\n\n"
                duplicate_text += f"🔢 Код сборки: **{assembly_code}**\n"
                duplicate_text += f"📦 Уже внесено товаров: **{len(duplicates)}**\n\n"
                
                # Группируем по пользователям
                users_info = {}
                for dup in duplicates:
                    user_name = dup['user']
                    if user_name not in users_info:
                        users_info[user_name] = []
                    users_info[user_name].append(dup)
                
                for user_name, user_dups in users_info.items():
                    duplicate_text += f"👤 **{user_name}**:\n"
                    for i, dup in enumerate(user_dups[:2], 1):
                        product_name = dup['product_name'][:25] + "..." if len(dup['product_name']) > 25 else dup['product_name']
                        date_str = format_time_for_display(dup['operation_date'])
                        duplicate_text += f"   {i}. {dup['product_code']} - {product_name}\n"
                        duplicate_text += f"      📦 {dup['product_quantity']} шт. | 🕐 {date_str}\n"
                    
                    if len(user_dups) > 2:
                        duplicate_text += f"   ... и еще {len(user_dups) - 2} товаров\n"
                    duplicate_text += "\n"
                
                duplicate_text += "❌ **ПОВТОРНОЕ ВНЕСЕНИЕ ЗАПРЕЩЕНО!**\n"
                duplicate_text += "Если это ошибка, обратитесь к администратору системы."
                
                await message.answer(duplicate_text, reply_markup=create_back_keyboard())
            else:
                await message.answer(
                    f"🚫 Сборка **{assembly_code}** уже была внесена ранее.\n"
                    f"❌ Повторное внесение запрещено.",
                    reply_markup=create_back_keyboard()
                )
            
            await state.clear()
            await state.set_state(ScanStates.waiting_photo)
            return
        
        # ПРОВЕРКА 2: Поэтапная проверка каждого товара
        duplicate_products = []
        valid_products = []
        
        for product_data in operation_data['products']:
            # Проверяем отдельно каждый товар
            duplicates = await MarkerOperationsManager.check_assembly_duplicates(assembly_code)
            existing_codes = [dup['product_code'] for dup in duplicates]
            
            if product_data['product_code'] in existing_codes:
                # Находим информацию о дубликате
                for dup in duplicates:
                    if dup['product_code'] == product_data['product_code']:
                        duplicate_products.append({
                            'product_data': product_data,
                            'duplicate_info': dup
                        })
                        break
            else:
                valid_products.append(product_data)
        
        # Если есть дубликаты, показываем ошибку
        if duplicate_products:
            error_text = f"🚫 **НАЙДЕНЫ ДУБЛИКАТЫ!**\n\n"
            error_text += f"🔢 Код сборки: **{assembly_code}**\n"
            error_text += f"📦 Дублирующих товаров: **{len(duplicate_products)}**\n\n"
            
            for i, dup_item in enumerate(duplicate_products[:3], 1):
                product_data = dup_item['product_data']
                dup_info = dup_item['duplicate_info']
                
                error_text += f"{i}. **{product_data['product_code']}**\n"
                error_text += f"   📝 {product_data['product_name'][:30]}...\n"
                error_text += f"   📦 Кол-во в сборке: {product_data['product_quantity']} шт.\n"
                error_text += f"   👤 Уже внесено: {dup_info['user']}\n"
                error_text += f"   🕐 Когда: {format_time_for_display(dup_info['operation_date'])}\n\n"
            
            if len(duplicate_products) > 3:
                error_text += f"... и еще {len(duplicate_products) - 3} товаров\n\n"
            
            error_text += "❌ **ВНЕСЕНИЕ ОТМЕНЕНО!**\n"
            error_text += "Повторное внесение одного и того же товара в сборке запрещено.\n"
            error_text += "Обратитесь к администратору системы."
            
            await message.answer(error_text, reply_markup=create_back_keyboard())
            await state.clear()
            await state.set_state(ScanStates.waiting_photo)
            return
        
        # Если нет дубликатов, сохраняем все операции
        saved_count = 0
        failed_count = 0
        
        for product_data in valid_products:
            result = await MarkerOperationsManager.save_operation(                user_id=user['id'],                product_code=product_data['product_code'],                product_name=product_data['product_name'],                product_quantity=product_data['product_quantity'],                stickers_count=product_data['stickers_count'],                marker_stickers_count=product_data['marker_stickers_count'],                assembly_code=assembly_code,                telegram_id=user['telegram_id'],                has_alcohol=product_data['has_alcohol'],                has_ukz=product_data['has_ukz'],                only_ukz=product_data['only_ukz'],                user_full_name=f"{user['last_name']} {user['first_name']} {user['middle_name']}",                user_organization=user['organization'],                price_per_unit=0.0,  # Добавить                product_payment=0.0,  # Добавить                marker_stickers_payment=0.0,  # Добавить                total_payment=0.0  # Добавить            )
            
            if result["status"] == "success":
                saved_count += 1
            elif result["status"] == "duplicate":
                # Не должно произойти, так как мы уже проверили, но на всякий случай
                logger.error(f"Непредвиденный дубликат: {result}")
                failed_count += 1
            else:
                failed_count += 1
        
        # Формируем отчет
        if saved_count > 0:
            report_text = f"✅ **ОПЕРАЦИЯ УСПЕШНО ВНЕСЕНА!**\n\n"
            report_text += f"👑 **От имени:** {role_text}\n"
            report_text += f"🔢 **Код сборки:** {assembly_code}\n"
            report_text += f"📦 **Товаров в сборке:** {len(operation_data['products'])}\n\n"
            report_text += f"📊 **РЕЗУЛЬТАТ:**\n"
            report_text += f"• Успешно сохранено: **{saved_count}** записей\n"
            
            if failed_count > 0:
                report_text += f"• Ошибок сохранения: **{failed_count}**\n"
            
            report_text += f"\n✅ **СБОРКА ВНЕСЕНА В БАЗУ ДАННЫХ**\n"
            report_text += f"Повторное внесение этой сборки теперь запрещено."
            
            await message.answer(report_text, reply_markup=create_back_keyboard())
        else:
            await message.answer(
                f"❌ Не удалось сохранить операцию от имени {role_text}.\n"
                f"Обратитесь к техническому специалисту.",
                reply_markup=create_back_keyboard()
            )
        
        # Очищаем состояние и возвращаем к сканированию
        await state.clear()
        await state.set_state(ScanStates.waiting_photo)
        
    except Exception as e:
        logger.error(f"Ошибка подтверждения операции: {e}")
        await message.answer(
            "❌ Ошибка при сохранении операции.\nОбратитесь к администратору.",
            reply_markup=create_back_keyboard()
        )
        await state.clear()

@router.message(F.text == "❌ ОТМЕНА", MarkerOperationStates.waiting_confirmation)
async def handle_marker_cancel(message: Message, state: FSMContext):
    """Обработка отмены операции маркировщиком"""
    await state.clear()
    await state.set_state(ScanStates.waiting_photo)
    
    await message.answer(
        "❌ **ОПЕРАЦИЯ ОТМЕНЕНА**\n\n"
        "Вы можете сканировать новый код.",
        reply_markup=create_back_keyboard()
    )

@router.message(F.text == "❌ ОТМЕНА", AdminMarkerStates.viewing_operations)
async def handle_admin_cancel_operation(message: Message, state: FSMContext):
    """Обработка отмены операции админом"""
    await state.clear()
    await state.set_state(ScanStates.waiting_photo)
    
    await message.answer(
        "❌ **ОПЕРАЦИЯ ОТМЕНЕНА**\n\n"
        "Вы можете сканировать новый код.",
        reply_markup=create_back_keyboard()
    )

@router.message(F.text == "📦 ПОИСК ТОВАРА", AdminMarkerStates.viewing_operations)
async def handle_admin_search_product(message: Message, state: FSMContext):
    """Обработка поиска товара из текущей сборки админом"""
    data = await state.get_data()
    operation_data = data.get('marker_operation')
    
    if not operation_data:
        await message.answer("❌ Данные сборки не найдены")
        await state.clear()
        return
    
    assembly_code = operation_data['assembly_code']
    
    await message.answer(
        f"🔍 **ПОИСК ТОВАРОВ ИЗ СБОРКИ {assembly_code}**\n\n"
        f"Введите код товара для поиска подробной информации:",
        reply_markup=create_back_keyboard()
    )
    
    await state.set_state(ProductStates.waiting_product_search)
    await state.update_data(from_assembly=assembly_code)

@router.message(F.text == "🔍 СКАНИРОВАТЬ ЕЩЁ", AdminMarkerStates.viewing_operations)
async def handle_admin_scan_another(message: Message, state: FSMContext):
    """Обработка сканирования другого кода админом"""
    await state.clear()
    await state.set_state(ScanStates.waiting_photo)
    
    await message.answer(
        "📷 **СКАНИРОВАНИЕ И ПРОВЕРКА КОДОВ**\n\n"
        "Отправьте фото или введите код сборки.\n"
        "Для возврата в главное меню нажмите 🔙 НАЗАД",
        reply_markup=create_back_keyboard()
    )

# ==================== ОБРАБОТЧИКИ РОЛЕЙ ====================

@router.callback_query(F.data.startswith("search_product_"))
async def handle_search_product_callback(callback_query: CallbackQuery, state: FSMContext):
    """Обработка поиска товара из сборки"""
    assembly_code = callback_query.data.replace("search_product_", "")
    
    await callback_query.message.answer(
        f"🔍 **ПОИСК ТОВАРОВ ИЗ СБОРКИ {assembly_code}**\n\n"
        f"Введите код товара для поиска подробной информации:",
        reply_markup=create_back_keyboard()
    )
    
    await state.set_state(ProductStates.waiting_product_search)
    await state.update_data(from_assembly=assembly_code)
    
    await callback_query.answer()

@router.callback_query(F.data == "scan_another")
async def handle_scan_another_callback(callback_query: CallbackQuery):
    """Обработка кнопки сканирования другого кода"""
    await callback_query.message.answer(
        "📷 **СКАНИРОВАНИЕ И ПРОВЕРКА КОДОВ**\n\n"
        "Отправьте фото или введите код сборки.\n"
        "Для возврата в главное меню нажмите 🔙 НАЗАД",
        reply_markup=create_back_keyboard()
    )
    
    await callback_query.answer()

# ==================== ОБРАБОТЧИКИ РЕГИСТРАЦИИ ====================

@router.message(RegistrationStates.waiting_last_name)
async def handle_last_name(message: Message, state: FSMContext):
    """Обработка фамилии"""
    last_name = message.text.strip()
    if len(last_name) < 2:
        await message.answer("❌ Фамилия слишком короткая. Введите корректную фамилию:")
        return
    
    await state.update_data(last_name=last_name)
    await message.answer("📝 Введите ваше **ИМЯ**:")
    await state.set_state(RegistrationStates.waiting_first_name)

@router.message(RegistrationStates.waiting_first_name)
async def handle_first_name(message: Message, state: FSMContext):
    """Обработка имени"""
    first_name = message.text.strip()
    if len(first_name) < 2:
        await message.answer("❌ Имя слишком короткое. Введите корректное имя:")
        return
    
    await state.update_data(first_name=first_name)
    await message.answer("📝 Введите ваше **ОТЧЕСТВО**:")
    await state.set_state(RegistrationStates.waiting_middle_name)

@router.message(RegistrationStates.waiting_middle_name)
async def handle_middle_name(message: Message, state: FSMContext):
    """Обработка отчества"""
    middle_name = message.text.strip()
    if len(middle_name) < 2:
        await message.answer("❌ Отчество слишком короткое. Введите корректное отчество:")
        return
    
    await state.update_data(middle_name=middle_name)
    await message.answer(
        "🏢 **ВЫБЕРИТЕ ВАШУ ОРГАНИЗАЦИЮ:**",
        reply_markup=create_organizations_keyboard()
    )
    await state.set_state(RegistrationStates.waiting_organization)


@router.message(RegistrationStates.waiting_specialist_password)
async def handle_specialist_password(message: Message, state: FSMContext):
    """Обработка пароля специалиста"""
    password = message.text.strip()
    
    if password in SPECIALIST_PASSWORDS:
        await message.answer(
            "✅ **ПАРОЛЬ ПРИНЯТ**\n\n"
            "📝 Введите вашу **ФАМИЛИЮ**:"
        )
        await state.set_state(RegistrationStates.waiting_last_name)
    else:
        await message.answer(
            "❌ **НЕВЕРНЫЙ ПАРОЛЬ**\n\n"
            "Попробуйте снова или выберите другую роль.\n\n"
            "Введите пароль:"
        )

# ==================== ОБРАБОТЧИКИ РЕГИСТРАЦИИ ====================

@router.message(RegistrationStates.waiting_last_name)
async def handle_last_name(message: Message, state: FSMContext):
    """Обработка фамилии"""
    last_name = message.text.strip()
    if len(last_name) < 2:
        await message.answer("❌ Фамилия слишком короткая. Введите корректную фамилию:")
        return
    
    await state.update_data(last_name=last_name)
    await message.answer("📝 Введите ваше **ИМЯ**:")
    await state.set_state(RegistrationStates.waiting_first_name)

@router.message(RegistrationStates.waiting_first_name)
async def handle_first_name(message: Message, state: FSMContext):
    """Обработка имени"""
    first_name = message.text.strip()
    if len(first_name) < 2:
        await message.answer("❌ Имя слишком короткое. Введите корректное имя:")
        return
    
    await state.update_data(first_name=first_name)
    await message.answer("📝 Введите ваше **ОТЧЕСТВО**:")
    await state.set_state(RegistrationStates.waiting_middle_name)

@router.message(RegistrationStates.waiting_middle_name)
async def handle_middle_name(message: Message, state: FSMContext):
    """Обработка отчества"""
    middle_name = message.text.strip()
    if len(middle_name) < 2:
        await message.answer("❌ Отчество слишком короткое. Введите корректное отчество:")
        return
    
    await state.update_data(middle_name=middle_name)
    await message.answer(
        "🏢 **ВЫБЕРИТЕ ВАШУ ОРГАНИЗАЦИЮ:**",
        reply_markup=create_organizations_keyboard()
    )
    await state.set_state(RegistrationStates.waiting_organization)

@router.message(RegistrationStates.waiting_organization)
async def handle_organization(message: Message, state: FSMContext):
    """Обработка организации"""
    organization = message.text.strip()
    
    if organization not in ORGANIZATIONS:
        await message.answer(
            "❌ Пожалуйста, выберите организацию из предложенного списка:",
            reply_markup=create_organizations_keyboard()
        )
        return
    
    await state.update_data(organization=organization)
    
    # Получаем все данные
    data = await state.get_data()
    
    try:
        # Сохраняем пользователя в БД
        await Database.execute('''
            INSERT INTO users 
            (telegram_id, username, first_name, last_name, middle_name, organization, role)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        ''', (
            data['telegram_id'],
            data.get('username', ''),
            data['first_name'],
            data['last_name'],
            data['middle_name'],
            data['organization'],
            data['role']
        ))
        
        # ОБЯЗАТЕЛЬНО коммитим изменения!
        conn = await Database.get_connection()
        await conn.commit()
        
        # Получаем сохраненного пользователя
        user = await UserManager.get_user(data['telegram_id'])
        
        if not user:
            # Если пользователь не найден, показываем сообщение и просим начать заново
            await message.answer(
                "❌ **ОШИБКА РЕГИСТРАЦИИ**\n\n"
                "Пользователь не был сохранен в базе данных.\n"
                "Попробуйте снова командой /start",
                reply_markup=ReplyKeyboardRemove()
            )
            await state.clear()
            return
        
        # Показываем главное меню
        await show_main_menu(message, user)
        await state.clear()
        
    except Exception as e:
        logger.error(f"Ошибка регистрации: {e}", exc_info=True)
        await message.answer(
            f"❌ **ОШИБКА РЕГИСТРАЦИИ**\n\n"
            f"Произошла ошибка при сохранении данных: {str(e)[:100]}\n"
            f"Попробуйте снова командой /start"
        )
        await state.clear()

@router.message(AdminMarkerStates.waiting_admin_start_date)
async def handle_admin_start_date(message: Message, state: FSMContext):
    """Обработка ввода начальной даты"""
    if message.text == "❌ ОТМЕНА":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    try:
        from datetime import datetime
        start_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()
        await state.update_data(start_date=start_date)
        await message.answer(
            "Введите конечную дату в формате **ДД.ММ.ГГГГ**:",
            reply_markup=create_cancel_keyboard()
        )
        await state.set_state(AdminMarkerStates.waiting_admin_end_date)
    except ValueError:
        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")

@router.message(AdminMarkerStates.waiting_admin_end_date)
async def handle_admin_end_date(message: Message, state: FSMContext):
    """Обработка ввода конечной даты"""
    if message.text == "❌ ОТМЕНА":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    try:
        from datetime import datetime
        end_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()
        
        data = await state.get_data()
        start_date = data.get('start_date')
        
        if end_date < start_date:
            await message.answer("❌ Конечная дата должна быть позже начальной. Попробуйте снова:")
            return
        
        await state.update_data(end_date=end_date)
        await message.answer(
            "Выберите организацию для фильтрации (или 'Все'):",
            reply_markup=create_organizations_keyboard_with_all()
        )
        await state.set_state(AdminMarkerStates.waiting_organization_filter)
    except ValueError:
        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")

@router.message(AdminMarkerStates.waiting_organization_filter)
async def handle_organization_filter(message: Message, state: FSMContext):
    """Обработка выбора организации для фильтрации"""
    # Проверяем кнопку НАЗАД
    if message.text == "🔙 НАЗАД":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user and user["role"] == "admin":
            await message.answer(
                "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"
                "Выберите действие:",
                reply_markup=create_admin_stats_menu_keyboard()
            )
        return
    
    # Получаем выбранную организацию
    selected_text = message.text.strip()
    organization = None if selected_text == "Все организации" else selected_text
    
    # Получаем данные из состояния
    data = await state.get_data()
    start_date = data.get('start_date')
    end_date = data.get('end_date')
    email_report = data.get('email_report', False)
    
    await message.answer("📊 Генерация отчета...")
    
    try:
        # Определяем email получателя
        email_address = "shnyaka@eurotorg.by"  # Фиксированный email
        
        if email_report:
            # Режим отправки на почту
            excel_file, success = await generate_excel_report(
                start_date=start_date,
                end_date=end_date,
                organization=organization,
                recipient=email_address
            )
            
            if success:
                await message.answer(
                    f"✅ **Отчет отправлен на почту!**\n\n"
                    f"📧 Получатель: {email_address}\n"
                    f"📎 Файл: {os.path.basename(excel_file)}",
                    reply_markup=ReplyKeyboardMarkup(
                        keyboard=[[KeyboardButton(text="🔙 В МЕНЮ")]],
                        resize_keyboard=True
                    )
                )
            else:
                await message.answer(
                    f"❌ **Ошибка отправки отчета**\n\n"
                    f"Проверьте настройки почты в config.json",
                    reply_markup=ReplyKeyboardMarkup(
                        keyboard=[[KeyboardButton(text="🔙 В МЕНЮ")]],
                        resize_keyboard=True
                    )
                )
        else:
            # Режим просмотра (без отправки)
            excel_file, _ = await generate_excel_report(
                start_date=start_date,
                end_date=end_date,
                organization=organization
            )
            
            # Отправляем файл пользователю
            with open(excel_file, 'rb') as file:
                await message.answer_document(
                    types.BufferedInputFile(file.read(), filename=os.path.basename(excel_file)),
                    caption=f"📊 Отчет за {start_date.strftime('%d.%m.%Y')} - {end_date.strftime('%d.%m.%Y')}"
                )
            
            # Простая клавиатура с двумя кнопками
            keyboard = ReplyKeyboardMarkup(
                keyboard=[
                    [KeyboardButton(text="📧 ОТПРАВИТЬ НА ПОЧТУ")],
                    [KeyboardButton(text="🔙 В МЕНЮ")]
                ],
                resize_keyboard=True
            )
            
            await message.answer(
                "✅ Отчет сформирован! Хотите отправить его на почту?",
                reply_markup=keyboard
            )
            await state.update_data(excel_file_path=excel_file)
        
        # Очищаем состояние
        await state.clear()
        
    except Exception as e:
        logger.error(f"Ошибка генерации отчета: {e}")
        await message.answer(f"❌ Ошибка: {str(e)[:100]}")
        await state.clear()

@router.message(AdminMarkerStates.waiting_period_type)async def handle_period_type_selection(message: Message, state: FSMContext):    """Обработка выбора типа периода"""    if message.text == "🔙 НАЗАД":        await state.clear()        user = await UserManager.get_user(message.from_user.id)        if user and user["role"] == "admin":            await message.answer(                "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"                "Выберите действие:",                reply_markup=create_admin_stats_menu_keyboard()            )        return        # Получаем тип отчета из состояния (по умолчанию 'operations')    data = await state.get_data()    report_type = data.get('report_type', 'operations')        # Сохраняем тип отчета в состоянии    await state.update_data(report_type=report_type)        if message.text == "📊 ОТЧЕТ ЗА ВСЕ ВРЕМЯ":        # За все время        from datetime import date        start_date = date(2020, 1, 1)        end_date = date.today()                await state.update_data(start_date=start_date, end_date=end_date)        await message.answer(            "Выберите организацию для фильтрации (или 'Все'):",            reply_markup=create_organizations_keyboard_with_all()        )        await state.set_state(AdminMarkerStates.waiting_organization_filter)            elif message.text == "📅 ОТЧЕТ ЗА ПЕРИОД":        # Запросим даты        await message.answer(            "Введите начальную дату в формате **ДД.ММ.ГГГГ**:",            reply_markup=create_cancel_keyboard()        )        await state.set_state(AdminMarkerStates.waiting_admin_start_date)

@router.message(AdminMarkerStates.waiting_period_type)
async def handle_period_type_selection(message: Message, state: FSMContext):
    """Обработка выбора типа периода"""
    if message.text == "🔙 НАЗАД":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    if message.text == "📊 ОТЧЕТ ЗА ВСЕ ВРЕМЯ":
        # За все время
        from datetime import date
        await state.update_data(start_date=date(2020, 1, 1), end_date=date.today())
        await message.answer(
            "Выберите организацию для фильтрации (или 'Все'):",
            reply_markup=create_organizations_keyboard_with_all()
        )
        await state.set_state(AdminMarkerStates.waiting_organization_filter)
    elif message.text == "📅 ОТЧЕТ ЗА ПЕРИОД":
        # Запросим даты
        await message.answer(
            "Введите начальную дату в формате **ДД.ММ.ГГГГ**:",
            reply_markup=create_cancel_keyboard()
        )
        await state.set_state(AdminMarkerStates.waiting_admin_start_date)

async def send_email_with_report(filepath: str, recipient: str) -> bool:
    """Отправляет отчет по email в формате Excel или HTML."""
    try:
        logger.info(f"📧 НАЧАЛО отправки отчета: {filepath} на {recipient}")                # Проверяем существует ли файл        if not os.path.exists(filepath):            logger.error(f"❌ Файл не найден: {filepath}")            logger.error(f"❌ Текущая директория: {os.getcwd()}")            # Проверяем разные возможные папки            if os.path.exists("uch_reports"):                logger.error(f"❌ Файлы в uch_reports: {os.listdir('uch_reports')}")            if os.path.exists("excel_reports"):                logger.error(f"❌ Файлы в excel_reports: {os.listdir('excel_reports')}")            return False
            
        email_settings = config.get("email_settings", EMAIL_SETTINGS)
        sender_email = email_settings.get("email")
        sender_password = email_settings.get("password")
        
        logger.info(f"📧 Настройки почты: email={sender_email}, пароль={'установлен' if sender_password else 'НЕТ'}")
        
        if not sender_email or not sender_password:
            logger.error("❌ Не указаны настройки почты в config.json")
            return False
        
        # Получаем имя файла без пути
        filename = os.path.basename(filepath)
        logger.info(f"📧 Имя файла: {filename}")
        
        # Определяем тип отчета из имени файла
        if "report_" in filename.lower():
            report_type = "Операции маркировки"
        elif "uch1" in filename.lower():
            report_type = "Участок 1"
        elif "uch2" in filename.lower():
            report_type = "Участок 2"
        elif "total" in filename.lower():
            report_type = "Сводный"
        else:
            report_type = "Отчет по операциям"
        
        logger.info(f"📧 Тип отчета: {report_type}")
        
        # Создаем письмо
        msg = MIMEMultipart()
        msg['From'] = sender_email
        msg['To'] = recipient
        msg['Subject'] = f"Отчет маркировки {report_type} от {datetime.now().strftime('%d.%m.%Y %H:%M')}"
        
        # Текст письма (упрощенный)
        body = f"""Отчет маркировки {report_type}
        
        Файл: {filename}
        Дата: {datetime.now().strftime('%d.%m.%Y %H:%M')}
        
        Это письмо сгенерировано автоматически."""
        
        msg.attach(MIMEText(body, 'plain'))
        
        # Прикрепление файла
        logger.info(f"📧 Прикрепляю файл: {filename}")
        with open(filepath, "rb") as attachment:
            part = MIMEBase("application", "octet-stream")
            part.set_payload(attachment.read())
        
        encoders.encode_base64(part)
        
        # Устанавливаем заголовки
        part.add_header(
            "Content-Disposition",
            f"attachment; filename={filename}",
        )
        
        msg.attach(part)
        
        # Отправка через SMTP
        logger.info(f"📧 Пытаюсь подключиться к SMTP Gmail...")
        try:
            # Попробуем разные порты и методы
            try:
                # Способ 1: SMTP_SSL с портом 465
                logger.info("📧 Пробую SMTP_SSL порт 465...")
                with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30) as server:
                    logger.info("📧 Подключение успешно, авторизуюсь...")
                    server.login(sender_email, sender_password)
                    logger.info("📧 Авторизация успешна, отправляю письмо...")
                    server.send_message(msg)
                    logger.info(f"✅ Письмо успешно отправлено на {recipient}")
                    return True
                    
            except Exception as e1:
                logger.warning(f"⚠️ Способ 1 не сработал: {e1}")
                
                # Способ 2: STARTTLS с портом 587
                logger.info("📧 Пробую STARTTLS порт 587...")
                with smtplib.SMTP("smtp.gmail.com", 587, timeout=30) as server:
                    logger.info("📧 Подключение успешно, начинаю TLS...")
                    server.starttls()
                    logger.info("📧 TLS успешно, авторизуюсь...")
                    server.login(sender_email, sender_password)
                    logger.info("📧 Авторизация успешна, отправляю письмо...")
                    server.send_message(msg)
                    logger.info(f"✅ Письмо успешно отправлено на {recipient}")
                    return True
                    
        except smtplib.SMTPAuthenticationError as auth_error:
            logger.error(f"❌ Ошибка авторизации: {auth_error}")
            logger.error("Проверьте:")
            logger.error("1. Правильность email: psppdbot@gmail.com")
            logger.error("2. Используйте пароль приложения, а не основной пароль")
            logger.error("3. Включите двухфакторную аутентификацию в Google аккаунте")
            return False
            
        except smtplib.SMTPException as smtp_error:
            logger.error(f"❌ Ошибка SMTP: {smtp_error}")
            return False
            
        except Exception as e:
            logger.error(f"❌ Неизвестная ошибка при отправке: {e}", exc_info=True)
            return False
        
    except Exception as e:
        logger.error(f"❌ Критическая ошибка в send_email_with_report: {e}", exc_info=True)
        return False

@router.message(AdminMarkerStates.waiting_admin_start_date)
async def handle_admin_start_date(message: Message, state: FSMContext):
    """Обработка ввода начальной даты"""
    if message.text == "❌ ОТМЕНА":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    try:
        from datetime import datetime
        start_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()
        await state.update_data(start_date=start_date)
        await message.answer(
            "Введите конечную дату в формате **ДД.ММ.ГГГГ**:",
            reply_markup=create_cancel_keyboard()
        )
        await state.set_state(AdminMarkerStates.waiting_admin_end_date)
    except ValueError:
        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")

@router.message(AdminMarkerStates.waiting_admin_end_date)
async def handle_admin_end_date(message: Message, state: FSMContext):
    """Обработка ввода конечной даты"""
    if message.text == "❌ ОТМЕНА":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    try:
        from datetime import datetime
        end_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()
        
        data = await state.get_data()
        start_date = data.get('start_date')
        
        if end_date < start_date:
            await message.answer("❌ Конечная дата должна быть позже начальной. Попробуйте снова:")
            return
        
        await state.update_data(end_date=end_date)
        await message.answer(
            "Выберите организацию для фильтрации (или 'Все'):",
            reply_markup=create_organizations_keyboard_with_all()
        )
        await state.set_state(AdminMarkerStates.waiting_organization_filter)
    except ValueError:
        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")

@router.message(AdminMarkerStates.waiting_organization_filter)async def handle_organization_filter(message: Message, state: FSMContext):    """Обработка выбора организации для фильтрации"""    # Проверяем кнопку НАЗАД    if message.text == "🔙 НАЗАД":        await state.clear()        user = await UserManager.get_user(message.from_user.id)        if user and user["role"] == "admin":            await message.answer(                "📈 **МЕНЮ СТАТИСТИКИ (АДМИНИСТРАТОР)**\n\n"                "Выберите действие:",                reply_markup=create_admin_stats_menu_keyboard()            )        return        # Получаем выбранную организацию    selected_text = message.text.strip()    organization = None if selected_text == "Все организации" else selected_text        # Получаем данные из состояния    data = await state.get_data()    start_date = data.get('start_date')    end_date = data.get('end_date')    report_type = data.get('report_type', 'operations')  # operations или employees        await message.answer("📊 Генерация отчета...")        try:        if report_type == "employees":            # Генерация ОТЧЕТА ПО СОТРУДНИКАМ            excel_file = await generate_employee_excel_report(                start_date=start_date,                end_date=end_date,                organization=organization            )            report_name = "Отчет по сотрудникам"        else:            # Генерация ПОЛНОГО ОТЧЕТА ПО ОПЕРАЦИЯМ            excel_file, _ = await generate_excel_report(                start_date=start_date,                end_date=end_date,                organization=organization            )            report_name = "Полный отчет по операциям"                # Отправляем файл пользователю        with open(excel_file, 'rb') as file:            await message.answer_document(                types.BufferedInputFile(file.read(), filename=os.path.basename(excel_file)),                caption=f"📊 {report_name}\nПериод: {start_date.strftime('%d.%m.%Y')} - {end_date.strftime('%d.%m.%Y')}"            )                # Простая клавиатура с двумя кнопками        keyboard = ReplyKeyboardMarkup(            keyboard=[                [KeyboardButton(text="📧 ОТПРАВИТЬ НА ПОЧТУ")],                [KeyboardButton(text="🔙 В МЕНЮ")]            ],            resize_keyboard=True        )                await message.answer(            "✅ Отчет сформирован! Хотите отправить его на почту?",            reply_markup=keyboard        )        await state.update_data(excel_file_path=excel_file)                # Очищаем состояние        await state.clear()            except Exception as e:        logger.error(f"Ошибка генерации отчета: {e}")        await message.answer(f"❌ Ошибка: {str(e)[:100]}")        await state.clear()

# ==================== ОБРАБОТЧИКИ ОТЧЕТОВ ====================

@router.message(F.text == "📊 СВОДНЫЙ ОТЧЕТ")async def handle_total_report(message: Message, state: FSMContext):    """Обработка сводного отчета"""    await message.answer("📊 Получение сводного отчета...")        try:        total_stats = await CSVReportManager.get_total_stats()                if not total_stats or total_stats['total_positions'] == 0:            await message.answer("❌ Отчеты пока не загружены")            return                text = "📊 **СВОДНЫЙ ОТЧЕТ**\n\n"                # Общая информация        text += f"📦 Уникальных позиций: **{total_stats['total_positions']:,}**\n".replace(',', ' ')        text += f"📊 Общее количество: **{total_stats['total_quantity']:,}**\n\n".replace(',', ' ')                # Участок 1        uch1 = total_stats.get('uch1', {})        if uch1:            text += "**📈 УЧАСТОК 1:**\n"            text += f"• Уникальных позиций: {uch1.get('total_positions', 0):,}\n".replace(',', ' ')            text += f"• Количество: {uch1.get('total_quantity', 0):,}\n".replace(',', ' ')            text += f"• Промо позиции: {uch1.get('promo_positions', 0)}\n"            text += f"• Сумма по промо: {uch1.get('promo_quantity', 0):,}\n\n".replace(',', ' ')                # Участок 2        uch2 = total_stats.get('uch2', {})        if uch2:            text += "**📉 УЧАСТОК 2:**\n"            text += f"• Уникальных позиций: {uch2.get('total_positions', 0):,}\n".replace(',', ' ')            text += f"• Количество: {uch2.get('total_quantity', 0):,}\n".replace(',', ' ')            text += f"• Промо позиции: {uch2.get('promo_positions', 0)}\n"            text += f"• Сумма по промо: {uch2.get('promo_quantity', 0):,}\n\n".replace(',', ' ')                # Итоговая информация о промо        total_promo_positions = uch1.get('promo_positions', 0) + uch2.get('promo_positions', 0)        total_promo_quantity = uch1.get('promo_quantity', 0) + uch2.get('promo_quantity', 0)                text += f"🎯 **ИТОГО ПО ПРОМО:**\n"        text += f"• Позиций: {total_promo_positions}\n"        text += f"• Сумма: {total_promo_quantity:,}\n\n".replace(',', ' ')                # Информация о последнем обновлении (убрана)        # text += f"🔄 **Обновлено:** Уч.1: {format_time_for_display(uch1['last_update'])}, Уч.2: {format_time_for_display(uch2['last_update'])}\n"                # Статус почты (убрана)        # text += f"📧 **Почта:** Не проверялась"                # Создаем клавиатуру с одной кнопкой детализации        builder = InlineKeyboardBuilder()        builder.button(text="📋 Детализация", callback_data="summary_details")        builder.adjust(1)                await message.answer(text, reply_markup=builder.as_markup())            except Exception as e:        logger.error(f"Ошибка сводного отчета: {e}")        await message.answer("❌ Ошибка при получении отчета")

@router.message(F.text == "📈 УЧАСТОК 1")async def handle_uch1_report(message: Message, state: FSMContext):    """Обработка отчета участка 1"""    await message.answer("📈 Получение отчета по участку 1...")        try:        stats = await CSVReportManager.get_uch1_stats()                if not stats or stats.get('total_positions', 0) == 0:            await message.answer("❌ Отчет для Участка 1 не найден или пуст")            return                text = "📊 **ОТЧЕТ: УЧАСТОК 1**\n\n"        text += f"📦 Уникальных позиций: **{stats['total_positions']:,}**\n".replace(',', ' ')        text += f"📊 Общее количество: **{stats['total_quantity']:,}**\n\n".replace(',', ' ')                # Добавляем информацию о промо товарах        text += f"🎯 **Промо позиции:** {stats.get('promo_positions', 0)}\n"        text += f"📊 **Сумма по промо:** {stats.get('promo_quantity', 0):,}\n\n".replace(',', ' ')                # Создаем клавиатуру только с кнопкой детализации        builder = InlineKeyboardBuilder()        builder.button(text="📋 Детализация", callback_data="details_uch1")        builder.adjust(1)                await message.answer(text, reply_markup=builder.as_markup())            except Exception as e:        logger.error(f"Ошибка отчета Участок 1: {e}", exc_info=True)        await message.answer("❌ Ошибка при получении отчета")

@router.message(F.text == "📉 УЧАСТОК 2")async def handle_uch2_report(message: Message, state: FSMContext):    """Обработка отчета участка 2"""    await message.answer("📉 Получение отчета по участку 2...")        try:        stats = await CSVReportManager.get_uch2_stats()                if not stats or stats.get('total_positions', 0) == 0:            await message.answer("❌ Отчет для Участка 2 не найден или пуст")            return                text = "📊 **ОТЧЕТ: УЧАСТОК 2**\n\n"        text += f"📦 Уникальных позиций: **{stats['total_positions']:,}**\n".replace(',', ' ')        text += f"📊 Общее количество: **{stats['total_quantity']:,}**\n\n".replace(',', ' ')                # Добавляем информацию о промо товарах        text += f"🎯 **Промо позиции:** {stats.get('promo_positions', 0)}\n"        text += f"📊 **Сумма по промо:** {stats.get('promo_quantity', 0):,}\n\n".replace(',', ' ')                # Создаем клавиатуру с кнопкой детализации        builder = InlineKeyboardBuilder()        builder.button(text="📋 Детализация", callback_data="details_uch2")        builder.adjust(1)                await message.answer(text, reply_markup=builder.as_markup())            except Exception as e:        logger.error(f"Ошибка отчета Участок 2: {e}", exc_info=True)        await message.answer("❌ Ошибка при получении отчета")

@router.message(F.text == "📧 ПРОВЕРИТЬ ПОЧТУ")
async def handle_check_email_button(message: Message):
    """Обработка проверки почты"""
    await message.answer("📧 Проверяю почту на наличие отчетов и характеристик...")
    
    try:
        result = await EmailManager.check_all_emails()
        
        if result["status"] == "success":
            status_message = result["message"]
            DataCache.update_email_status(status_message, datetime.now(), "all")
            
            await message.answer(f"✅ {status_message}")
            
            # Если есть обработанные отчеты, показываем статистику
            reports_results = result.get("reports_results", {})
            if reports_results:
                total_stats = await CSVReportManager.get_total_stats()
                if total_stats:
                    text = "📊 **ОБНОВЛЕННАЯ СТАТИСТИКА**\n\n"
                    text += f"📦 Всего позиций: **{total_stats['total_positions']:,}**\n".replace(',', ' ')
                    text += f"📊 Общее количество: **{total_stats['total_quantity']:,}**\n\n".replace(',', ' ')
                    
                    uch1 = total_stats.get('uch1', {})
                    if uch1:
                        text += "**📈 УЧАСТОК 1:**\n"
                        text += f"• Позиций: {uch1.get('total_positions', 0):,}\n".replace(',', ' ')
                        text += f"• Количество: {uch1.get('total_quantity', 0):,}\n".replace(',', ' ')                  
                    uch2 = total_stats.get('uch2', {})
                    if uch2:
                        text += "**📉 УЧАСТОК 2:**\n"
                        text += f"• Позиций: {uch2.get('total_positions', 0):,}\n".replace(',', ' ')
                        text += f"• Количество: {uch2.get('total_quantity', 0):,}\n\n".replace(',', ' ')
                    
                    await message.answer(text)
            
            # Если есть обработанные характеристики, показываем статистику БД
            specs_results = result.get("specs_results", {})
            if specs_results:
                db_stats = await ProductManager.get_database_stats()
                if db_stats:
                    text = "📦 **СТАТИСТИКА БАЗЫ ТОВАРОВ**\n\n"
                    text += f"📦 Товаров в базе: **{db_stats['product_count']}**\n"
                    text += f"🔗 Сборок в базе: **{db_stats['assembly_count']}**\n"
                    
                    if db_stats['last_update']:
                        update_time = format_time_for_display(db_stats['last_update'])
                        text += f"🕐 Последнее обновление: {update_time}\n"
                    
                    await message.answer(text)
        else:
            await message.answer(f"❌ {result['message']}")
            
    except Exception as e:
        logger.error(f"Ошибка проверки почты: {e}")
        await message.answer("❌ Ошибка при проверке почты")

@router.message(F.text == "🔄 ОБНОВИТЬ ОТЧЕТЫ")
async def handle_reload_reports_button(message: Message):
    """Обработка обновления отчетов из БД"""
    await message.answer("🔄 **ОБНОВЛЕНИЕ СТАТИСТИКИ ИЗ БД**\n\nЗагружаю данные...")
    
    try:
        # Получаем статистику из БД
        total_stats = await CSVReportManager.get_total_stats()
        
        if not total_stats or total_stats.get('total_positions', 0) == 0:
            await message.answer("❌ Нет данных в базе данных")
            return
        
        text = "✅ **СТАТИСТИКА ОБНОВЛЕНА**\n\n"
        
        # Общая информация
        text += f"📦 Всего позиций: **{total_stats['total_positions']:,}**\n".replace(',', ' ')
        text += f"📊 Общее количество: **{total_stats['total_quantity']:,}**\n\n".replace(',', ' ')
        
        # Участок 1
        uch1 = total_stats.get('uch1', {})
        if uch1:
            text += "**📈 УЧАСТОК 1:**\n"
            text += f"• Позиций: {uch1.get('total_positions', 0):,}\n".replace(',', ' ')
            text += f"• Количество: {uch1.get('total_quantity', 0):,}\n".replace(',', ' ')
        
        # Участок 2
        uch2 = total_stats.get('uch2', {})
        if uch2:
            text += "**📉 УЧАСТОК 2:**\n"
            text += f"• Позиций: {uch2.get('total_positions', 0):,}\n".replace(',', ' ')
            text += f"• Количество: {uch2.get('total_quantity', 0):,}\n\n".replace(',', ' ')
        
        # Информация о последнем обновлении
        last_updates = []
        if uch1 and uch1.get('last_update'):
            last_updates.append(f"Уч.1: {format_time_for_display(uch1['last_update'])}")
        if uch2 and uch2.get('last_update'):
            last_updates.append(f"Уч.2: {format_time_for_display(uch2['last_update'])}")
        
        if last_updates:
            text += f"🔄 **Обновлено:** {', '.join(last_updates)}\n"
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка обновления отчетов: {e}")
        await message.answer("❌ Ошибка при обновлении статистики")

# ==================== ОБРАБОТЧИКИ ТОВАРОВ ====================

@router.message(F.text == "🔍 ПОИСК ТОВАРА")
async def handle_product_search(message: Message, state: FSMContext):
    """Обработка поиска товара"""
    await message.answer(
        "🔍 **ПОИСК ТОВАРА**\n\n"
        "Введите код товара или часть названия для поиска:",
        reply_markup=create_back_keyboard()
    )
    await state.set_state(ProductStates.waiting_product_search)

@router.message(ProductStates.waiting_product_search)
async def handle_product_search_query(message: Message, state: FSMContext):
    """Обработка запроса поиска товара"""
    # ДОБАВЬТЕ ПРОВЕРКУ
    if not message.text:
        await message.answer("❌ Сообщение не содержит текста")
        return
    
    if message.text == "🔙 НАЗАД":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await message.answer(
                "📦 **БАЗА ТОВАРОВ**\n\n"
                "Выберите действие:",
                reply_markup=create_products_menu_keyboard()
            )
        return
    
    search_term = message.text.strip()
    
    if len(search_term) < 2:
        await message.answer("❌ Слишком короткий поисковый запрос. Минимум 2 символа.")
        return
    
    await message.answer(f"🔍 Ищу товары по запросу: {search_term}")
    
    try:
        products = await ProductManager.search_products(search_term)
        
        if not products:
            await message.answer(
                "❌ Товары не найдены.\n\n"
                "Попробуйте другой запрос или введите код товара:",
                reply_markup=create_back_keyboard()
            )
            return
        
        # Если нашли точный код товара
        if len(products) == 1 and products[0]['product_code'] == search_term:
            await show_product_details(message, products[0]['product_code'], state)
            await state.clear()
            return
        
        # Показываем список найденных товаров
        text = f"📦 **НАЙДЕНО ТОВАРОВ: {len(products)}**\n\n"
        
        for i, product in enumerate(products[:10], 1):
            text += f"{i}. **{product['product_code']}** - {product['name'][:50]}"
            if len(product['name']) > 50:
                text += "..."
            text += "\n"
            if product['quantity']:
                text += f"   📦 Кол-во: {product['quantity']}"
            if product['unit_weight']:
                text += f" | ⚖️ Вес: {product['unit_weight']} кг\n"
            text += "\n"
        
        if len(products) > 10:
            text += f"\n... и еще {len(products) - 10} товаров\n"
        
        text += "\nДля просмотра введите точный код товара:"
        
        await message.answer(text, reply_markup=create_back_keyboard())
        
        # Сохраняем результаты поиска в состоянии
        await state.update_data(search_results=products[:20])
        
    except Exception as e:
        logger.error(f"Ошибка поиска товаров: {e}")
        await message.answer("❌ Ошибка при поиске товаров.")

async def show_product_details(message: Message, product_code: str, state: FSMContext = None):
    """Показать детали товара"""
    try:
        product = await ProductManager.get_product_by_code(product_code)
        
        if not product:
            await message.answer(f"❌ Товар с кодом **{product_code}** не найден.")
            return
        
        text = f"📦 **ТОВАР: {product['product_code']}**\n\n"
        text += f"📝 **Наименование:** {product['name']}\n"
        
        if product['quantity']:
            text += f"📦 **Количество:** {product['quantity']}\n"
        
        if product['unit_weight']:
            text += f"⚖️ **Вес единицы:** {product['unit_weight']} кг\n"
        
        if product['secondary_packing']:
            text += f"📦 **Гр. упаковка 2-го ур.:** {product['secondary_packing']}\n"
        
        if product['sticker_35_plus']:
            text += f"🏷️ **Стикер (35+):** {product['sticker_35_plus']}\n"
        
        if product['sticker_35_minus_or_ukz']:
            text += f"🏷️ **Стикер (35-) или УКЗ:** {product['sticker_35_minus_or_ukz']}\n"
        
        if product['aggregation']:
            text += f"🔗 **Агрегация:** {product['aggregation']}\n"
        
        if product['flowers']:
            text += f"🌸 **Цветы:** {product['flowers']}\n"
        
        text += f"🍷 **Алкоголь:** {'Да' if product['alcohol'] else 'Нет'}\n"
        
        if product['ukz']:
            text += f"🏷️ **УКЗ:** {product['ukz']}\n"
        
        text += f"✅ **Только УКЗ:** {'Да' if product['only_ukz'] else 'Нет'}\n"
        
        if product['coefficient'] and product['coefficient'] != 1.0:
            text += f"📊 **Коэффициент:** {product['coefficient']}\n"
        
        if product['created_at']:
            created = format_time_for_display(product['created_at'])
            text += f"\n📅 Создан: {created}\n"
        
        if product['updated_at'] and product['updated_at'] != product['created_at']:
            updated = format_time_for_display(product['updated_at'])
            text += f"✏️ Обновлен: {updated}\n"
        
        # Сохраняем код товара для дальнейших действий
        if state:
            await state.update_data(current_product=product_code)
        
        await message.answer(
            text,
            reply_markup=create_product_actions_keyboard()
        )
        
    except Exception as e:
        logger.error(f"Ошибка показа товара: {e}")
        await message.answer("❌ Ошибка при получении информации о товаре.")

@router.message(F.text == "📋 ПОДРОБНО")
async def handle_product_details_button(message: Message, state: FSMContext):
    """Обработка кнопки подробной информации"""
    # Сначала пробуем получить товар из последнего поиска
    data = await state.get_data()
    
    if 'current_product' in data:
        product_code = data['current_product']
        await show_product_details(message, product_code, state)
    else:
        # Если товар не выбран, просим ввести код
        await message.answer(
            "🔍 **ВЫБОР ТОВАРА**\n\n"
            "Введите код товара для просмотра подробной информации:",
            reply_markup=create_back_keyboard()
        )
        await state.set_state(ProductStates.waiting_product_code)

@router.message(F.text == "📦 ПОИСК СБОРКИ")
async def handle_assembly_search(message: Message, state: FSMContext):
    """Обработка поиска сборки"""
    await message.answer(
        "🔍 **ПОИСК СБОРКИ**\n\n"
        "Введите код сборки:",
        reply_markup=create_back_keyboard()
    )
    await state.set_state(ProductStates.waiting_assembly_code)

@router.message(ProductStates.waiting_assembly_code)
async def handle_assembly_search_query(message: Message, state: FSMContext):
    """Обработка запроса поиска сборки"""
    if not message.text:
        await message.answer("❌ Сообщение не содержит текста")
        return
    
    assembly_code = message.text.strip()
    
    await message.answer(f"🔍 Ищу сборку: {assembly_code}")
    
    try:
        assembly_info = await ProductManager.get_assembly_info(assembly_code)
        
        if not assembly_info:
            await message.answer(
                f"❌ Сборка **{assembly_code}** не найдена.\n\n"
                "Попробуйте другой код сборки:",
                reply_markup=create_back_keyboard()
            )
            return
        
        # Формируем информацию о сборке
        text = f"📦 **СБОРКА: {assembly_info['assembly_code']}**\n\n"
        text += f"📊 Всего товаров: {len(assembly_info['products'])}\n"
        text += f"📦 Общее количество: {assembly_info['total_quantity']}\n"
        
        if assembly_info['total_weight'] > 0:
            text += f"⚖️ Общий вес: {assembly_info['total_weight']:.2f} кг\n"
        
        text += "\n**Состав сборки:**\n"
        
        for i, product in enumerate(assembly_info['products'], 1):
            text += f"\n{i}. **{product['product_code']}** - {product['product_name'][:40]}"
            if len(product['product_name']) > 40:
                text += "..."
            text += f"\n   📦 Кол-во: {product['quantity']}"
            if product['quantity_in_package'] and product['quantity_in_package'] != 1:
                text += f" (в упаковке: {product['quantity_in_package']})"
            if product['unit_weight']:
                text += f" | ⚖️ Вес: {product['unit_weight']} кг"
            if product['secondary_packing']:
                text += f" | 📦 {product['secondary_packing']}"
        
        await message.answer(text, reply_markup=create_back_keyboard())
        
    except Exception as e:
        logger.error(f"Ошибка поиска сборки: {e}")
        await message.answer("❌ Ошибка при поиске сборки.")

@router.message(F.text == "📤 ЗАГРУЗИТЬ ХАРАКТЕРИСТИКИ")
async def handle_upload_specs(message: Message):
    """Обработка загрузки характеристик"""
    await message.answer(
        "📤 **ЗАГРУЗКА ХАРАКТЕРИСТИК ТОВАРОВ**\n\n"
        "Для загрузки характеристик отправьте CSV файл на почту:\n"
        "📧 **psppdbot@gmail.com**\n\n"
        "**Формат файла:**\n"
        "**Лист1 (Характеристики товаров):**\n"
        "• Код товара, Наименование, Кол-во, Вес ед., Гр. упаковка 2-го ур.\n"
        "• Стикер (35+), Стикер (35-) или УКЗ, Агрегация, Цветы\n"
        "• Алкоголь, УКЗ, Только УКЗ, Коэф.\n\n"
        "**Лист2 (Коды сборок):**\n"
        "• Код сборки, Код товара, Наименование, Кол-во, кол-во в упаковке\n\n"
        "Бот автоматически проверит почту и обработает файл.\n"
        "Дубликаты записей не добавляются в базу данных."
    )

@router.message(F.text == "📊 СТАТИСТИКА БАЗЫ")
async def handle_database_stats(message: Message):
    """Обработка статистики базы данных"""
    try:
        stats = await ProductManager.get_database_stats()
        
        text = "📊 **СТАТИСТИКА БАЗЫ ДАННЫХ**\n\n"
        text += f"📦 Товаров в базе: **{stats['product_count']}**\n"
        text += f"🔗 Сборок в базе: **{stats['assembly_count']}**\n"
        
        if stats['last_update']:
            update_time = format_time_for_display(stats['last_update'])
            text += f"🕐 Последнее обновление: {update_time}\n"
        
        if stats['last_file'] and stats['last_file']['name']:
            file_time = format_time_for_display(stats['last_file']['date'])
            text += f"📄 Последний файл: {stats['last_file']['name']}\n"
            text += f"📅 Загружен: {file_time}\n"
        
        text += f"\n📧 Статус характеристик: {DataCache.get_specs_status()}"
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка получения статистики БД: {e}")
        await message.answer("❌ Ошибка при получении статистики базы данных.")

@router.message(F.text == "✏️ РЕДАКТИРОВАТЬ")
async def handle_product_edit(message: Message, state: FSMContext):
    """Обработка редактирования товара"""
    data = await state.get_data()
    
    if 'current_product' not in data:
        # Если товар не выбран, просим ввести код
        await message.answer(
            "🔍 **ВЫБОР ТОВАРА ДЛЯ РЕДАКТИРОВАНИЯ**\n\n"
            "Введите код товара для редактирования:",
            reply_markup=create_back_keyboard()
        )
        await state.set_state(ProductStates.waiting_product_code)
        await state.update_data(edit_mode=True)  # Флаг режима редактирования
        return
    
    product_code = data['current_product']
    await process_product_edit(message, product_code, state)

async def process_product_edit(message: Message, product_code: str, state: FSMContext):
    """Процесс редактирования товара"""
    product = await ProductManager.get_product_by_code(product_code)
    
    if not product:
        await message.answer("❌ Товар не найден.")
        return
    
    await message.answer(
        f"✏️ **РЕДАКТИРОВАНИЕ ТОВАРА**\n\n"
        f"Код товара: **{product_code}**\n"
        f"Наименование: {product['name']}\n\n"
        f"Выберите поле для редактирования:",
        reply_markup=create_product_edit_keyboard()
    )
    await state.set_state(ProductStates.waiting_product_edit_field)

@router.message(ProductStates.waiting_product_edit_field)
async def handle_product_edit_field(message: Message, state: FSMContext):
    """Обработка выбора поля для редактирования"""
    field_mapping = {
        "📝 НАИМЕНОВАНИЕ": "name",
        "📦 КОЛИЧЕСТВО": "quantity",
        "⚖️ ВЕС ЕД.": "unit_weight",
        "📦 УПАКОВКА 2-ГО УР.": "secondary_packing",
        "🏷️ СТИКЕР 35+": "sticker_35_plus",
        "🏷️ СТИКЕР 35- ИЛИ УКЗ": "sticker_35_minus_or_ukz",
        "🔗 АГРЕГАЦИЯ": "aggregation",
        "🌸 ЦВЕТЫ": "flowers",
        "🍷 АЛКОГОЛЬ": "alcohol",
        "🏷️ УКЗ": "ukz",
        "✅ ТОЛЬКО УКЗ": "only_ukz",
        "📊 КОЭФФИЦИЕНТ": "coefficient",
        "🔙 НАЗАД": "back"
    }
    
    field_text = message.text
    
    if field_text not in field_mapping:
        await message.answer("❌ Выберите поле из списка:")
        return
    
    if field_text == "🔙 НАЗАД":
        data = await state.get_data()
        if 'current_product' in data:
            await show_product_details(message, data['current_product'], state)
        else:
            await state.clear()
            user = await UserManager.get_user(message.from_user.id)
            if user:
                await message.answer(
                    "📦 **БАЗА ТОВАРОВ**\n\n"
                    "Выберите действие:",
                    reply_markup=create_products_menu_keyboard()
                )
        return
    
    field_name = field_mapping[field_text]
    
    # Сохраняем выбранное поле
    await state.update_data(editing_field=field_name)
    
    # Запрашиваем новое значение
    field_prompts = {
        "name": "Введите новое наименование товара:",
        "quantity": "Введите новое количество (целое число):",
        "unit_weight": "Введите новый вес единицы (число с точкой):",
        "secondary_packing": "Введите новую групповую упаковку 2-го уровня:",
        "sticker_35_plus": "Введите новый стикер (35+):",
        "sticker_35_minus_or_ukz": "Введите новый стикер (35-) или УКЗ:",
        "aggregation": "Введите новую агрегацию:",
        "flowers": "Введите новые цветы:",
        "alcohol": "Алкоголь? (да/нет):",
        "ukz": "Введите новый УКЗ:",
        "only_ukz": "Только УКЗ? (да/нет):",
        "coefficient": "Введите новый коэффициент (число с точкой):"
    }
    
    await message.answer(field_prompts.get(field_name, "Введите новое значение:"))
    await state.set_state(ProductStates.waiting_product_edit_value)

@router.message(ProductStates.waiting_product_edit_value)async def handle_product_edit_value(message: Message, state: FSMContext):    """Обработка ввода нового значения с перерасчетом операций"""    new_value = message.text.strip()    data = await state.get_data()        if 'current_product' not in data or 'editing_field' not in data:        await message.answer("❌ Ошибка данных.")        await state.clear()        return        product_code = data['current_product']    field_name = data['editing_field']        try:        # Преобразуем значение в нужный тип        if field_name == "quantity":            new_value_clean = CSVProcessor.clean_value(new_value, 'int')        elif field_name in ["unit_weight", "coefficient"]:            new_value_clean = CSVProcessor.clean_value(new_value, 'float')        elif field_name in ["alcohol", "only_ukz"]:            new_value_clean = CSVProcessor.clean_value(new_value, 'bool')        else:            new_value_clean = CSVProcessor.clean_value(new_value, 'string')                # Сохраняем старое значение коэффициента для проверки изменений        old_product = await ProductManager.get_product_by_code(product_code)        old_coefficient = old_product.get('coefficient', 1.0) if old_product else 1.0                # Обновляем поле в БД        field_mapping = {            "name": "name = ?",            "quantity": "quantity = ?",            "unit_weight": "unit_weight = ?",            "secondary_packing": "secondary_packing = ?",            "sticker_35_plus": "sticker_35_plus = ?",            "sticker_35_minus_or_ukz": "sticker_35_minus_or_ukz = ?",            "aggregation": "aggregation = ?",            "flowers": "flowers = ?",            "alcohol": "alcohol = ?",            "ukz": "ukz = ?",            "only_ukz": "only_ukz = ?",            "coefficient": "coefficient = ?"        }                if field_name in field_mapping:            await Database.execute(                f"UPDATE product_properties SET {field_mapping[field_name]}, updated_at = CURRENT_TIMESTAMP WHERE product_code = ?",                (new_value_clean, product_code)            )                # Проверяем, нужно ли делать перерасчет операций        need_recalculation = False                # Перерасчет нужен если изменились эти поля:        if field_name == "coefficient":            try:                new_coefficient = float(new_value_clean)                if new_coefficient != float(old_coefficient):                    need_recalculation = True                    logger.info(f"Коэффициент изменился с {old_coefficient} на {new_coefficient}, нужен перерасчет")            except:                pass                if field_name in ["name", "alcohol", "ukz", "only_ukz"]:            need_recalculation = True            logger.info(f"Изменено поле {field_name}, нужен перерасчет")                # Выполняем перерасчет если нужно        if need_recalculation:            await message.answer("🔄 Выполняется перерасчет операций маркировщиков...")                        # Теперь этот метод доступен!            success = await ProductManager.recalculate_marker_operations(product_code)                        if success:                await message.answer(f"✅ Поле успешно обновлено и операции пересчитаны!")            else:                await message.answer(f"✅ Поле обновлено, но при перерасчете операций возникли ошибки")        else:            await message.answer(f"✅ Поле успешно обновлено!")                # Показываем обновленный товар        await show_product_details(message, product_code, state)                await state.clear()            except Exception as e:        logger.error(f"Ошибка обновления товара: {e}")        await message.answer(f"❌ Ошибка при обновлении: {e}")

# ==================== ОБРАБОТЧИКИ НАСТРОЕК ====================

@router.message(F.text == "📧 НАСТРОЙКИ ПОЧТЫ")
async def handle_email_settings(message: Message):
    """Обработка настроек почты"""
    await message.answer("📧 Функция настройки почты в разработке")

@router.message(F.text == "ℹ️ ПОМОЩЬ")
async def handle_help_settings(message: Message):
    """Обработка помощи в меню настроек"""
    await cmd_help(message)

@router.message(F.text == "🔄 ОБНОВИТЬ ДАННЫЕ")
async def handle_refresh_data(message: Message):
    """Обработка обновления данных"""
    await message.answer("🔄 Данные обновлены")

# ==================== ОБРАБОТЧИКИ ПОЛЬЗОВАТЕЛЕЙ ====================

@router.message(F.text == "👥 СПИСОК ПОЛЬЗОВАТЕЛЕЙ")
async def handle_users_list(message: Message):
    """Обработка списка пользователей"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "admin":
        await message.answer("❌ Доступ запрещен. Только администраторы могут просматривать список пользователей.")
        return
    
    try:
        users = await Database.fetch_all('''
            SELECT first_name, last_name, middle_name, role, organization, registered_at
            FROM users ORDER BY role, last_name
        ''')
        
        if not users:
            await message.answer("❌ Нет зарегистрированных пользователей")
            return
        
        text = "👥 **СПИСОК ПОЛЬЗОВАТЕЛЕЙ**\n\n"
        
        for i, user_data in enumerate(users, 1):
            first_name, last_name, middle_name, role, organization, registered_at = user_data
            role_display = ROLES.get(role, role)
            registered = format_time_for_display(registered_at)
            
            text += f"{i}. **{last_name} {first_name} {middle_name}**\n"
            text += f"   Роль: {role_display}\n"
            text += f"   Организация: {organization}\n"
            text += f"   Регистрация: {registered}\n\n"
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка получения пользователей: {e}")
        await message.answer("❌ Ошибка при получении списка пользователей")

@router.message(F.text == "📊 СТАТИСТИКА ПОЛЬЗОВАТЕЛЕЙ")
async def handle_users_stats(message: Message):
    """Обработка статистики пользователей"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "admin":
        await message.answer("❌ Доступ запрещен. Только администраторы могут просматривать статистику пользователей.")
        return
    
    await handle_general_stats(message)

@router.message(F.text == "👑 ИЗМЕНИТЬ ПРАВА")
async def handle_change_rights(message: Message, state: FSMContext):
    """Обработка изменения прав"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "admin":
        await message.answer("❌ Доступ запрещен. Только администраторы могут изменять права пользователей.")
        return
    
    try:
        # Получаем всех пользователей
        users = await UserManager.get_all_users()
        
        if not users:
            await message.answer("❌ Нет зарегистрированных пользователей")
            return
        
        text = "👥 **ВЫБЕРИТЕ ПОЛЬЗОВАТЕЛЯ ДЛЯ ИЗМЕНЕНИЯ ПРАВ**\n\n"
        
        # Создаем клавиатуру с номерами пользователей и кнопкой отмены
        keyboard_rows = []
        row = []
        
        for i, (telegram_id, first_name, last_name, role, organization) in enumerate(users, 1):
            role_display = ROLES.get(role, role)
            text += f"{i}. {last_name} {first_name} ({organization})\n"
            text += f"   Текущая роль: {role_display}\n"
            text += f"   ID: {telegram_id}\n\n"
            
            # Добавляем кнопку с номером пользователя
            row.append(KeyboardButton(text=str(i)))
            if len(row) == 3:  # 3 кнопки в ряд
                keyboard_rows.append(row)
                row = []
        
        # Добавляем последний ряд если он не полный
        if row:
            keyboard_rows.append(row)
        
        # Добавляем кнопку отмены
        keyboard_rows.append([KeyboardButton(text="❌ ОТМЕНА")])
        
        keyboard = ReplyKeyboardMarkup(keyboard=keyboard_rows, resize_keyboard=True)
        
        text += "Нажмите номер пользователя для изменения прав или ❌ ОТМЕНА для отмены:"
        
        await message.answer(text, reply_markup=keyboard)
        await state.set_state(AdminStates.waiting_user_for_role_change)
        
    except Exception as e:
        logger.error(f"Ошибка изменения прав: {e}")
        await message.answer("❌ Ошибка при получении списка пользователей")

@router.message(AdminStates.waiting_user_for_role_change)
async def handle_user_selected_for_role_change(message: Message, state: FSMContext):
    """Обработка выбора пользователя для изменения роли"""
    user_input = message.text.strip()
    
    # Проверка на отмену
    if user_input == "❌ ОТМЕНА":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    try:
        user_number = int(user_input)
        
        # Получаем всех пользователей
        users = await UserManager.get_all_users()
        
        if user_number < 1 or user_number > len(users):
            await message.answer("❌ Неверный номер пользователя. Попробуйте снова:")
            return
        
        selected_user = users[user_number - 1]
        telegram_id, first_name, last_name, current_role, organization = selected_user
        
        # Сохраняем данные в состоянии
        await state.update_data(
            selected_telegram_id=telegram_id,
            selected_name=f"{last_name} {first_name}",
            current_role=current_role
        )
        
        # Предлагаем выбрать новую роль
        keyboard = ReplyKeyboardMarkup(
            keyboard=[
                [KeyboardButton(text="🎯 Маркировщик")],
                [KeyboardButton(text="👨‍💼 Специалист")],
                [KeyboardButton(text="👑 Администратор")],
                [KeyboardButton(text="❌ ОТМЕНА")]
            ],
            resize_keyboard=True
        )
        
        current_role_display = ROLES.get(current_role, current_role)
        
        await message.answer(
            f"👤 **Пользователь:** {last_name} {first_name}\n"
            f"🏢 Организация: {organization}\n"
            f"🎯 Текущая роль: {current_role_display}\n\n"
            f"**Выберите новую роль:**",
            reply_markup=keyboard
        )
        
        await state.set_state(AdminStates.waiting_new_role)
        
    except ValueError:
        await message.answer("❌ Пожалуйста, нажмите номер пользователя или кнопку ❌ ОТМЕНА:")
    except Exception as e:
        logger.error(f"Ошибка выбора пользователя: {e}")
        await message.answer("❌ Ошибка при выборе пользователя")

@router.message(AdminStates.waiting_new_role)
async def handle_new_role_selected(message: Message, state: FSMContext):
    """Обработка выбора новой роли"""
    role_text = message.text.strip()
    
    if role_text == "❌ ОТМЕНА":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    # Преобразуем текст роли в значение
    role_mapping = {
        "🎯 Маркировщик": "marker",
        "👨‍💼 Специалист": "specialist", 
        "👑 Администратор": "admin"
    }
    
    if role_text not in role_mapping:
        await message.answer("❌ Пожалуйста, выберите роль из предложенных:")
        return
    
    new_role = role_mapping[role_text]
    
    # Получаем данные из состояния
    data = await state.get_data()
    telegram_id = data.get("selected_telegram_id")
    selected_name = data.get("selected_name")
    current_role = data.get("current_role")
    
    if new_role == current_role:
        await message.answer(f"❌ Пользователь уже имеет роль {ROLES.get(current_role, current_role)}")
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    # Изменяем роль
    success = await UserManager.change_user_role(telegram_id, new_role)
    
    if success:
        old_role_display = ROLES.get(current_role, current_role)
        new_role_display = ROLES.get(new_role, new_role)
        
        await message.answer(
            f"✅ **ПРАВА ИЗМЕНЕНЫ**\n\n"
            f"👤 Пользователь: {selected_name}\n"
            f"🔄 Роль изменена: {old_role_display} → {new_role_display}"
        )
        
        # Уведомляем пользователя об изменении прав
        try:
            await bot.send_message(
                telegram_id,
                f"👑 **ВАШИ ПРАВА ИЗМЕНЕНЫ**\n\n"
                f"Ваша роль была изменена администратором:\n"
                f"🔄 {old_role_display} → **{new_role_display}**\n\n"
                f"Перезапустите бота командой /start для применения изменений."
            )
        except Exception as e:
            logger.error(f"Ошибка уведомления пользователя: {e}")
    
    else:
        await message.answer("❌ Ошибка при изменении роли")
    
    await state.clear()
    
    # Возвращаем в меню пользователей
    user = await UserManager.get_user(message.from_user.id)
    if user:
        await message.answer(
            "👥 **МЕНЮ ПОЛЬЗОВАТЕЛЕЙ**\n\n"
            "Выберите действие:",
            reply_markup=create_users_menu_keyboard()
        )

# ==================== ОБРАБОТЧИКИ СТАТИСТИКИ ====================

@router.message(F.text == "📊 ОБЩАЯ СТАТИСТИКА")
async def handle_marker_general_stats(message: Message):
    """Обработка общей статистики для маркировщика"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    try:
        # Получаем статистику операций
        stats = await MarkerOperationsManager.get_total_stats(user['telegram_id'])
        
        if not stats or stats.get('total_operations', 0) == 0:
            await message.answer("📭 У вас еще нет внесенных операций")
            return
        
        # Получаем последние 7 дней статистики
        weekly_stats = await Database.fetch_all('''
            SELECT DATE(operation_date) as op_date,
                   COUNT(*) as operations_count,
                   SUM(product_quantity) as total_quantity
            FROM marker_operations 
            WHERE telegram_id = ?
              AND operation_date >= date('now', '-7 days')
            GROUP BY DATE(operation_date)
            ORDER BY op_date DESC
        ''', (user['telegram_id'],))
        
        text = f"📊 **ВАША СТАТИСТИКА**\n\n"
        text += f"👤 **{user['first_name']} {user['last_name']}**\n"
        text += f"🏢 Организация: {user['organization']}\n\n"
        
        text += f"📈 **ОБЩАЯ СТАТИСТИКА:**\n"
        text += f"• Всего операций: **{stats['total_operations']}**\n"
        text += f"• Общее количество товаров: **{stats['total_quantity']:,} шт.**\n".replace(',', ' ')
        text += f"• Всего стикеров: **{stats['total_stickers']:,} шт.**\n".replace(',', ' ')
        text += f"• Стикеров для маркировщика: **{stats['total_marker_stickers']:,} шт.**\n\n".replace(',', ' ')
        
        if stats.get('first_operation'):
            first_op = format_time_for_display(stats['first_operation'])
            text += f"📅 Первая операция: {first_op}\n"
        
        if stats.get('last_operation'):
            last_op = format_time_for_display(stats['last_operation'])
            text += f"📅 Последняя операция: {last_op}\n\n"
        
        if weekly_stats:
            text += "📅 **СТАТИСТИКА ЗА ПОСЛЕДНИЕ 7 ДНЕЙ:**\n"
            
            for stat in weekly_stats:
                op_date, operations_count, day_quantity = stat
                date_str = datetime.strptime(op_date, '%Y-%m-%d').strftime('%d.%m.%Y') if isinstance(op_date, str) else op_date.strftime('%d.%m.%Y')
                text += f"• {date_str}: {operations_count} операций, {day_quantity} шт.\n"
            
            # Рассчитываем средние значения
            total_weekly_ops = sum(stat[1] for stat in weekly_stats)
            total_weekly_qty = sum(stat[2] for stat in weekly_stats)
            
            if total_weekly_ops > 0:
                text += f"\n📊 **Средние показатели:**\n"
                text += f"• В день: {total_weekly_ops/len(weekly_stats):.1f} операций\n"
                text += f"• В день: {total_weekly_qty/len(weekly_stats):.0f} шт.\n"
                text += f"• За операцию: {total_weekly_qty/total_weekly_ops:.1f} шт."
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка получения статистики маркировщика: {e}")
        await message.answer("❌ Ошибка при получении статистики")

async def handle_my_stats(message: Message):
    """Обработка моей статистики"""
    telegram_id = message.from_user.id
    user = await UserManager.get_user(telegram_id)
    
    if not user:
        await message.answer("❌ Пользователь не найден")
        return
    
    try:
        stats = await UserManager.get_user_stats(telegram_id)
        
        text = f"📊 **ВАША СТАТИСТИКА**\n\n"
        text += f"👤 **{user['first_name']} {user['last_name']}**\n"
        text += f"🎯 Роль: {ROLES.get(user['role'], user['role'])}\n"
        text += f"🏢 Организация: {user['organization']}\n\n"
        text += f"📊 Всего сканирований: **{stats['total_scans']}**\n\n"
        
        # Статистика по дням
        daily_stats = await Database.fetch_all('''
            SELECT DATE(scanned_at) as scan_date, COUNT(*) as count 
            FROM scans 
            WHERE user_id = ? 
            GROUP BY DATE(scanned_at) 
            ORDER BY scan_date DESC 
            LIMIT 7
        ''', (user['id'],))
        
        if daily_stats:
            text += "**📅 ПОСЛЕДНИЕ 7 ДНЕЙ:**\n"
            for scan_date, count in daily_stats:
                date_str = datetime.strptime(scan_date, '%Y-%m-%d').strftime('%d.%m.%Y') if isinstance(scan_date, str) else scan_date.strftime('%d.%m.%Y')
                text += f"• {date_str}: {count} сканирований\n"
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка получения статистики: {e}")
        await message.answer("❌ Ошибка при получении статистики")

# ==================== ОБРАБОТЧИКИ СКАНИРОВАНИЯ ====================

@router.message(F.photo, ScanStates.waiting_photo)
async def handle_photo_scan(message: Message, state: FSMContext):
    """Обработка фото для сканирования"""
    try:
        # Получаем все фото из сообщения
        photos = message.photo
        
        if not photos:
            await message.answer(
                "❌ Фото не найдено. Отправьте фото с кодом.",
                reply_markup=create_back_keyboard()
            )
            return
        
        # Берем фото среднего размера (не самое большое, чтобы избежать таймаута)
        if len(photos) > 1:
            # Берем предпоследнее по размеру (обычно оптимальное качество/размер)
            best_photo = photos[-2]
        else:
            best_photo = photos[-1]
        
        await message.answer("🔄 **Обрабатываю фото...**")
        
        # Получаем фото с таймаутом
        try:
            file = await bot.get_file(best_photo.file_id)
            
            # Создаем временный файл для загрузки
            import tempfile
            temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.jpg')
            temp_path = temp_file.name
            temp_file.close()
            
            # Загружаем файл с таймаутом
            await bot.download_file(file.file_path, destination=temp_path)
            
            # Читаем файл
            with open(temp_path, 'rb') as f:
                image_data = f.read()
            
            # Удаляем временный файл
            import os
            os.unlink(temp_path)
            
        except Exception as download_error:
            logger.error(f"Ошибка загрузки фото: {download_error}")
            await message.answer(
                "❌ **ОШИБКА ЗАГРУЗКИ ФОТО**\n\n"
                "Попробуйте:\n"
                "• Отправить фото меньшего размера\n"
                "• Проверить интернет-соединение\n"
                "• Попробовать снова",
                reply_markup=create_back_keyboard()
            )
            return
        
        # Декодируем код
        code_value = decode_barcode_from_image(image_data)
        
        if not code_value:
            await message.answer(
                "❌ **НЕ УДАЛОСЬ РАСПОЗНАТЬ КОД**\n\n"
                "Попробуйте:\n"
                "• Сделать более четкое фото\n"
                "• Убедиться, что код хорошо освещен\n"
                "• Не обрезать края кода\n"
                "• Убедиться, что код в фокусе\n\n"
                "Отправьте новое фото или нажмите 🔙 НАЗАД",
                reply_markup=create_back_keyboard()
            )
            return
        
        user = await UserManager.get_user(message.from_user.id)
        if not user:
            await message.answer(
                "❌ **ПОЛЬЗОВАТЕЛЬ НЕ НАЙДЕН**\n\n"
                "Попробуйте перезапустить бота командой /start",
                reply_markup=create_back_keyboard()
            )
            return
        
        # Определяем тип кода
        if code_value.startswith("01") and len(code_value) >= 13:
            code_type = "EAN-13"
        elif code_value.startswith("http") or "qr" in code_value.lower():
            code_type = "QR-код"
        else:
            code_type = "Штрих-код"
        
        # Сохраняем сканирование
        await Database.execute('''
            INSERT INTO scans (user_id, code_type, code_value)
            VALUES (?, ?, ?)
        ''', (user['id'], code_type, code_value))
        
        # Обновляем активность
        await UserManager.update_activity(user['telegram_id'])
        
        # Проверяем код сборки для всех пользователей
        # Определяем, является ли пользователь админом/специалистом
        is_admin = user["role"] in ["admin", "specialist"]
        
        # Проверяем код сборки
        await check_assembly_code(message, code_value, user, state, is_admin)
        
        logger.info(f"✅ Сканирование успешно: {code_value} (тип: {code_type}, пользователь: {user['first_name']} [{user['role']}])")
        
        # ВАЖНО: НЕ возвращаемся в ScanStates.waiting_photo!
        # Состояние должно остаться таким, каким его установила check_assembly_code
        # (AdminMarkerStates.viewing_operations для админов или MarkerOperationStates.waiting_confirmation для маркировщиков)
        
    except asyncio.TimeoutError:
        logger.error("Таймаут при обработке фото")
        await message.answer(
            "⏱️ **ПРЕВЫШЕНО ВРЕМЯ ОБРАБОТКИ**\n\n"
            "Фото слишком большое или медленное соединение.\n"
            "Попробуйте:\n"
            "• Сжать фото перед отправкой\n"
            "• Отправить фото меньшего размера\n"
            "• Проверить интернет-соединение\n\n"
            "Отправьте фото снова или нажмите 🔙 НАЗАД",
            reply_markup=create_back_keyboard()
        )
    except Exception as e:
        logger.error(f"Ошибка обработки сообщения с фото: {e}", exc_info=True)
        await message.answer(
            "❌ **ОШИБКА СИСТЕМЫ**\n\n"
            "Попробуйте ещё раз или нажмите 🔙 НАЗАД",
            reply_markup=create_back_keyboard()
        )


async def check_assembly_code(message: Message, scanned_code: str, user: Dict, state: FSMContext, is_admin: bool = False):
    """Проверка кода сборки для всех пользователей"""
    try:
        # Парсим код сборки
        assembly_code = ProductManager.parse_assembly_code(scanned_code)
        
        if not assembly_code:
            await message.answer(
                f"❌ **НЕВЕРНЫЙ ФОРМАТ КОДА**\n\n"
                f"Не удалось извлечь код сборки.\n"
                f"Формат должен быть: XX12345678X\n\n"
                f"Попробуйте снова или обратитесь к администратору.",
                reply_markup=create_back_keyboard()
            )
            return
        
        # Ищем сборку в базе
        assembly_info = await ProductManager.get_assembly_info(assembly_code)
        
        if not assembly_info:
            error_message = f"❌ **КОД СБОРКИ НЕ НАЙДЕН**\n\n"
            error_message += f"🔢 Код сборки: **{assembly_code}**\n"
            
            if user["role"] == "marker":
                error_message += f"Такой код сборки отсутствует в базе данных.\n\n"
                error_message += f"**Обратитесь к старшему смены.**"
            else:
                error_message += f"Код сборки отсутствует в базе данных.\n"
                error_message += f"Проверьте правильность кода или загрузите характеристики."
            
            await message.answer(error_message, reply_markup=create_back_keyboard())
            return
        
        logger.info(f"🔄 Проверка сборки: '{assembly_code}' для пользователя {user['first_name']} (админ: {is_admin}, роль: {user['role']})")
        
        # Формируем информацию о сборке в зависимости от роли
        if is_admin:
            logger.info(f"📋 Отправляем информацию для АДМИНА {user['first_name']}")
            await send_admin_assembly_info(message, assembly_info, user, scanned_code, state)
        else:
            logger.info(f"📋 Отправляем информацию для МАРКИРОВЩИКА {user['first_name']}")
            await send_basic_assembly_info(message, assembly_info, user, scanned_code, state)
        
        # Логируем успешную проверку
        logger.info(f"✅ Пользователь {user['role']} {user['first_name']} проверил сборку {assembly_code}")
        
    except Exception as e:
        logger.error(f"Ошибка проверки сборки: {e}", exc_info=True)
        await message.answer(
            f"❌ **ОШИБКА ПРОВЕРКИ КОДА**\n\n"
            f"Произошла ошибка при проверке кода.\n"
            f"🔢 Код: `{scanned_code}`\n\n"
            f"Обратитесь к администратору.",
            reply_markup=create_back_keyboard()
        )

async def send_basic_assembly_info(message: Message, assembly_info: Dict, user: Dict, scanned_code: str, state: FSMContext = None):    """Базовая информация о сборке с подтверждением (для маркировщиков)"""    try:        text = f"📦 **ПРОВЕРКА КОДА СБОРКИ**\n\n"        text += f"🔢 **Код сборки:** {assembly_info['assembly_code']}\n"        text += f"📊 **Товаров в сборке:** {len(assembly_info['products'])}\n\n"                # Подготавливаем данные для сохранения        operation_data = {            'assembly_code': assembly_info['assembly_code'],            'products': []        }                # Для каждого товара в сборке показываем информацию        for i, product in enumerate(assembly_info['products'], 1):            # Получаем характеристику товара            product_details = await ProductManager.get_product_by_code(product['product_code'])                        # Инициализация переменных с значениями по умолчанию            stickers_count = product['quantity']            coefficient = 1.0            has_alcohol = False            has_ukz = False            only_ukz = False            marker_stickers_count = product['quantity']            price_per_unit = 0.0            product_payment = 0.0            marker_stickers_payment = 0.0            total_payment = 0.0                        # Проверяем, нужен ли расчет для пользователя (только для Евроторг)            is_eurotorg = user["organization"] == "Евроторг"                        if product_details:                # Получаем основные характеристики                coefficient = float(product_details.get('coefficient', 1.0))                has_alcohol = bool(product_details.get('alcohol', False))                has_ukz = bool(product_details.get('ukz', False))                only_ukz = bool(product_details.get('only_ukz', False))                                # Расчет стикеров (старая логика для всех)                stickers_count = int(product['quantity'] * coefficient)                                # Рассчитываем стикеры для маркировщика (старая логика)                quantity_in_package = product.get('quantity_in_package', 1)                marker_stickers_count = int(product['quantity'] / quantity_in_package) if quantity_in_package > 0 else product['quantity']                                # РАСЧЕТ ЗАРПЛАТЫ ТОЛЬКО ДЛЯ ЕВРОТОРГ                if is_eurotorg:                    # Получаем все характеристики товара для расчета                    unit_weight = float(product_details.get('unit_weight', 0.0))                    secondary_packing = bool(product_details.get('secondary_packing', False))                    sticker_35_plus = bool(product_details.get('sticker_35_plus', False))                    sticker_35_minus = bool(product_details.get('sticker_35_minus_or_ukz', False))                    flowers = bool(product_details.get('flowers', False))                    aggregation = bool(product_details.get('aggregation', False))                                        # 1. Рассчитываем расценку за 1 единицу товара                    if (flowers and str(flowers).lower().strip() in ['да', 'yes', 'true', '1', '+']) or \                       (aggregation and str(aggregation).lower().strip() in ['да', 'yes', 'true', '1', '+']):                        price_per_unit = 0.06                    else:                        # Обычный товар                        base = 0.003                        packing_add = 0.002 if secondary_packing else 0                        sticker_plus_add = 0.01 if sticker_35_plus else 0                        sticker_minus_add = 0.005 if sticker_35_minus else 0                                                # Расчет весовых коэффициентов                        # quantity_in_package_product берется из product_properties                        quantity_in_package_product = int(product_details.get('quantity', 1))                        total_weight = quantity_in_package_product * unit_weight                                                # Коэффициент 1 по общему весу                        if total_weight < 7:                            weight_coef_1 = 0.002                        else:                            weight_coef_1 = 0.007                                                # Коэффициент 2 по весу единицы                        if 0.75 <= unit_weight < 1.5:                            weight_coef_2 = 0.005                        elif 1.5 <= unit_weight < 2.5:                            weight_coef_2 = 0.02                        elif 2.5 <= unit_weight <= 5.0:                            weight_coef_2 = 0.035                        elif unit_weight > 5.0:                            weight_coef_2 = 0.05                        else:                            weight_coef_2 = 0  # для веса до 0.75 кг                                                price_per_unit = base + packing_add + sticker_plus_add + sticker_minus_add + weight_coef_1 + weight_coef_2                                        # 2. Рассчитываем оплату за товар                    product_payment = price_per_unit * product['quantity']                                        # 3. Стикеры для маркировщика уже рассчитаны выше, но пересчитаем для точности                    quantity_in_package_assembly = product.get('quantity_in_package', 1)                    marker_stickers_count_raw = product['quantity'] / quantity_in_package_assembly                                        # Округление до целых в большую сторону                    import math                    marker_stickers_count = math.ceil(marker_stickers_count_raw)                                        # 4. Оплата за стикеры маркировщика                    marker_stickers_payment = marker_stickers_count * 0.01                                        # 5. Общая оплата                    total_payment = product_payment + marker_stickers_payment            else:                # Если нет характеристик товара, сохраняем базовые значения                quantity_in_package = product.get('quantity_in_package', 1)                marker_stickers_count = int(product['quantity'] / quantity_in_package) if quantity_in_package > 0 else product['quantity']                        # Формируем текст для пользователя            text += f"**Товар {i}:**\n"            text += f"• **Код товара:** {product['product_code']}\n"            text += f"• **Наименование:** {product['product_name'][:50]}"            if len(product['product_name']) > 50:                text += "..."            text += f"\n• **Кол-во товара:** {product['quantity']} шт.\n"            text += f"• **Кол-во стикеров:** {stickers_count} шт."            if coefficient != 1.0:                text += f" (коэф. {coefficient})"            text += f"\n• **Стикеров Маркировщик:** {marker_stickers_count} шт.\n"                        # Показываем расчет зарплаты только для Евроторг            if is_eurotorg:                text += f"• **Расценка:** {price_per_unit:.3f} руб./шт.\n"                text += f"• **Оплата за товар:** {product_payment:.2f} руб.\n"                text += f"• **Оплата за стикеры:** {marker_stickers_payment:.2f} руб.\n"                text += f"• **ИТОГО к оплате:** {total_payment:.2f} руб.\n"                        if has_alcohol:                text += "• 🍷 **Алкоголь:** Да\n"            if has_ukz:                text += "• 🏷️ **УКЗ:** Да\n"            if only_ukz:                text += "• ✅ **Только УКЗ:** Да\n"                        text += "\n"                        # Сохраняем данные для операции            operation_data['products'].append({                'product_code': product['product_code'],                'product_name': product['product_name'],                'product_quantity': product['quantity'],                'stickers_count': stickers_count,                'marker_stickers_count': marker_stickers_count,                'has_alcohol': has_alcohol,                'has_ukz': has_ukz,                'only_ukz': only_ukz,                'price_per_unit': price_per_unit,                'product_payment': product_payment,                'marker_stickers_payment': marker_stickers_payment,                'total_payment': total_payment            })                # Сохраняем данные в состоянии        if state:            await state.update_data(marker_operation=operation_data)            await state.set_state(MarkerOperationStates.waiting_confirmation)                text += "\n**ПОДТВЕРДИТЕ ОПЕРАЦИЮ:**"                await message.answer(text, reply_markup=create_marker_confirmation_keyboard())            except Exception as e:        logger.error(f"Ошибка формирования информации для маркировщика: {e}")        await message.answer(            "❌ Ошибка при обработке данных сборки.\nПопробуйте снова или обратитесь к администратору.",            reply_markup=create_back_keyboard()        )

async def send_admin_assembly_info(message: Message, assembly_info: Dict, user: Dict, scanned_code: str, state: FSMContext = None):
    """Информация о сборке с возможностью внесения (для админов и специалистов)"""
    try:
        assembly_code = assembly_info['assembly_code']
        
        # ПРОВЕРКА ДУБЛИКАТОВ перед показом информации
        is_full_duplicate = await MarkerOperationsManager.check_full_assembly_duplicate(assembly_code)
        duplicates = await MarkerOperationsManager.check_assembly_duplicates(assembly_code)
        existing_codes = [dup['product_code'] for dup in duplicates]
        
        # ИНИЦИАЛИЗИРУЕМ ПЕРЕМЕННУЮ text
        text = f"🔍 **ПОДРОБНАЯ ИНФОРМАЦИЯ О СБОРКЕ**\n\n"
        text += f"👑 **Режим: Администратор**\n"
        text += f"🔢 **Код сборки:** `{assembly_code}`\n"
        text += f"📷 **Отсканировано:** `{scanned_code}`\n"
        text += f"📦 **Товаров в сборке:** {len(assembly_info['products'])}\n"
        text += f"📊 **Общее количество:** {assembly_info['total_quantity']} шт.\n"
        
        # Показываем статус дубликатов
        if is_full_duplicate:
            duplicate_count = len(duplicates)
            text += f"🚫 **СТАТУС: УЖЕ ВНЕСЕНО {duplicate_count}/{len(assembly_info['products'])} ТОВАРОВ**\n\n"
            
            if duplicates:
                # Группируем по пользователям для краткости
                users_count = {}
                for dup in duplicates:
                    user_name = dup['user']
                    users_count[user_name] = users_count.get(user_name, 0) + 1
                
                text += "👤 **Внесено пользователями:**\n"
                for user_name, count in users_count.items():
                    text += f"• {user_name}: {count} товар(ов)\n"
                text += "\n"
            
            text += "❌ **ПОВТОРНОЕ ВНЕСЕНИЕ ЗАПРЕЩЕНО!**\n\n"
        else:
            if duplicates:
                duplicate_count = len(duplicates)
                text += f"⚠️ **ВНИМАНИЕ:** {duplicate_count} товар(ов) уже внесены!\n\n"
            else:
                text += f"✅ **СТАТУС: ГОТОВА К ВНЕСЕНИЮ**\n\n"
        
        if assembly_info['total_weight'] > 0:
            text += f"⚖️ **Общий вес:** {assembly_info['total_weight']:.2f} кг\n"
        
        text += f"\n**📋 ДЕТАЛЬНЫЙ СОСТАВ:**\n"
        
        # Подготавливаем данные для сохранения
        operation_data = {
            'assembly_code': assembly_info['assembly_code'],
            'products': []
        }
        
        total_stickers = 0
        products_without_details = []
        
        for i, product in enumerate(assembly_info['products'], 1):
            # Получаем характеристику товара
            product_details = await ProductManager.get_product_by_code(product['product_code'])
            
            # Инициализация переменных            stickers_count = product['quantity']            coefficient = 1.0            has_alcohol = False            has_ukz = False            only_ukz = False            marker_stickers_count = product['quantity']            price_per_unit = 0.0            product_payment = 0.0            marker_stickers_payment = 0.0            total_payment = 0.0                        # Проверяем, нужен ли расчет для пользователя (только для Евроторг)            is_eurotorg = user["organization"] == "Евроторг"                        if product_details:                # Получаем основные характеристики                coefficient = float(product_details.get('coefficient', 1.0))                has_alcohol = bool(product_details.get('alcohol', False))                has_ukz = bool(product_details.get('ukz', False))                only_ukz = bool(product_details.get('only_ukz', False))                                # Расчет стикеров (старая логика для всех)                stickers_count = int(product['quantity'] * coefficient)                                # Рассчитываем стикеры для маркировщика (старая логика)                quantity_in_package = product.get('quantity_in_package', 1)                marker_stickers_count = int(product['quantity'] / quantity_in_package) if quantity_in_package > 0 else product['quantity']                # РАСЧЕТ ЗАРПЛАТЫ ТОЛЬКО ДЛЯ ЕВРОТОРГ            if is_eurotorg:                # Получаем все характеристики товара для расчета                unit_weight = float(product_details.get('unit_weight', 0.0))                secondary_packing = bool(product_details.get('secondary_packing', False))                sticker_35_plus = bool(product_details.get('sticker_35_plus', False))                sticker_35_minus = bool(product_details.get('sticker_35_minus_or_ukz', False))                flowers = bool(product_details.get('flowers', False))                aggregation = bool(product_details.get('aggregation', False))                                # 1. Рассчитываем расценку за 1 единицу товара                flowers_str = str(flowers).lower().strip() if flowers else ""                aggregation_str = str(aggregation).lower().strip() if aggregation else ""                                true_values = ['да', 'yes', 'true', '1', '+', 'д', 'y', 't']                                if (flowers_str in true_values) or (aggregation_str in true_values):                    logger.info(f"🔍 ПРИОРИТЕТНЫЕ КАТЕГОРИИ: flowers='{flowers_str}', aggregation='{aggregation_str}'")                    price_per_unit = 0.06                else:                    logger.info(f"🔍 ОБЫЧНЫЙ РАСЧЕТ: flowers='{flowers_str}', aggregation='{aggregation_str}'")                    # обычный расчет                    logger.info(f"🔍 ОБЫЧНЫЙ: flowers='{flowers_str}', aggregation='{aggregation_str}'")                    # Обычный товар                    base = 0.003                    packing_add = 0.002 if secondary_packing else 0                    sticker_plus_add = 0.01 if sticker_35_plus else 0                    sticker_minus_add = 0.005 if sticker_35_minus else 0                                        # Расчет весовых коэффициентов                    # quantity_in_package_product берется из product_properties                    quantity_in_package_product = int(product_details.get('quantity', 1))                    total_weight = quantity_in_package_product * unit_weight                                        # Коэффициент 1 по общему весу                    if total_weight < 7:                        weight_coef_1 = 0.002                    else:                        weight_coef_1 = 0.007                                        # Коэффициент 2 по весу единицы                    if 0.75 <= unit_weight < 1.5:                        weight_coef_2 = 0.005                    elif 1.5 <= unit_weight < 2.5:                        weight_coef_2 = 0.02                    elif 2.5 <= unit_weight <= 5.0:                        weight_coef_2 = 0.035                    elif unit_weight > 5.0:                        weight_coef_2 = 0.05                    else:                        weight_coef_2 = 0  # для веса до 0.75 кг                                        price_per_unit = base + packing_add + sticker_plus_add + sticker_minus_add + weight_coef_1 + weight_coef_2                                # 2. Рассчитываем оплату за товар                product_payment = price_per_unit * product['quantity']                                # 3. Стикеры для маркировщика уже рассчитаны выше, но пересчитаем для точности                quantity_in_package_assembly = product.get('quantity_in_package', 1)                marker_stickers_count_raw = product['quantity'] / quantity_in_package_assembly                                # Округление до целых в большую сторону                import math                marker_stickers_count = math.ceil(marker_stickers_count_raw)                                # 4. Оплата за стикеры маркировщика                marker_stickers_payment = marker_stickers_count * 0.01                                # 5. Общая оплата                total_payment = product_payment + marker_stickers_payment        else:            # Если нет характеристик товара, сохраняем базовые значения            quantity_in_package = product.get('quantity_in_package', 1)            marker_stickers_count = int(product['quantity'] / quantity_in_package) if quantity_in_package > 0 else product['quantity']
            
            total_stickers += stickers_count
            
            # Формируем текст
            text += f"\n{i}. **{product['product_code']}**"
            
            # Добавляем маркер дубликата
            if product['product_code'] in existing_codes:
                text += " 🚫"
            
            text += f"\n"
            
            product_name_display = product['product_name'][:50]
            if len(product['product_name']) > 50:
                product_name_display += "..."
            text += f"   📝 **Наименование:** {product_name_display}\n"
            text += f"   📦 **В сборке:** {product['quantity']} шт."
            
            if product['quantity_in_package'] and product['quantity_in_package'] != 1:
                text += f" (в упаковке: {product['quantity_in_package']})"
            
            text += f"\n   🏷️ **Стикеров:** {stickers_count} шт."
            
            if coefficient != 1.0:
                text += f" (коэф. {coefficient})"
            
            text += f"\n   👨‍🏭 **Маркировщику:** {marker_stickers_count} шт."
            
            # Добавляем информацию о дубликате
            if product['product_code'] in existing_codes:
                dup_info = next((dup for dup in duplicates if dup['product_code'] == product['product_code']), None)
                if dup_info:
                    text += f"\n   🚫 **Уже внесено:** {dup_info['user']} ({format_time_for_display(dup_info['operation_date'])})"
            
            # Дополнительная информация из характеристик
            if product_details:
                if product_details.get('unit_weight'):
                    text += f"\n   ⚖️ **Вес ед.:** {product_details['unit_weight']} кг"
                if product_details.get('secondary_packing'):
                    text += f"\n   📦 **Упаковка 2-го ур.:** {product_details['secondary_packing']}"
                if product_details.get('sticker_35_plus'):
                    text += f"\n   🏷️ **Стикер (35+):** {product_details['sticker_35_plus']}"
                if product_details.get('sticker_35_minus_or_ukz'):
                    text += f"\n   🏷️ **Стикер (35-) или УКЗ:** {product_details['sticker_35_minus_or_ukz']}"
                if has_alcohol:
                    text += f"\n   🍷 **Алкоголь:** Да"
                if has_ukz:
                    text += f"\n   🏷️ **УКЗ:** {product_details['ukz'] if product_details.get('ukz') else 'Да'}"
                if only_ukz:
                    text += f"\n   ✅ **Только УКЗ:** Да"
            else:
                text += f"\n   ⚠️ **Характеристики товара не найдены в базе**"
            
            text += "\n"
            
            # Сохраняем данные для операции
            operation_data['products'].append({
                'product_code': product['product_code'],
                'product_name': product['product_name'],
                'product_quantity': product['quantity'],
                'stickers_count': stickers_count,
                'marker_stickers_count': marker_stickers_count,
                'has_alcohol': has_alcohol,
                'has_ukz': has_ukz,
                'only_ukz': only_ukz
            })
        
        text += f"\n\n📊 **ИТОГО:**\n"
        text += f"• **Общее количество:** {assembly_info['total_quantity']} шт.\n"
        text += f"• **Всего стикеров:** {total_stickers} шт.\n"
        
        if assembly_info['total_weight'] > 0:
            text += f"• **Общий вес:** {assembly_info['total_weight']:.2f} кг\n"
        
        if products_without_details:
            text += f"\n⚠️ **ВНИМАНИЕ:**\n"
            text += f"Следующие товары не найдены в базе характеристик:\n"
            for code in products_without_details:
                text += f"• {code}\n"
            text += f"Загрузите файл Лист1.csv для полной информации."
        
        if duplicates and not is_full_duplicate:
            text += f"\n\n⚠️ **НЕКОТОРЫЕ ТОВАРЫ УЖЕ ВНЕСЕНЫ!**\n"
            text += f"При попытке внесения будут сохранены только новые товары."
        
        # Сохраняем данные в состоянии для возможного внесения
        if state:
            await state.update_data(marker_operation=operation_data)
        
        # Создаем клавиатуру для админа
        keyboard_buttons = []
        
        if not is_full_duplicate:
            keyboard_buttons.append([KeyboardButton(text="✅ ВНЕСТИ ОПЕРАЦИЮ")])
        
        keyboard_buttons.append([KeyboardButton(text="📦 ПОИСК ТОВАРА")])
        keyboard_buttons.append([KeyboardButton(text="🔍 СКАНИРОВАТЬ ЕЩЁ")])
        keyboard_buttons.append([KeyboardButton(text="🔙 НАЗАД")])
        
        keyboard = ReplyKeyboardMarkup(
            keyboard=keyboard_buttons,
            resize_keyboard=True,
            one_time_keyboard=True
        )
        
        await message.answer(text, reply_markup=keyboard)
        
        # Устанавливаем состояние для админа
        if state:
            await state.set_state(AdminMarkerStates.viewing_operations)
            logger.info(f"Установлено состояние: AdminMarkerStates.viewing_operations для кода {assembly_code}")
        
    except Exception as e:
        logger.error(f"Ошибка формирования информации для админа: {e}", exc_info=True)
        await message.answer(
            f"❌ **ОШИБКА ОБРАБОТКИ**\n\n"
            f"Произошла ошибка при обработке данных сборки.\n"
            f"🔢 Код: `{scanned_code}`\n\n"
            f"Обратитесь к техническому специалисту.",
            reply_markup=create_back_keyboard()
        )

async def send_extended_assembly_info(message: Message, assembly_info: Dict, user: Dict, scanned_code: str):
    """Расширенная информация о сборке (для админов и специалистов)"""
    text = f"🔍 **ПОДРОБНАЯ ИНФОРМАЦИЯ О СБОРКЕ**\n\n"
    text += f"🔢 **Код сборки:** `{assembly_info['assembly_code']}`\n"
    text += f"📦 **Товаров в сборке:** {len(assembly_info['products'])}\n"
    text += f"📊 **Общее количество:** {assembly_info['total_quantity']} шт.\n"
    
    if assembly_info['total_weight'] > 0:
        text += f"⚖️ **Общий вес:** {assembly_info['total_weight']:.2f} кг\n"
    
    text += f"\n**📋 ДЕТАЛЬНЫЙ СОСТАВ:**\n"
    
    total_stickers = 0
    products_without_details = []
    
    for i, product in enumerate(assembly_info['products'], 1):
        # Получаем характеристику товара
        product_details = await ProductManager.get_product_by_code(product['product_code'])
        
        # Рассчитываем количество стикеров
        stickers_count = product['quantity']
        coefficient = 1.0
        
        if product_details:
            coefficient = float(product_details.get('coefficient', 1.0))
            stickers_count = int(product['quantity'] * coefficient)
        else:
            products_without_details.append(product['product_code'])
        
        total_stickers += stickers_count
        
        text += f"\n{i}. **{product['product_code']}**\n"
        text += f"   📝 **Наименование:** {product['product_name'][:50]}"
        if len(product['product_name']) > 50:
            text += "..."
        text += f"\n   📦 **В сборке:** {product['quantity']} шт."
        
        if product['quantity_in_package'] and product['quantity_in_package'] != 1:
            text += f" (в упаковке: {product['quantity_in_package']})"
        
        text += f"\n   🏷️ **Стикеров:** {stickers_count} шт."
        
        if coefficient != 1.0:
            text += f" (коэф. {coefficient})"
        
        # Дополнительная информация из характеристик
        
            text += f"\n   ⚠️ **Характеристики товара не найдены в базе**"
    
    text += f"\n\n📊 **ИТОГО:**\n"
    text += f"• **Общее количество:** {assembly_info['total_quantity']} шт.\n"
    text += f"• **Всего стикеров:** {total_stickers} шт.\n"
    
    if assembly_info['total_weight'] > 0:
        text += f"• **Общий вес:** {assembly_info['total_weight']:.2f} кг\n"
    
    if products_without_details:
        text += f"\n⚠️ **ВНИМАНИЕ:**\n"
        text += f"Следующие товары не найдены в базе характеристик:\n"
        for code in products_without_details:
            text += f"• {code}\n"
        text += f"Загрузите файл Лист1.csv для полной информации."
    
    # Добавляем кнопки действий для админов
    if user["role"] == "admin":
        keyboard = InlineKeyboardBuilder()
        keyboard.button(text="📦 Поиск товара", callback_data=f"search_product_{assembly_info['assembly_code']}")
        keyboard.button(text="🔍 Проверить другой код", callback_data="scan_another")
        keyboard.adjust(1)
        
        await message.answer(text, reply_markup=keyboard.as_markup())
    else:
        await message.answer(text, reply_markup=create_back_keyboard())

# ==================== ОБРАБОТЧИК МНОЖЕСТВЕННЫХ ФОТО ====================

@router.message(F.media_group_id, F.content_type.in_({'photo'}))
async def handle_media_group(message: Message, state: FSMContext):
    """Обработка группы фото (альбома)"""
    # Это будет обработано как несколько отдельных сообщений с фото
    # Каждое фото обрабатывается в handle_photo_scan
    pass

# ==================== ОБРАБОТЧИКИ МОИХ СКАНИРОВАНИЙ ====================

@router.message(F.text == "📋 ПОСЛЕДНИЕ ОПЕРАЦИИ")
async def handle_recent_operations(message: Message):
    """Обработка последних операций маркировщика"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    try:
        # Получаем последние 10 операций
        operations = await MarkerOperationsManager.get_user_operations(user['telegram_id'], limit=10)
        
        if not operations:
            await message.answer("📭 У вас еще нет внесенных операций")
            return
        
        text = f"📋 **ПОСЛЕДНИЕ ОПЕРАЦИИ**\n\n"
        
        for i, op in enumerate(operations, 1):
            date_str = format_time_for_display(op['operation_date'])
            product_name = op['product_name'][:30] + "..." if len(op['product_name']) > 30 else op['product_name']
            
            text += f"**{i}. {date_str}**\n"
            text += f"   📦 Товар: {op['product_code']} - {product_name}\n"
            text += f"   🔢 Сборка: {op['assembly_code']}\n"
            text += f"   🏷️ Количество: {op['product_quantity']} шт. (стикеров: {op['stickers_count']})\n"
            
            if op['has_alcohol']:
                text += "   🍷 Алкоголь\n"
            if op['has_ukz']:
                text += "   🏷️ УКЗ\n"
            
            text += "\n"
        
        # Добавляем быстрые ссылки на отчеты
        text += "📊 **БЫСТРЫЕ ОТЧЕТЫ:**\n"
        text += "• За сегодня\n"
        text += "• За неделю\n"
        text += "• За месяц\n\n"
        text += "Используйте **📄 ДЕТАЛЬНЫЙ ОТЧЕТ ЗА ПЕРИОД** для получения полного отчета в формате HTML"
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка получения операций маркировщика: {e}")
        await message.answer("❌ Ошибка при получении операций")

@router.message(F.text.in_(["За сегодня", "За неделю", "За месяц"]))
async def handle_quick_reports(message: Message):
    """Обработка быстрых отчетов за стандартные периоды"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        return
    
    from datetime import datetime, date, timedelta
    
    today = date.today()
    
    if message.text == "За сегодня":
        start_date = today
        end_date = today
        period_text = "сегодня"
    elif message.text == "За неделю":
        start_date = today - timedelta(days=7)
        end_date = today
        period_text = "последние 7 дней"
    elif message.text == "За месяц":
        start_date = today - timedelta(days=30)
        end_date = today
        period_text = "последние 30 дней"
    else:
        return
    
    await message.answer(f"📊 Генерация отчета за {period_text}...")
    
    try:
        html_file = await generate_marker_html_report(
            user['telegram_id'], 
            start_date, 
            end_date
        )
        
        # Отправляем файл
        with open(html_file, 'rb') as f:
            await message.answer_document(
                types.BufferedInputFile(f.read(), filename=f"отчет_{period_text}.html"),
                caption=f"📄 Отчет за {period_text}",
                reply_markup=ReplyKeyboardMarkup(
                    keyboard=[[KeyboardButton(text="🔙 НАЗАД")]],
                    resize_keyboard=True
                )
            )
        
        # Удаляем временный файл
        try:
            os.remove(html_file)
        except:
            pass
        
    except Exception as e:
        logger.error(f"Ошибка генерации быстрого отчета: {e}")
        await message.answer(f"❌ Ошибка при генерации отчета: {str(e)}")

@router.message(F.text == "📊 СТАТИСТИКА ПО ДНЯМ")
async def handle_daily_stats(message: Message):
    """Обработка статистики операций по дням"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    try:
        # Статистика операций по дням за последние 30 дней
        daily_stats = await Database.fetch_all('''
            SELECT 
                DATE(operation_date) as op_date,
                COUNT(*) as operations_count,
                SUM(product_quantity) as total_quantity,
                SUM(stickers_count) as total_stickers,
                SUM(marker_stickers_count) as total_marker_stickers
            FROM marker_operations 
            WHERE telegram_id = ?
            AND operation_date >= date('now', '-30 days')
            GROUP BY DATE(operation_date)
            ORDER BY op_date DESC
        ''', (user['telegram_id'],))
        
        if not daily_stats:
            await message.answer("📭 У вас нет операций за последние 30 дней")
            return
        
        text = f"📊 **СТАТИСТИКА ОПЕРАЦИЙ ПО ДНЯМ**\n\n"
        text += f"📅 **Последние 30 дней**\n\n"
        
        total_operations = 0
        total_quantity = 0
        total_stickers = 0
        total_marker_stickers = 0
        
        for stat in daily_stats:
            op_date, operations_count, day_quantity, day_stickers, day_marker_stickers = stat
            
            date_str = datetime.strptime(op_date, '%Y-%m-%d').strftime('%d.%m.%Y') if isinstance(op_date, str) else op_date.strftime('%d.%m.%Y')
            
            text += f"**{date_str}:**\n"
            text += f"• Операций: {operations_count}\n"
            text += f"• Товаров: {day_quantity} шт.\n"
            text += f"• Стикеров: {day_stickers} шт.\n"
            text += f"• Стикеров Маркировщик: {day_marker_stickers} шт.\n\n"
            
            total_operations += operations_count
            total_quantity += day_quantity
            total_stickers += day_stickers
            total_marker_stickers += day_marker_stickers
        
        text += f"📊 **ВСЕГО ЗА ПЕРИОД:**\n"
        text += f"• Операций: {total_operations}\n"
        text += f"• Товаров: {total_quantity} шт.\n"
        text += f"• Стикеров: {total_stickers} шт.\n"
        text += f"• Стикеров Маркировщик: {total_marker_stickers} шт.\n"
        text += f"📈 **Среднее в день:** {round(total_operations / len(daily_stats), 1)} операций"
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка получения статистики операций по дням: {e}")
        await message.answer("❌ Ошибка при получении статистики")

@router.message(F.text == "📄 ДЕТАЛЬНЫЙ ОТЧЕТ ЗА ПЕРИОД")
async def handle_detailed_report_request(message: Message, state: FSMContext):
    """Запрос периода для детального отчета"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    await message.answer(
        "📅 **ВЫБОР ПЕРИОДА ДЛЯ ОТЧЕТА**\n\n"
        "Введите начальную дату в формате **ДД.ММ.ГГГГ** (например, 01.12.2024):",
        reply_markup=ReplyKeyboardMarkup(
            keyboard=[[KeyboardButton(text="❌ ОТМЕНА")]],
            resize_keyboard=True
        )
    )
    await state.set_state(MarkerOperationStates.waiting_start_date)

@router.message(MarkerOperationStates.waiting_start_date)
async def handle_period_start_date(message: Message, state: FSMContext):
    """Обработка ввода начальной даты для отчета"""
    if message.text == "❌ ОТМЕНА":
        await state.clear()
        await show_marker_stats_menu(message)
        return
    
    try:
        start_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()
        await state.update_data(start_date=start_date)
        await message.answer(
            "Введите конечную дату в формате **ДД.ММ.ГГГГ**:",
            reply_markup=ReplyKeyboardMarkup(
                keyboard=[[KeyboardButton(text="❌ ОТМЕНА")]],
                resize_keyboard=True
            )
        )
        await state.set_state(MarkerOperationStates.waiting_end_date)
    except ValueError:
        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")

@router.message(MarkerOperationStates.waiting_end_date)
async def handle_period_end_date(message: Message, state: FSMContext):
    """Обработка ввода конечной даты для отчета"""
    if message.text == "❌ ОТМЕНА":
        await state.clear()
        await show_marker_stats_menu(message)
        return
    
    try:
        end_date = datetime.strptime(message.text.strip(), '%d.%m.%Y').date()
        
        data = await state.get_data()
        start_date = data.get('start_date')
        
        if end_date < start_date:
            await message.answer("❌ Конечная дата должна быть позже начальной. Попробуйте снова:")
            return
        
        # Получаем пользователя
        user = await UserManager.get_user(message.from_user.id)
        if not user:
            await message.answer("❌ Пользователь не найден")
            await state.clear()
            return
        
        # Генерируем отчет
        await message.answer("📊 Генерация отчета...")
        
        try:
            html_file = await generate_marker_html_report(
                user['telegram_id'], 
                start_date, 
                end_date
            )
            
            # Отправляем файл пользователю
            with open(html_file, 'rb') as f:
                await message.answer_document(
                    types.BufferedInputFile(f.read(), filename=f"отчет_{start_date}_{end_date}.html"),
                    caption=f"📄 Отчет за период {start_date.strftime('%d.%m.%Y')} - {end_date.strftime('%d.%m.%Y')}",
                    reply_markup=ReplyKeyboardMarkup(
                        keyboard=[[KeyboardButton(text="🔙 НАЗАД")]],
                        resize_keyboard=True
                    )
                )
            
            # Удаляем временный файл
            try:
                os.remove(html_file)
            except:
                pass
            
            await state.clear()
            
        except ValueError as e:
            await message.answer(f"📭 {str(e)}")
            await state.clear()
        except Exception as e:
            logger.error(f"Ошибка генерации отчета: {e}")
            await message.answer(f"❌ Ошибка при генерации отчета: {str(e)}")
            await state.clear()
        
    except ValueError:
        await message.answer("❌ Неверный формат даты. Введите в формате ДД.ММ.ГГГГ:")
    except Exception as e:
        logger.error(f"Ошибка обработки даты: {e}")
        await message.answer("❌ Ошибка при обработке данных")
        await state.clear()

# ==================== ОБЩИЕ ОБРАБОТЧИКИ ====================

@router.message(Command("cancel"))
async def cmd_cancel(message: Message, state: FSMContext):
    """Отмена текущей операции"""
    current_state = await state.get_state()
    
    if current_state is None:
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        else:
            await message.answer("Нет активных операций для отмены")
        return
    
    await state.clear()
    
    # Показываем главное меню
    user = await UserManager.get_user(message.from_user.id)
    if user:
        await show_main_menu(message, user)
    else:
        await message.answer("✅ Операция отменена")

# ==================== ОБРАБОТЧИКИ ВВОДА КОДА ТОВАРА ====================

@router.message(F.text.startswith("📧 Отправить на"))
@router.message(F.text == "📧 Выслать на почту")async def handle_send_uch_report_new_email(message: Message, state: FSMContext):    """Обработка отправки отчета на новую почту"""    data = await state.get_data()    if not data.get('uch_excel_file'):        await message.answer("❌ Файл отчета не найден. Создайте отчет заново.")        return        # Вызываем функцию ТОЛЬКО с 2 аргументами:    await ask_for_email(message, state)

async def ask_for_email(message: Message, state: FSMContext):    """Запрашивает email у пользователя"""    # Получаем данные из состояния    data = await state.get_data()        # Проверяем, есть ли файл отчета в состоянии    if not data.get('uch_excel_file'):        await message.answer("❌ Файл отчета не найден. Создайте отчет заново.")        return        await message.answer(        "📧 **ВВЕДИТЕ АДРЕС ЭЛЕКТРОННОЙ ПОЧТЫ**\n\n"        "На этот адрес будет отправлен отчет.",        reply_markup=ReplyKeyboardMarkup(            keyboard=[[KeyboardButton(text="❌ Отмена")]],            resize_keyboard=True        )    )    await state.set_state(ProductStates.waiting_report_email)

async def send_uch_report_to_email(message: Message, state: FSMContext, email: str):    """Отправляет отчет участков на email"""    try:        data = await state.get_data()        excel_file = data.get('uch_excel_file')        section = data.get('uch_section', '')                # Проверяем, существует ли файл        if not excel_file or not os.path.exists(excel_file):            await message.answer("❌ Файл отчета не найден. Попробуйте снова.")            return                await message.answer(f"📧 Отправка отчета на {email}...")                # Отправляем файл        success = await send_email_with_report(excel_file, email)                if success:            # Сохраняем почту пользователя            await UserEmailManager.save_user_email(message.from_user.id, email)                        await message.answer(                f"✅ **Отчет отправлен на почту!**\n\n"                f"📧 Получатель: {email}\n"                f"📎 Файл: {os.path.basename(excel_file)}",                reply_markup=ReplyKeyboardMarkup(                    keyboard=[[KeyboardButton(text="🔙 В МЕНЮ")]],                    resize_keyboard=True                )            )        else:            await message.answer(                f"❌ **Ошибка отправки отчета**",                reply_markup=ReplyKeyboardMarkup(                    keyboard=[[KeyboardButton(text="🔙 В МЕНЮ")]],                    resize_keyboard=True                )            )                # Очищаем состояние после отправки        await state.clear()            except Exception as e:        logger.error(f"Ошибка отправки отчета: {e}", exc_info=True)        await message.answer(f"❌ Ошибка: {str(e)[:100]}")        await state.clear()

@router.message(ProductStates.waiting_report_email)async def handle_email_input(message: Message, state: FSMContext):    """Обработка ввода почты"""    if message.text == "❌ Отмена":        await state.clear()        await show_uch_report_actions(message, state)        return        email = message.text.strip().lower()        # Простая валидация email    if '@' not in email or '.' not in email:        await message.answer("❌ Неверный формат email. Пожалуйста, введите корректный адрес:")        return        # Отправляем отчет на почту    await send_uch_report_to_email(message, state, email)

async def ask_email_confirmation(message: Message, state: FSMContext, email: str):
    """Запрос подтверждения отправки на почту"""
    data = await state.get_data()
    section = data.get('report_section', '')
    
    await state.update_data(target_email=email)
    
    await message.answer(
        f"📧 **ПОДТВЕРЖДЕНИЕ ОТПРАВКИ**\n\n"
        f"Отчет для участка **{section.upper()}** будет отправлен на адрес:\n"
        f"**{email}**\n\n"
        f"Подтвердить отправку?",
        reply_markup=ReplyKeyboardMarkup(
            keyboard=[
                [KeyboardButton(text="✅ Да, отправить"), KeyboardButton(text="❌ Нет, отменить")],
                [KeyboardButton(text="✏️ Изменить почту")]
            ],
            resize_keyboard=True
        )
    )
    await state.set_state(ProductStates.waiting_email_confirmation)

@router.message(ProductStates.waiting_email_confirmation)
async def handle_email_confirmation(message: Message, state: FSMContext):
    """Обработка подтверждения отправки"""
    data = await state.get_data()
    email = data.get('target_email')
    html_file = data.get('current_html_file')
    
    if message.text == "✅ Да, отправить":
        if not html_file or not os.path.exists(html_file):
            await message.answer("❌ Файл отчета не найден")
            await state.clear()
            return
        
        await message.answer(f"📧 Отправка отчета на {email}...")
        
        try:
            # Отправляем отчет на почту
            success = await send_email_with_report(html_file, email)
            
            if success:
                await message.answer(f"✅ Отчет успешно отправлен на {email}")
            else:
                await message.answer(f"❌ Не удалось отправить отчет на {email}")
            
            # Очищаем состояние и возвращаемся к отчетам
            await state.clear()
            user = await UserManager.get_user(message.from_user.id)
            if user:
                await show_main_menu(message, user)
            
        except Exception as e:
            logger.error(f"Ошибка отправки отчета: {e}")
            await message.answer(f"❌ Ошибка при отправке: {str(e)}")
    
    elif message.text == "✏️ Изменить почту":
        await state.set_state(ProductStates.waiting_report_email)
        await message.answer(
            "Введите новый адрес электронной почты:",
            reply_markup=ReplyKeyboardMarkup(
                keyboard=[[KeyboardButton(text="❌ Отмена")]],
                resize_keyboard=True
            )
        )
    
    else:  # Отмена
        await state.clear()
        await show_report_actions_menu(message, state)

@router.message(F.text == "✏️ Изменить почту")
async def handle_change_email(message: Message, state: FSMContext):
    """Обработка изменения почты"""
    # Удаляем текущую почту
    await UserEmailManager.delete_user_email(message.from_user.id)
    
    await state.set_state(ProductStates.waiting_report_email)
    await message.answer(
        "✏️ **ИЗМЕНЕНИЕ ПОЧТЫ**\n\n"
        "Введите новый адрес электронной почты:",
        reply_markup=ReplyKeyboardMarkup(
            keyboard=[[KeyboardButton(text="❌ Отмена")]],
            resize_keyboard=True
        )
    )

@router.message(F.text == "❌ Отмена")
async def handle_cancel_report(message: Message, state: FSMContext):
    """Обработка отмены работы с отчетом"""
    current_state = await state.get_state()
    
    if current_state:
        await state.clear()
    
    # Возвращаемся в меню отчетов
    await message.answer(
        "📊 **МЕНЮ ОТЧЕТОВ**\n\n"
        "Выберите действие:",
        reply_markup=create_reports_menu_keyboard()
    )

@router.message(ProductStates.waiting_product_code)
async def handle_product_code_input(message: Message, state: FSMContext):
    """Обработка ввода кода товара для просмотра"""
    if not message.text:
        await message.answer("❌ Сообщение не содержит текста")
        return
    
    product_code = message.text.strip()
    data = await state.get_data()
    
    if data.get('edit_mode'):
        # Режим редактирования
        product = await ProductManager.get_product_by_code(product_code)
        
        if not product:
            await message.answer("❌ Товар не найден.")
            await state.update_data(edit_mode=False)
            return
        
        await message.answer(
            f"✏️ **РЕДАКТИРОВАНИЕ ТОВАРА**\n\n"
            f"Код товара: **{product_code}**\n"
            f"Наименование: {product['name']}\n\n"
            f"Выберите поле для редактирования:",
            reply_markup=create_product_edit_keyboard()
        )
        await state.update_data(current_product=product_code, edit_mode=False)
        await state.set_state(ProductStates.waiting_product_edit_field)
    else:
        # Режим просмотра
        await show_product_details(message, product_code, state)

async def process_product_edit(message: Message, product_code: str, state: FSMContext):
    """Процесс редактирования товара"""
    product = await ProductManager.get_product_by_code(product_code)
    
    if not product:
        await message.answer("❌ Товар не найден.")
        return
    
    await message.answer(
        f"✏️ **РЕДАКТИРОВАНИЕ ТОВАРА**\n\n"
        f"Код товара: **{product_code}**\n"
        f"Наименование: {product['name']}\n\n"
        f"Выберите поле для редактирования:",
        reply_markup=create_product_edit_keyboard()
    )
    await state.set_state(ProductStates.waiting_product_edit_field)

@router.message(F.text, ScanStates.waiting_photo)
async def handle_text_scan(message: Message, state: FSMContext):
    """Обработка текстового ввода кода"""
    if not message.text:
        await message.answer("❌ Сообщение не содержит текста")
        return
    
    text = message.text.strip()
    
    # Получаем пользователя
    user = await UserManager.get_user(message.from_user.id)
    if not user:
        await message.answer("❌ Пользователь не найден")
        return
    
    # Проверяем специальные команды/кнопки в первую очередь
    current_state = await state.get_state()
    logger.info(f"Текущее состояние: {current_state}, текст: '{text}'")
    
    # Сначала проверяем кнопку НАЗАД (должна работать всегда)
    if text == "🔙 НАЗАД":
        await handle_back_button(message, state)
        return
    
    # Если пользователь в состоянии просмотра операций админа, обрабатываем отдельно
    if current_state == AdminMarkerStates.viewing_operations:
        logger.info(f"Обработка кнопки админского просмотра: '{text}'")
        # Проверяем кнопки из этого состояния
        if text == "✅ ВНЕСТИ ОПЕРАЦИЮ":
            await handle_admin_confirm_operation(message, state)
            return
        elif text == "📦 ПОИСК ТОВАРА":
            await handle_admin_search_product(message, state)
            return
        elif text == "🔍 СКАНИРОВАТЬ ЕЩЁ":
            await handle_admin_scan_another(message, state)
            return
        elif text == "🔙 НАЗАД":
            await state.clear()
            await state.set_state(ScanStates.waiting_photo)
            await message.answer(
                "📷 **СКАНИРОВАНИЕ И ПРОВЕРКА КОДОВ**\n\n"
                "Отправьте фото или введите код сборки.\n"
                "Для возврата в главное меню нажмите 🔙 НАЗАД",
                reply_markup=create_back_keyboard()
            )
            return
    
    # Проверяем другие специальные состояния
    if current_state == MarkerOperationStates.waiting_confirmation:
        logger.info(f"Обработка кнопки подтверждения маркировщика: '{text}'")
        if text in ["✅ ВНЕСТИ", "✅ ДА, ВНЕСТИ"]:
            await handle_marker_confirm(message, state)
            return
        elif text == "❌ ОТМЕНА":
            await handle_marker_cancel(message, state)
            return
    
    # Если мы здесь, то это должен быть код для сканирования
    logger.info(f"Ручной ввод кода: '{text}' от пользователя {user['first_name']}")

    # Сохраняем сканирование как ручной ввод
    await Database.execute('''
        INSERT INTO scans (user_id, code_type, code_value)
        VALUES (?, ?, ?)
    ''', (user['id'], "Ручной ввод", text))
    
    # Обновляем активность
    await UserManager.update_activity(user['telegram_id'])
    
    # Проверяем код сборки
    is_admin = user["role"] in ["admin", "specialist"]
    await check_assembly_code(message, text, user, state, is_admin)
    
    # ВАЖНО: НЕ возвращаемся в ScanStates.waiting_photo!
    # Состояние должно остаться таким, каким его установила check_assembly_code

@router.message(AdminMarkerStates.waiting_organization_filter)
async def handle_organization_filter_selection(message: Message, state: FSMContext):
    """Обработка выбора организации для фильтра"""
    if message.text == "🔙 НАЗАД":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    organization = None if message.text == "Все организации" else message.text
    data = await state.get_data()
    
    await message.answer("🔄 **Формирую Excel-отчет...**")
    
    try:
        # Генерация отчета
        excel_file = await generate_excel_report(
            start_date=data['start_date'],
            end_date=data['end_date'],
            organization=organization
        )
        
        # Отправка файла пользователю
        with open(excel_file, 'rb') as file:
            await message.answer_document(
                types.BufferedInputFile(file.read(), filename=os.path.basename(excel_file)),
                caption=f"📊 **Полный отчет по операциям**\n"
                       f"Период: {data['start_date'].strftime('%d.%m.%Y')} - {data['end_date'].strftime('%d.%m.%Y')}\n"
                       f"Организация: {organization or 'Все'}"
            )
        
        # Сохраняем путь к файлу для возможной отправки на почту
        await state.update_data(excel_file_path=excel_file)
        
        # Предлагаем отправить на почту
        keyboard = ReplyKeyboardMarkup(
            keyboard=[
                [KeyboardButton(text="📧 ОТПРАВИТЬ НА ПОЧТУ")],
                [KeyboardButton(text="🔙 В МЕНЮ")]
            ],
            resize_keyboard=True
        )
        
        await message.answer(
            "✅ Отчет сформирован! Хотите отправить его на почту?",
            reply_markup=keyboard
        )
        
    except Exception as e:
        logger.error(f"Ошибка генерации отчета: {e}")
        await message.answer(f"❌ Ошибка при формировании отчета: {str(e)[:100]}")
        await state.clear()

# ==================== ОБРАБОТЧИКИ ОТЧЕТОВ МАРКИРОВЩИКА ====================

@router.message(F.text == "📄 ОТЧЕТ ЗА СЕГОДНЯ")
async def handle_today_report(message: Message):
    """Обработка отчета за сегодня"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    await message.answer("📊 Генерация отчета за сегодня...")
    
    try:
        # Сегодняшняя дата
        today = date.today()
        
        # Генерируем отчет
        html_file = await generate_marker_html_report(
            user['telegram_id'], 
            today, 
            today
        )
        
        # Отправляем файл пользователю
        with open(html_file, 'rb') as f:
            await message.answer_document(
                types.BufferedInputFile(f.read(), filename=f"отчет_за_сегодня_{today.strftime('%d.%m.%Y')}.html"),
                caption=f"📄 Отчет за сегодня ({today.strftime('%d.%m.%Y')})",
                reply_markup=ReplyKeyboardMarkup(
                    keyboard=[[KeyboardButton(text="🔙 НАЗАД")]],
                    resize_keyboard=True
                )
            )
        
        # Удаляем временный файл
        try:
            os.remove(html_file)
        except:
            pass
        
    except ValueError as e:
        await message.answer(f"📭 {str(e)}")
    except Exception as e:
        logger.error(f"Ошибка генерации отчета за сегодня: {e}")
        await message.answer(f"❌ Ошибка при генерации отчета: {str(e)}")

@router.message(F.text == "📅 ОТЧЕТ ЗА ТЕКУЩИЙ МЕСЯЦ")
async def handle_current_month_report(message: Message):
    """Обработка отчета за текущий месяц"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    await message.answer("📊 Генерация отчета за текущий месяц...")
    
    try:
        # Первое число текущего месяца
        today = date.today()
        first_day_of_month = today.replace(day=1)
        
        # Генерируем отчет
        html_file = await generate_marker_html_report(
            user['telegram_id'], 
            first_day_of_month, 
            today
        )
        
        # Отправляем файл пользователю
        with open(html_file, 'rb') as f:
            await message.answer_document(
                types.BufferedInputFile(f.read(), filename=f"отчет_за_месяц_{today.strftime('%m.%Y')}.html"),
                caption=f"📄 Отчет за текущий месяц ({first_day_of_month.strftime('%d.%m.%Y')} - {today.strftime('%d.%m.%Y')})",
                reply_markup=ReplyKeyboardMarkup(
                    keyboard=[[KeyboardButton(text="🔙 НАЗАД")]],
                    resize_keyboard=True
                )
            )
        
        # Удаляем временный файл
        try:
            os.remove(html_file)
        except:
            pass
        
    except ValueError as e:
        await message.answer(f"📭 {str(e)}")
    except Exception as e:
        logger.error(f"Ошибка генерации отчета за месяц: {e}")
        await message.answer(f"❌ Ошибка при генерации отчета: {str(e)}")

@router.message(F.text == "📆 ОТЧЕТ ЗА ПЕРИОД")
async def handle_period_report_request(message: Message, state: FSMContext):
    """Запрос периода для отчета"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "marker":
        await message.answer("❌ Эта функция доступна только маркировщикам")
        return
    
    await message.answer(
        "📅 **ВЫБОР ПЕРИОДА ДЛЯ ОТЧЕТА**\n\n"
        "Введите начальную дату в формате **ДД.ММ.ГГГГ** (например, 01.12.2024):",
        reply_markup=ReplyKeyboardMarkup(
            keyboard=[[KeyboardButton(text="❌ ОТМЕНА")]],
            resize_keyboard=True
        )
    )
    await state.set_state(MarkerOperationStates.waiting_start_date)

@router.message(F.text == "🔙 В МЕНЮ")async def handle_back_to_menu(message: Message, state: FSMContext):    """Обработка кнопки возврата в главное меню"""    await state.clear()        user = await UserManager.get_user(message.from_user.id)    if user:        await show_main_menu(message, user)

@router.message(F.text == "📧 ОТПРАВИТЬ НА ПОЧТУ")
async def handle_send_to_email_button(message: Message):
    """Обработка отправки сформированного отчета на почту - БЕЗ ПРОВЕРКИ СОСТОЯНИЯ"""
    try:
        email_address = "shnyaka@eurotorg.by"
        
        # Ищем последний созданный Excel файл в папке excel_reports
        excel_reports_dir = 'excel_reports'
        if not os.path.exists(excel_reports_dir):
            await message.answer("❌ Папка с отчетами не найдена.")
            return
            
        # Ищем все Excel файлы
        excel_files = glob.glob(os.path.join(excel_reports_dir, '*.xlsx'))
        if not excel_files:
            await message.answer("❌ Excel файлы не найдены.")
            return
            
        # Берем самый свежий файл
        latest_file = max(excel_files, key=os.path.getmtime)
        
        await message.answer(f"📧 Отправка отчета на {email_address}...")
        
        success = await send_email_with_report(latest_file, email_address)
        
        if success:
            await message.answer(
                f"✅ **Отчет отправлен на почту!**\n\n"
                f"📧 Получатель: {email_address}\n"
                f"📎 Файл: {os.path.basename(latest_file)}",
                reply_markup=ReplyKeyboardMarkup(
                    keyboard=[[KeyboardButton(text="🔙 В МЕНЮ")]],
                    resize_keyboard=True
                )
            )
        else:
            await message.answer(
                f"❌ **Ошибка отправки отчета**",
                reply_markup=ReplyKeyboardMarkup(
                    keyboard=[[KeyboardButton(text="🔙 В МЕНЮ")]],
                    resize_keyboard=True
                )
            )
    
    except Exception as e:
        logger.error(f"Ошибка отправки отчета: {e}", exc_info=True)
        await message.answer(f"❌ Ошибка: {str(e)[:100]}")


# ==================== ПЛАНИРОВЩИКИ ====================

async def scheduled_email_check():
    """Планировщик проверки почты"""
    while True:
        try:
            now = datetime.now()
            check_time = config.get("email_check_time", "22:00")
            
            # Форматируем время для сравнения
            check_hour, check_minute = map(int, check_time.split(":"))
            check_datetime = now.replace(hour=check_hour, minute=check_minute, second=0, microsecond=0)
            
            # Если текущее время >= времени проверки
            if now >= check_datetime:
                logger.info("🕐 Проверяю почту на наличие отчетов и характеристик...")
                result = await EmailManager.check_all_emails()
                
                if result["status"] == "success":
                    logger.info(f"✅ Проверка почты завершена: {result['message']}")
                else:
                    logger.error(f"❌ Ошибка проверки почты: {result['message']}")
                
                # Ждем до следующего дня
                next_check = check_datetime + timedelta(days=1)
                wait_seconds = (next_check - now).total_seconds()
                logger.info(f"⏰ Следующая проверка через {wait_seconds/3600:.1f} часов")
                await asyncio.sleep(wait_seconds)
            else:
                # Ждем 1 минуту и проверяем снова
                await asyncio.sleep(60)
                
        except Exception as e:
            logger.error(f"Ошибка в планировщике: {e}")
            await asyncio.sleep(300)

async def scheduled_specs_check():
    """Планировщик проверки характеристик (упрощенный)"""
    while True:
        try:
            # Проверяем раз в 5 минут (настройка из конфига)
            interval = config.get("check_specs_interval", 300)
            
            logger.info("📦 Периодическая проверка характеристик...")
            
            # Просто ждем, основную проверку делает scheduled_email_check
            await asyncio.sleep(interval)
                
        except Exception as e:
            logger.error(f"Ошибка в планировщике характеристик: {e}")
            await asyncio.sleep(300)

# ==================== ЗАПУСК СИСТЕМЫ ====================

async def startup():
    """Запуск системы"""
    logger.info("🚀 Запуск системы...")
    
    try:
        # Инициализация БД (однократно)
        logger.info("🗄️ Инициализация базы данных...")
        await Database._initialize_db()
        
        # Проверяем наличие данных в БД для отчетов
        logger.info("🔄 Проверка данных отчетов в БД...")
        uch1_count = await Database.fetch_one("SELECT COUNT(*) FROM uch1_reports")
        uch2_count = await Database.fetch_one("SELECT COUNT(*) FROM uch2_reports")
        
        if uch1_count and uch1_count[0] > 0:
            logger.info(f"✅ В БД есть данные уч.1: {uch1_count[0]} записей")
        else:
            logger.info("⚠️ В БД нет данных уч.1")
            
        if uch2_count and uch2_count[0] > 0:
            logger.info(f"✅ В БД есть данные уч.2: {uch2_count[0]} записей")
        else:
            logger.info("⚠️ В БД нет данных уч.2")
        
        # Запуск планировщика проверки почты
        logger.info("📧 Запуск планировщика проверки почты...")
        asyncio.create_task(scheduled_email_check())
        
        # Запуск планировщика проверки характеристик товаров
        logger.info("📦 Запуск планировщика проверки характеристик...")
        asyncio.create_task(scheduled_specs_check())
        
        logger.info("✅ Система готова к работе")
        
    except Exception as e:
        logger.error(f"❌ Ошибка при запуске системы: {e}", exc_info=True)
        raise

async def shutdown():
    """Завершение работы системы"""
    logger.info("🛑 Завершение работы...")
    
    try:
        # Закрываем соединение с БД
        await Database.close()
        logger.info("✅ Соединение с БД закрыто")
        
        # Закрываем сессию бота
        await bot.session.close()
        logger.info("✅ Сессия бота закрыта")
        
    except Exception as e:
        logger.error(f"❌ Ошибка при завершении работы: {e}")
    
    logger.info("✅ Система остановлена")

@router.callback_query(F.data.startswith("details_"))async def handle_details_callback(callback_query: CallbackQuery, state: FSMContext):    """Обработка кнопок детализации - создает Excel"""    try:        data = callback_query.data                if data == "details_uch1":            section = "uch1"        elif data == "details_uch2":            section = "uch2"        elif data == "summary_details":            section = "summary"        else:            await callback_query.answer("❌ Неизвестный тип отчета")            return                await callback_query.answer("📊 Создание Excel отчета...")                # Генерируем Excel отчет        excel_file = await generate_uch_excel_report(section)                # Сохраняем путь к файлу и информацию об отчете        await state.update_data(            uch_excel_file=excel_file,            uch_section=section,            uch_file_saved=True  # Флаг, что файл сохранен        )                # Отправляем файл пользователю        with open(excel_file, 'rb') as f:            await callback_query.message.answer_document(                types.BufferedInputFile(f.read(), filename=os.path.basename(excel_file)),                caption=f"📊 Детальный отчет ({section})"            )                # Показываем кнопки действий        await show_uch_report_actions(callback_query.message, state)            except ValueError as e:        await callback_query.message.answer(f"📭 {str(e)}")        await callback_query.answer()    except Exception as e:        logger.error(f"Ошибка создания Excel отчета: {e}", exc_info=True)        await callback_query.message.answer(f"❌ Ошибка: {str(e)[:100]}")        await callback_query.answer()

# В методе show_uch_report_actions убираем кнопку промо:
async def show_uch_report_actions(message: Message, state: FSMContext):    """Показывает кнопки действий для отчетов участков"""    data = await state.get_data()    section = data.get('uch_section', '')        # Проверяем сохраненную почту пользователя    user_email = await UserEmailManager.get_user_email(message.from_user.id)        # Определяем текст для отчета    if section == "summary":        report_text = "сводный отчет"    elif section == "uch1":        report_text = "отчет Участка 1"    elif section == "uch2":        report_text = "отчет Участка 2"    else:        report_text = "отчет"        # Создаем клавиатуру    keyboard = []        # Кнопка отправки на почту    if user_email:        keyboard.append([KeyboardButton(text=f"📧 Отправить на {user_email}")])    else:        keyboard.append([KeyboardButton(text="📧 Выслать на почту")])        # Кнопка назад    keyboard.append([KeyboardButton(text="🔙 НАЗАД")])        reply_markup = ReplyKeyboardMarkup(        keyboard=keyboard,        resize_keyboard=True,        one_time_keyboard=True    )        await message.answer(        f"✅ **Excel {report_text} создан**\n\n"        f"Выберите действие:",        reply_markup=reply_markup    )

async def show_uch_report_actions(message: Message, state: FSMContext):
    """Показывает кнопки действий для отчетов участков"""
    data = await state.get_data()
    section = data.get('uch_section', '')
    
    # Проверяем сохраненную почту пользователя
    user_email = await UserEmailManager.get_user_email(message.from_user.id)
    
    text = f"📊 **ОТЧЕТ ДЛЯ УЧАСТКА {section.upper()} СОЗДАН**\n\n"
    
    # Создаем клавиатуру
    keyboard = []
   
    # Кнопка отправки на почту
    if user_email:
        keyboard.append([KeyboardButton(text=f"📧 Отправить на {user_email}")])
    else:
        keyboard.append([KeyboardButton(text="📧 Выслать на почту")])
    
    # Кнопка назад
    keyboard.append([KeyboardButton(text="🔙 НАЗАД")])
    
    reply_markup = ReplyKeyboardMarkup(
        keyboard=keyboard,
        resize_keyboard=True,
        one_time_keyboard=True
    )
    
    await message.answer(
        f"✅ **Excel отчет создан**\n\n"
        f"Выберите действие:",
        reply_markup=reply_markup
    )

@router.message(F.text == "📋 Детализация Уч.1")
async def handle_uch1_details_choice(message: Message, state: FSMContext):
    """Выбор детализации участка 1"""
    await state.update_data(report_section="uch1", report_promo=False)
    await generate_html_report_action(message, state)

@router.message(F.text == "📋 Детализация Уч.2")
async def handle_uch2_details_choice(message: Message, state: FSMContext):
    """Выбор детализации участка 2"""
    await state.update_data(report_section="uch2", report_promo=False)
    await generate_html_report_action(message, state)


async def show_uch1_details(message: Message, promo_only: bool = False):
    """Показать детализацию участка 1"""
    try:
        details = await CSVReportManager.get_uch1_details(promo_only)
        
        if not details:
            await message.answer("❌ Нет данных для отображения")
            return
        
        title = "📋 **ДЕТАЛИЗАЦИЯ УЧАСТОК 1**"
        if promo_only:
            title = "🎯 **ДЕТАЛИЗАЦИЯ ПРОМО УЧАСТОК 1**"
        
        text = f"{title}\n\n"
        
        total_quantity = 0
        for i, detail in enumerate(details[:50], 1):  # Ограничиваем 50 позициями
            product_name = detail['product_name'][:40] + "..." if len(detail['product_name']) > 40 else detail['product_name']
            text += f"{i}. **{detail['product_code']}**\n"
            text += f"   📝 {product_name}\n"
            text += f"   📦 {detail['quantity']:,} шт. | 📋 {detail['status']}\n".replace(',', ' ')
            if detail['promo'] and not promo_only:
                text += f"   🎯 Промо: {detail['promo']}\n"
            text += "\n"
            total_quantity += detail['quantity']
        
        if len(details) > 50:
            text += f"\n... и еще {len(details) - 50} позиций\n"
        
        text += f"\n📊 **ИТОГО:** {len(details)} позиций, {total_quantity:,} шт.".replace(',', ' ')
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка показа детализации уч.1: {e}")
        await message.answer("❌ Ошибка при получении детализации")

async def show_uch2_details(message: Message):
    """Показать детализацию участка 2"""
    try:
        details = await CSVReportManager.get_uch2_details()
        
        if not details:
            await message.answer("❌ Нет данных для отображения")
            return
        
        text = "📋 **ДЕТАЛИЗАЦИЯ УЧАСТОК 2**\n\n"
        
        total_quantity = 0
        for i, detail in enumerate(details[:50], 1):  # Ограничиваем 50 позициями
            product_name = detail['product_name'][:40] + "..." if len(detail['product_name']) > 40 else detail['product_name']
            text += f"{i}. **{detail['product_code']}**\n"
            text += f"   📝 {product_name}\n"
            text += f"   📦 {detail['quantity']:,} шт. | 📋 {detail['status']}\n".replace(',', ' ')
            if detail['end_date']:
                text += f"   📅 Окончание: {detail['end_date']}\n"
            text += "\n"
            total_quantity += detail['quantity']
        
        if len(details) > 50:
            text += f"\n... и еще {len(details) - 50} позиций\n"
        
        text += f"\n📊 **ИТОГО:** {len(details)} позиций, {total_quantity:,} шт.".replace(',', ' ')
        
        await message.answer(text)
        
    except Exception as e:
        logger.error(f"Ошибка показа детализации уч.2: {e}")
        await message.answer("❌ Ошибка при получении детализации")

@router.callback_query(F.data == "summary_details")async def handle_summary_details(callback_query: CallbackQuery, state: FSMContext):    """Обработка детализации сводного отчета"""    try:        await callback_query.answer("📊 Создание сводного отчета...")                # Генерируем Excel отчет        excel_file = await generate_uch_excel_report("summary")                # Сохраняем путь к файлу в состоянии        await state.update_data(            uch_excel_file=excel_file,            uch_section="summary",            uch_file_saved=True        )                # Отправляем файл пользователю        with open(excel_file, 'rb') as f:            await callback_query.message.answer_document(                types.BufferedInputFile(f.read(), filename=os.path.basename(excel_file)),                caption="📊 **ДЕТАЛЬНЫЙ СВОДНЫЙ ОТЧЕТ**"            )                # Показываем кнопки действий        await show_uch_report_actions(callback_query.message, state)            except ValueError as e:        await callback_query.message.answer(f"📭 {str(e)}")        await callback_query.answer()    except Exception as e:        logger.error(f"Ошибка создания сводного отчета: {e}", exc_info=True)        await callback_query.message.answer(f"❌ Ошибка: {str(e)[:100]}")        await callback_query.answer()

@router.callback_query(F.data == "summary_details")
async def handle_summary_details(callback_query: CallbackQuery, state: FSMContext):
    """Обработка детализации сводного отчета"""
    try:
        await callback_query.answer("Подготовка отчета...")
        
        # Проверяем сохраненную почту пользователя
        user_email = await UserEmailManager.get_user_email(callback_query.from_user.id)
        
        if user_email:
            # Предлагаем использовать сохраненную почту
            await callback_query.message.answer(
                f"📧 **ОТПРАВКА ОТЧЕТА НА ПОЧТУ**\n\n"
                f"Найдена ваша сохраненная почта: **{user_email}**\n\n"
                f"Отправить отчет на эту почту?",
                reply_markup=InlineKeyboardMarkup(
                    inline_keyboard=[
                        [
                            InlineKeyboardButton(text="✅ Да", callback_data="send_report_yes"),
                            InlineKeyboardButton(text="🔄 Изменить", callback_data="send_report_change")
                        ],
                        [
                            InlineKeyboardButton(text="❌ Отмена", callback_data="send_report_cancel")
                        ]
                    ]
                )
            )
        else:
            # Если почты нет, запрашиваем ее
            await callback_query.message.answer(
                "📧 **ОТПРАВКА ОТЧЕТА НА ПОЧТУ**\n\n"
                "Введите email для отправки отчета:",
                reply_markup=create_cancel_keyboard()
            )
            await state.set_state(ProductStates.waiting_report_email)
        
    except Exception as e:
        logger.error(f"Ошибка детализации сводного отчета: {e}")
        await callback_query.message.answer("❌ Ошибка при подготовке отчета")

@router.message(ProductStates.waiting_report_email)
async def handle_report_email_input(message: Message, state: FSMContext):
    """Обработка ввода email для отправки отчета"""
    if message.text == "❌ Отмена":
        await state.clear()
        user = await UserManager.get_user(message.from_user.id)
        if user:
            await show_main_menu(message, user)
        return
    
    email = message.text.strip().lower()
    
    # Простая валидация email
    if '@' not in email or '.' not in email:
        await message.answer("❌ Неверный формат email. Попробуйте снова:")
        return
    
    data = await state.get_data()
    report_type = data.get('report_type')
    
    if report_type == "uch":
        # Отправка отчета участков
        excel_file = data.get('uch_file')
        section = data.get('uch_section', '')
        promo_only = data.get('uch_promo_only', False)
        
        if not excel_file or not os.path.exists(excel_file):
            await message.answer("❌ Файл отчета не найден")
            await state.clear()
            return
        
        await send_uch_report_to_email(message, state, excel_file, email, section, promo_only)
    else:
        # Другие типы отчетов (если есть)
        await message.answer("❌ Неизвестный тип отчета")
    
    await state.clear()

async def main():
    """Главная функция"""
    # Проверка токена
    if not config["bot_token"]:
        logger.error("❌ Токен бота не указан в config.json")
        print("Создайте файл config.json с содержимым:")
        print(json.dumps({
            "bot_token": "ВАШ_ТОКЕН_БОТА",
            "admin_ids": [385691644],
            "email_check_time": "22:00",
            "cache_max_age_hours": 24,
            "auto_download_reports": True,
            "check_specs_interval": 300,
            "check_reports_interval": 86400,
            "email_settings": EMAIL_SETTINGS
        }, indent=2, ensure_ascii=False))
        sys.exit(1)
    
    try:
        await startup()
        
        # Запускаем бота
        await dp.start_polling(bot)
        
    except KeyboardInterrupt:
        logger.info("Получен сигнал завершения")
    except Exception as e:
        logger.error(f"Критическая ошибка: {e}", exc_info=True)
    finally:
        await shutdown()

# ==================== КОМАНДЫ АДМИНИСТРАТОРА ====================

@router.message(Command("check_duplicates"))
async def cmd_check_duplicates(message: Message):
    """Проверка дубликатов в базе (только для админов)"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "admin":
        await message.answer("❌ Команда доступна только администраторам")
        return
    
    try:
        # Находим дубликаты
        duplicates = await Database.fetch_all('''
            SELECT assembly_code, product_code, COUNT(*) as count,
                   GROUP_CONCAT(DISTINCT user_full_name) as users,
                   MIN(operation_date) as first_date,
                   MAX(operation_date) as last_date
            FROM marker_operations 
            GROUP BY assembly_code, product_code
            HAVING COUNT(*) > 1
            ORDER BY count DESC
            LIMIT 20
        ''')
        
        if not duplicates:
            await message.answer("✅ **ДУБЛИКАТОВ НЕ НАЙДЕНО**\n\nБаза данных чиста.")
            return
        
        duplicate_text = f"🔍 **НАЙДЕНО ДУБЛИКАТОВ:** {len(duplicates)}\n\n"
        
        for i, (assembly_code, product_code, count, users, first_date, last_date) in enumerate(duplicates, 1):
            first_str = format_time_for_display(first_date)
            last_str = format_time_for_display(last_date)
            
            duplicate_text += f"**{i}. {assembly_code} - {product_code}**\n"
            duplicate_text += f"   🚫 Копий: **{count}**\n"
            duplicate_text += f"   👤 Пользователи: {users[:50]}...\n" if len(users) > 50 else f"   👤 Пользователи: {users}\n"
            duplicate_text += f"   📅 Первый: {first_str}\n"
            duplicate_text += f"   📅 Последний: {last_str}\n\n"
        
        duplicate_text += "⚠️ **Уникальный индекс предотвращает новые дубликаты**"
        
        await message.answer(duplicate_text)
        
    except Exception as e:
        logger.error(f"Ошибка проверки дубликатов: {e}")
        await message.answer("❌ Ошибка при проверке дубликатов")
# В разделе с другими командами админа, например после cmd_check_duplicates@router.message(Command("recalc_product"))async def cmd_recalc_product(message: Message):    """Ручной перерасчет операций для товара"""    user = await UserManager.get_user(message.from_user.id)    if not user or user["role"] not in ["admin", "specialist"]:        await message.answer("❌ Команда доступна только администраторам и специалистам")        return        # Разбираем команду: /recalc_product <код товара>    args = message.text.split()    if len(args) < 2:        await message.answer("❌ Использование: /recalc_product <код товара>")        return        product_code = args[1]        await message.answer(f"🔄 Начинаю перерасчет операций для товара {product_code}...")        try:        success = await ProductManager.recalculate_marker_operations(product_code)                if success:            await message.answer(f"✅ Перерасчет операций для товара {product_code} завершен успешно")        else:            await message.answer(f"❌ Ошибка при перерасчете операций для товара {product_code}")                except Exception as e:        logger.error(f"Ошибка перерасчета: {e}")        await message.answer(f"❌ Ошибка: {str(e)}")        @router.message(Command("recalc_all"))async def cmd_recalc_all(message: Message):    """Массовый перерасчет всех операций"""    user = await UserManager.get_user(message.from_user.id)    if not user or user["role"] not in ["admin", "specialist"]:        await message.answer("❌ Команда доступна только администраторам и специалистам")        return        await message.answer("🔄 Начинаю массовый перерасчет всех операций...\nЭто может занять некоторое время.")        try:        # Получаем все уникальные коды товаров из операций        product_codes = await Database.fetch_all('''            SELECT DISTINCT product_code             FROM marker_operations            ORDER BY product_code        ''')                if not product_codes:            await message.answer("✅ Нет операций для перерасчета")            return                total_products = len(product_codes)        success_count = 0        error_count = 0                await message.answer(f"📊 Найдено товаров: {total_products}")                # Перерасчет по каждому товару        for idx, (product_code,) in enumerate(product_codes, 1):            try:                await message.answer(f"🔄 [{idx}/{total_products}] Обработка товара: {product_code}")                                success = await ProductManager.recalculate_marker_operations(product_code)                                if success:                    success_count += 1                else:                    error_count += 1                                    # Пауза чтобы не перегружать                await asyncio.sleep(0.5)                            except Exception as e:                logger.error(f"Ошибка перерасчета товара {product_code}: {e}")                error_count += 1                await message.answer(            f"📊 **МАССОВЫЙ ПЕРЕРАСЧЕТ ЗАВЕРШЕН**\n\n"            f"• Всего товаров: {total_products}\n"            f"• Успешно: {success_count}\n"            f"• С ошибками: {error_count}\n\n"            f"✅ Обновлены данные во всех операциях маркировщиков"        )            except Exception as e:        logger.error(f"Ошибка массового перерасчета: {e}")        await message.answer(f"❌ Ошибка: {str(e)}")
@router.message(Command("clean_duplicates"))
async def cmd_clean_duplicates(message: Message):
    """Очистка дубликатов (только для админов)"""
    user = await UserManager.get_user(message.from_user.id)
    if not user or user["role"] != "admin":
        await message.answer("❌ Команда доступна только администраторам")
        return
    
    try:
        # Сначала проверяем
        duplicates = await Database.fetch_all('''
            SELECT assembly_code, product_code, COUNT(*) as count
            FROM marker_operations 
            GROUP BY assembly_code, product_code
            HAVING COUNT(*) > 1
        ''')
        
        if not duplicates:
            await message.answer("✅ Дубликатов не найдено")
            return
        
        total_duplicates = len(duplicates)
        total_rows = sum(count for _, _, count in duplicates)
        
        # Создаем временную таблицу с уникальными записями
        await Database.execute('''
            CREATE TEMPORARY TABLE temp_unique_operations AS
            SELECT MIN(id) as keep_id
            FROM marker_operations 
            GROUP BY assembly_code, product_code
        ''')
        
        # Подсчитываем сколько будет удалено
        to_delete = total_rows - total_duplicates
        
        # Удаляем дубликаты
        await Database.execute('''
            DELETE FROM marker_operations 
            WHERE id NOT IN (SELECT keep_id FROM temp_unique_operations)
        ''')
        
        # Удаляем временную таблицу
        await Database.execute('DROP TABLE temp_unique_operations')
        
        await message.answer(
            f"✅ **ДУБЛИКАТЫ ОЧИЩЕНЫ**\n\n"
            f"📊 **СТАТИСТИКА:**\n"
            f"• Найдено дублирующих комбинаций: {total_duplicates}\n"
            f"• Всего записей до очистки: {total_rows}\n"
            f"• Удалено записей: {to_delete}\n"
            f"• Оставлено записей: {total_duplicates}\n\n"
            f"✅ База данных теперь содержит только уникальные записи."
        )
        
    except Exception as e:
        logger.error(f"Ошибка очистки дубликатов: {e}")
        await message.answer(f"❌ Ошибка при очистке дубликатов: {str(e)}")

if __name__ == "__main__":
    asyncio.run(main())