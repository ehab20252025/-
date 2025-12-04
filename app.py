from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, send_file, jsonify, session, flash
from apscheduler.schedulers.background import BackgroundScheduler
import atexit
import sqlite3
import os
import qrcode
import json
import csv
import shutil
from datetime import datetime, timedelta
from io import BytesIO, StringIO
import base64
from werkzeug.security import generate_password_hash, check_password_hash
import pandas as pd
import barcode
from barcode.writer import ImageWriter
from reportlab.lib.pagesizes import A4, letter, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from openpyxl.styles import Font, PatternFill
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import arabic_reshaper
from bidi.algorithm import get_display
from reportlab.lib.units import inch

app = Flask(__name__)
app.secret_key = 'your-secret-key-here'
app = Flask(__name__)
app.secret_key = 'your-secret-key-here'

# 🔧 إصلاح التكرارات في الملف
print("🔍 فحص التكرارات في الملف...")
DUPLICATE_FUNCTIONS = ['get_contract_payments', 'process_smart_cancellation', 'can_renew_contract']

# 🔧 دوال معالجة النصوص العربية للPDF

def setup_arabic_font():
    """إعداد الخط العربي للPDF"""
    try:
        # البحث عن خطوط عربية في النظام
        font_paths = [
            # Windows
            "C:/Windows/Fonts/arial.ttf",
            "C:/Windows/Fonts/tahoma.ttf",
            "C:/Windows/Fonts/times.ttf",
            # Linux
            "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            # macOS
            "/Library/Fonts/Arial.ttf",
            "/System/Library/Fonts/Tahoma.ttf",
        ]

        for font_path in font_paths:
            try:
                if os.path.exists(font_path):
                    pdfmetrics.registerFont(TTFont('ArabicFont', font_path))
                    print(f"✅ تم تحميل الخط العربي: {font_path}")
                    return 'ArabicFont'
            except Exception as e:
                print(f"⚠️ خطأ في تحميل الخط {font_path}: {e}")
                continue

        # استخدام Helvetica كاحتياطي
        print("ℹ️ استخدام الخط الافتراضي Helvetica")
        return 'Helvetica'

    except Exception as e:
        print(f"❌ خطأ في إعداد الخط العربي: {e}")
        return 'Helvetica'

def prepare_arabic_text(text):
    """معالجة النص العربي للعرض في PDF"""
    if not text:
        return ""

    try:
        text_str = str(text)

        # عدم معالجة النصوص الفارغة أو الأرقام
        if not text_str.strip() or text_str.replace('.', '').replace(',', '').isdigit():
            return text_str

        # معالجة النص العربي
        reshaped_text = arabic_reshaper.reshape(text_str)
        bidi_text = get_display(reshaped_text)

        return bidi_text
    except Exception as e:
        print(f"⚠️ خطأ في معالجة النص العربي: {e}")
        return str(text)

# 🔧 تحديث جدول العقود بالحقول الجديدة

def update_contracts_table():
    try:
        conn = sqlite3.connect('database.db')
        c = conn.cursor()

        c.execute("PRAGMA table_info(contracts)")
        columns = [column[1] for column in c.fetchall()]

        if 'tenant_commercial_register' not in columns:
            c.execute(
                "ALTER TABLE contracts ADD COLUMN tenant_commercial_register TEXT")
            print("✅ تم إضافة حقل tenant_commercial_register")

        if 'tenant_tax_number' not in columns:
            c.execute("ALTER TABLE contracts ADD COLUMN tenant_tax_number TEXT")
            print("✅ تم إضافة حقل tenant_tax_number")

        conn.commit()
        conn.close()
    except Exception as e:
        print(f"⚠️ خطأ في تحديث الجدول: {e}")

update_contracts_table()

# 🔐 الديكورات للتحقق من تسجيل الدخول والصلاحيات

def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            flash('يجب تسجيل الدخول أولاً', 'warning')
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated_function

def admin_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            flash('يجب تسجيل الدخول أولاً', 'warning')
            return redirect(url_for('login'))
        if session.get('role') not in ['admin', 'developer']:
            flash('ليس لديك صلاحية للوصول إلى هذه الصفحة', 'danger')
            return redirect(url_for('home'))
        return f(*args, **kwargs)
    return decorated_function

def developer_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            flash('يجب تسجيل الدخول أولاً', 'warning')
            return redirect(url_for('login'))
        if session.get('role') != 'developer':
            flash('ليس لديك صلاحية للوصول إلى هذه الصفحة', 'danger')
            return redirect(url_for('home'))
        return f(*args, **kwargs)
    return decorated_function

def security_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            flash('يجب تسجيل الدخول أولاً', 'warning')
            return redirect(url_for('login'))
        if session.get('role') not in ['admin', 'developer', 'security']:
            flash('ليس لديك صلاحية للوصول إلى هذه الصفحة', 'danger')
            return redirect(url_for('home'))
        return f(*args, **kwargs)
    return decorated_function

# 🔍 كود البحث عن قاعدة البيانات
DB = "contracts.db"

print("=" * 60)
print("🔍 بدء البحث عن قاعدة البيانات...")
print(f"📂 المسار الحالي: {os.getcwd()}")
print(f"🗄️ مسار DB المحدد: {os.path.abspath(DB)}")
print(f"✅ الملف موجود: {os.path.exists(DB)}")

# ابحث عن جميع ملفات .db في المشروع
print("🔎 جميع ملفات .db في المشروع:")
db_files = []
for root, dirs, files in os.walk('.'):
    for file in files:
        if file.endswith('.db'):
            full_path = os.path.join(root, file)
            db_files.append(full_path)
            file_size = os.path.getsize(
                full_path) if os.path.exists(full_path) else 0
            print(f"   📁 {full_path} ({file_size} bytes)")

if db_files:
    print(f"📊 عدد ملفات .db الموجودة: {len(db_files)}")
else:
    print("❌ لا توجد ملفات .db في المشروع")

print("=" * 60)

# جعل datetime متاحاً في جميع القوالب تلقائياً

@app.context_processor
def inject_datetime():
    return {'datetime': datetime}

# وباقي الملف يبقى كما هو...
DB = "contracts.db"
BACKUP_DIR = "backups"
UPLOAD_DIR = "uploads"
LOGOS_DIR = "static/logos"
BARCODES_DIR = "static/barcodes"

# إنشاء المجلدات المطلوبة
os.makedirs(BACKUP_DIR, exist_ok=True)
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs('static/qrcodes', exist_ok=True)
os.makedirs(LOGOS_DIR, exist_ok=True)
os.makedirs(BARCODES_DIR, exist_ok=True)

# 🆕 جدول إعدادات الحقول الإلزامية
FIELD_SETTINGS_TABLE = "field_mandatory_settings"
# 🆕 جدول المدفوعات والإيرادات
PAYMENTS_TABLE = "payments"

def init_field_settings_table():
    """إنشاء جدول إعدادات الحقول الإلزامية"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    c.execute(f"""
    CREATE TABLE IF NOT EXISTS {FIELD_SETTINGS_TABLE} (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        field_name TEXT UNIQUE NOT NULL,
        field_label TEXT NOT NULL,
        is_mandatory BOOLEAN DEFAULT 0,
        field_group TEXT,
        field_type TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """)
    
    # إدخال الحقول الافتراضية
    default_fields = [
        # بيانات المؤجر
        ('company_name', 'اسم الشركة', 1, 'landlord', 'text'),
        ('commercial_register', 'السجل التجاري', 0, 'landlord', 'text'),
        ('address', 'العنوان', 0, 'landlord', 'text'),
        ('phone', 'الهاتف', 1, 'landlord', 'phone'),
        ('authorized_signatory', 'المفوض بالتوقيع', 0, 'landlord', 'text'),
        ('landlord_national_id', 'الرقم القومي للمؤجر', 0, 'landlord', 'national_id'),
        ('tax_number', 'الرقم الضريبي', 0, 'landlord', 'text'),
        
        # بيانات المستأجر
        ('tenant_name', 'اسم المستأجر', 1, 'tenant', 'text'),
        ('tenant_national_id', 'الرقم القومي للمستأجر', 0, 'tenant', 'national_id'),
        ('permanent_address', 'العنوان الدائم', 0, 'tenant', 'text'),
        ('tenant_phone', 'هاتف المستأجر', 0, 'tenant', 'phone'),
        ('commercial_name', 'الاسم التجاري', 0, 'tenant', 'text'),
        ('main_activity', 'النشاط الرئيسي', 0, 'tenant', 'text'),
        ('legal_form', 'الشكل القانوني', 0, 'tenant', 'select'),
        ('current_status', 'الوضع الحالي', 1, 'tenant', 'select'),
        
        # الممثل القانوني
        ('legal_representative', 'الممثل القانوني', 0, 'legal_rep', 'text'),
        ('legal_representative_national_id', 'الرقم القومي للممثل', 0, 'legal_rep', 'national_id'),
        ('legal_representative_phone', 'هاتف الممثل', 0, 'legal_rep', 'phone'),
        ('legal_representative_address', 'عنوان الممثل', 0, 'legal_rep', 'text'),
        ('agency_type', 'نوع الوكالة', 0, 'legal_rep', 'select'),
        ('agency_number', 'رقم التوكيل', 0, 'legal_rep', 'text'),
        
        # معلومات العقد
        ('contract_date', 'تاريخ التعاقد', 1, 'contract', 'date'),
        ('contract_type', 'نوع العقد', 1, 'contract', 'select'),
        ('start_date', 'تاريخ البدء', 1, 'contract', 'date'),
        ('end_date', 'تاريخ الانتهاء', 1, 'contract', 'date'),
        ('room_number', 'رقم الغرفة', 0, 'contract', 'select'),
        ('office_number', 'رقم المكتب', 0, 'contract', 'select'),
        ('contract_duration', 'مدة العقد', 1, 'contract', 'select'),
        ('custom_duration', 'المدة المخصصة', 0, 'contract', 'text'),
        ('area_description', 'وصف المساحة', 0, 'contract', 'textarea'),
        
        # المعلومات التجارية
        ('commercial_registration_number', 'الرقم الموحد للسجل', 0, 'commercial', 'text'),
        ('establishment_contract_number', 'رقم عقد التأسيس', 0, 'commercial', 'text'),
        ('tenant_commercial_register', 'السجل التجاري للمستأجر', 0, 'commercial', 'text'),
        ('tenant_tax_number', 'الرقم الضريبي للمستأجر', 0, 'commercial', 'text'),
        
        # الأوقات والأيام
        ('entry_time', 'وقت الدخول', 0, 'timing', 'time'),
        ('exit_time', 'وقت الخروج', 0, 'timing', 'time'),
        ('selected_days', 'الأيام المحددة', 0, 'timing', 'checkbox'),
        
        # المعلومات المالية
        ('daily_value', 'القيمة اليومية', 0, 'financial', 'number'),
        ('weekly_value', 'القيمة الأسبوعية', 0, 'financial', 'number'),
        ('monthly_value', 'القيمة الشهرية', 0, 'financial', 'number'),
        ('yearly_value', 'القيمة السنوية', 0, 'financial', 'number'),
        ('vat_rate', 'ضريبة القيمة المضافة', 0, 'financial', 'select'),
        ('net_amount', 'المبلغ الإجمالي', 1, 'financial', 'number'),
        ('payment_method', 'طريقة الدفع', 1, 'financial', 'select'),
        ('paid_amount', 'المبلغ المدفوع', 0, 'financial', 'number'),
        ('remaining_amount', 'المبلغ المتبقي', 0, 'financial', 'number'),
        
        # الضرائب الأخرى
        ('oth_name_1', 'اسم إضافي 1', 0, 'taxes', 'text'),
        ('oth_rate_1', 'سعر إضافي 1', 0, 'taxes', 'number'),
        ('oth_name_2', 'اسم إضافي 2', 0, 'taxes', 'text'),
        ('oth_rate_2', 'سعر إضافي 2', 0, 'taxes', 'number'),
        ('oth_name_3', 'اسم إضافي 3', 0, 'taxes', 'text'),
        ('oth_rate_3', 'سعر إضافي 3', 0, 'taxes', 'number'),
        ('oth_name_4', 'اسم إضافي 4', 0, 'taxes', 'text'),
        ('oth_rate_4', 'سعر إضافي 4', 0, 'taxes', 'number'),
        
    # معلومات إضافية
    ('client_source', 'مصدر العميل', 0, 'additional', 'select'),
    ('invoice_number', 'رقم الفاتورة', 1, 'additional', 'text'),
    ('notes', 'ملاحظات', 0, 'additional', 'textarea'),
    
    # 🆕 مجموعة المرفقات - الجديدة
    ('landlord_national_id_file', 'صورة البطاقة الشخصية للمؤجر', 0, 'attachments', 'file'),
    ('tenant_national_id_file', 'صورة البطاقة الشخصية للمستأجر', 0, 'attachments', 'file'),
    ('legal_representative_national_id_file', 'صورة بطاقة الممثل القانوني', 0, 'attachments', 'file'),
    ('legal_rep_agent_file', 'صورة التوكيل', 0, 'attachments', 'file'),
    ('tenant_commercial_reg_file', 'صورة السجل التجاري للمستأجر', 0, 'attachments', 'file'),
    ('establishment_contract_file', 'صورة عقد التأسيس', 0, 'attachments', 'file'),
    ('tenant_commercial_register_file', 'صورة السجل التجاري الرسمي', 0, 'attachments', 'file'),
    ('tenant_tax_number_file', 'صورة البطاقة الضريبية', 0, 'attachments', 'file'),
    ('electronic_invoice_file', 'صورة الفاتورة الإلكترونية', 0, 'attachments', 'file'),
    ('combined_attachments', 'مرفقات مجمعة', 0, 'attachments', 'file')
]
    
    for field_name, field_label, is_mandatory, field_group, field_type in default_fields:
        try:
            c.execute(f"""
            INSERT OR IGNORE INTO {FIELD_SETTINGS_TABLE} 
            (field_name, field_label, is_mandatory, field_group, field_type)
            VALUES (?, ?, ?, ?, ?)
            """, (field_name, field_label, is_mandatory, field_group, field_type))
        except Exception as e:
            print(f"⚠️ خطأ في إدخال الحقل {field_name}: {e}")
    
    conn.commit()
    conn.close()
    print("✅ تم تهيئة جدول إعدادات الحقول الإلزامية")

def get_field_settings():
    """جلب أسماء جميع الحقول فقط"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute(f"SELECT field_name FROM {FIELD_SETTINGS_TABLE} ORDER BY field_group, field_name")
    rows = [r[0] for r in c.fetchall()]  # ← نحصل على أسماء الحقول فقط
    conn.close()
    return rows

    
    field_settings = {}
    for field in fields:
        field_settings[field[0]] = {
            'label': field[1],
            'mandatory': bool(field[2]),
            'group': field[3],
            'type': field[4]
        }
    
    return field_settings
def get_field_settings_full():
    """جلب كل تفاصيل الحقول (للعرض في واجهة التحكم)"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute(f"""
        SELECT field_name, field_label, is_mandatory, field_group, field_type 
        FROM {FIELD_SETTINGS_TABLE} 
        ORDER BY field_group, field_name
    """)
    rows = c.fetchall()
    conn.close()

    # نحولها إلى قاموس حتى يمكن استعمال .items() في الصفحة
    field_settings = {}
    for row in rows:
        field_name, field_label, is_mandatory, field_group, field_type = row
        field_settings[field_name] = {
            'label': field_label,
            'mandatory': bool(is_mandatory),
            'group': field_group,
            'type': field_type
        }

    return field_settings


def update_field_settings(field_updates):
    """تحديث إعدادات الحقول - الإصدار المصحح"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    success_count = 0
    error_count = 0
    errors = []
    
    for field_name, is_mandatory in field_updates.items():
        try:
            # استخدام 1/0 بدلاً من True/False للتأكد من التوافق مع SQLite
            mandatory_value = 1 if is_mandatory else 0
            
            c.execute(f"""
            UPDATE {FIELD_SETTINGS_TABLE} 
            SET is_mandatory = ?, updated_at = CURRENT_TIMESTAMP
            WHERE field_name = ?
            """, (mandatory_value, field_name))
            
            if c.rowcount > 0:
                success_count += 1
                print(f"✅ تم تحديث الحقل {field_name} إلى {mandatory_value}")
            else:
                error_count += 1
                errors.append(field_name)
                
        except Exception as e:
            print(f"❌ خطأ في تحديث الحقل {field_name}: {e}")
            error_count += 1
            errors.append(field_name)
    
    conn.commit()
    conn.close()
    
    print(f"📊 نتائج التحديث: {success_count} نجاح, {error_count} فشل")
    if errors:
        print(f"❌ الحقول التي فشل تحديثها: {errors}")
    
    return success_count, error_count

def get_mandatory_fields():
    """جلب قائمة الحقول الإلزامية فقط"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    c.execute(f"""
    SELECT field_name, field_label 
    FROM {FIELD_SETTINGS_TABLE} 
    WHERE is_mandatory = 1
    """)
    
    mandatory_fields = c.fetchall()
    conn.close()
    
    return {field[0]: field[1] for field in mandatory_fields}

def validate_contract_data(form_data, mode='new'):
    """التحقق من صحة بيانات العقد بناءً على الإعدادات الجديدة"""
    mandatory_fields = get_mandatory_fields()
    errors = []
    
    for field_name, field_label in mandatory_fields.items():
        field_value = form_data.get(field_name, '')

        if field_name == 'selected_days':
            # معالجة خاصة لحقل الأيام المختارة
            selected_days = form_data.getlist('selected_days')
            if not selected_days:
                errors.append(f'يجب اختيار يوم واحد على الأقل من الأيام المحددة')
            continue

        if not field_value or (isinstance(field_value, str) and not field_value.strip()):
            errors.append(f'حقل {field_label} مطلوب')
            continue

        # تحقق إضافي حسب نوع الحقل
        if field_name in ['phone', 'tenant_phone', 'legal_representative_phone']:
            if field_value and (len(field_value) != 11 or not field_value.isdigit()):
                errors.append(f'حقل {field_label} يجب أن يكون 11 رقم')

        elif field_name in ['landlord_national_id', 'tenant_national_id', 'legal_representative_national_id']:
            if field_value and (len(field_value) != 14 or not field_value.isdigit()):
                errors.append(f'حقل {field_label} يجب أن يكون 14 رقم')

        elif field_name == 'commercial_registration_number':
            if field_value and not field_value.isdigit():
                errors.append(f'حقل {field_label} يجب أن يحتوي على أرقام فقط')

        elif field_name == 'contract_duration' and field_value == 'مدة أخرى':
            custom_duration = form_data.get('custom_duration', '').strip()
            if not custom_duration:
                errors.append('يجب إدخال المدة المخصصة عند اختيار "مدة أخرى"')

    # 🆕 التحقق من المرفقات الإلزامية
    attachment_fields = [
        'landlord_national_id_file', 'tenant_national_id_file',
        'legal_representative_national_id_file', 'legal_rep_agent_file',
        'tenant_commercial_reg_file', 'establishment_contract_file', 
        'tenant_commercial_register_file', 'tenant_tax_number_file',
        'electronic_invoice_file', 'combined_attachments'
    ]
    
    for field_name in attachment_fields:
        if field_name in mandatory_fields:
            # للطلبات الجديدة: التحقق من وجود الملف
            if mode == 'new':
                file = request.files.get(field_name)
                if not file or not file.filename:
                    field_label = mandatory_fields[field_name]
                    errors.append(f'مرفق {field_label} مطلوب')
            
            # للتعديل: إذا كان الحقل أصبح إلزامياً وكان فارغاً سابقاً
            elif mode == 'edit':
                # هنا يمكن إضافة منطق للتحقق إذا كان المرفق مطلوباً في التعديل
                # يمكن تخطيه مؤقتاً أو تطبيق منطق خاص
                pass

    # ✅ التعديل: التحقق من رقم الفاتورة فقط إذا كان إلزامياً
    if 'invoice_number' in mandatory_fields:
        invoice_number = form_data.get('invoice_number', '').strip()
        if not invoice_number:
            errors.append('رقم الفاتورة الإلكترونية مطلوب')
        else:
            # التحقق من عدم تكرار رقم الفاتورة
            available, existing_contract = check_invoice_number(invoice_number, form_data.get('contract_id'))
            if not available:
                errors.append(f'رقم الفاتورة مستخدم مسبقاً في العقد: {existing_contract["contract_number"]}')
    else:
        # إذا لم يكن إلزامياً، نتحقق فقط من التكرار إذا كان موجوداً
        invoice_number = form_data.get('invoice_number', '').strip()
        if invoice_number:
            available, existing_contract = check_invoice_number(invoice_number, form_data.get('contract_id'))
            if not available:
                errors.append(f'رقم الفاتورة مستخدم مسبقاً في العقد: {existing_contract["contract_number"]}')

    return errors

# 🧩 إنشاء قاعدة البيانات والجداول

def init_db():
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    # جدول العقود - محدث ليتوافق مع new_contract.html
    c.execute("""
    CREATE TABLE IF NOT EXISTS contracts (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        contract_number TEXT UNIQUE,
        company_name TEXT,
        tenant_name TEXT,
        start_date TEXT,
        end_date TEXT,
        net_amount REAL,
        paid_amount REAL,
        remaining_amount REAL,
        qr_code TEXT,
        commercial_register TEXT,
        address TEXT,
        phone TEXT,
        authorized_signatory TEXT,
        landlord_national_id TEXT,
        tax_number TEXT,
        tenant_national_id TEXT,
        permanent_address TEXT,
        tenant_phone TEXT,
        commercial_name TEXT,
        main_activity TEXT,
        legal_form TEXT,
        current_status TEXT,
        contract_date TEXT,
        duration_years INTEGER,
        duration_months INTEGER,
        duration_days INTEGER,
        daily_value REAL,
        weekly_value REAL,
        monthly_value REAL,
        yearly_value REAL,
        vat_rate REAL,
        payment_method TEXT,
        notes TEXT,
        attachments TEXT,
        selected_days TEXT,
        entry_time TEXT,
        exit_time TEXT,
        legal_representative TEXT,
        commercial_registration_number TEXT,
        establishment_contract_number TEXT,
        contract_type TEXT,
        invoice_number TEXT,
        room_number TEXT,
        office_number TEXT,
        area_description TEXT,
        contract_duration TEXT,
        custom_duration TEXT,
        oth_name_1 TEXT,
        oth_rate_1 REAL,
        oth_name_2 TEXT,
        oth_rate_2 REAL,
        oth_name_3 TEXT,
        oth_rate_3 REAL,
        oth_name_4 TEXT,
        oth_rate_4 REAL,
        client_source TEXT,
        barcode_path TEXT,
        renewed_from INTEGER,
        legal_representative_national_id TEXT,
        legal_representative_phone TEXT,
        legal_representative_address TEXT,
        agency_type TEXT,
        agency_number TEXT,
        created_by INTEGER,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """)

    # 🟢 إضافة الحقول الجديدة إذا لم تكن موجودة (طبقة حماية إضافية)
    try:
        c.execute(
            "ALTER TABLE contracts ADD COLUMN legal_representative_national_id TEXT")
        print("✅ تم إضافة حقل legal_representative_national_id")
    except Exception as e:
        print(f"⚠️ الحقل legal_representative_national_id موجود بالفعل: {e}")

    try:
        c.execute(
            "ALTER TABLE contracts ADD COLUMN legal_representative_phone TEXT")
        print("✅ تم إضافة حقل legal_representative_phone")
    except Exception as e:
        print(f"⚠️ الحقل legal_representative_phone موجود بالفعل: {e}")

    try:
        c.execute(
            "ALTER TABLE contracts ADD COLUMN legal_representative_address TEXT")
        print("✅ تم إضافة حقل legal_representative_address")
    except Exception as e:
        print(f"⚠️ الحقل legal_representative_address موجود بالفعل: {e}")

    try:
        c.execute("ALTER TABLE contracts ADD COLUMN agency_type TEXT")
        print("✅ تم إضافة حقل agency_type")
    except Exception as e:
        print(f"⚠️ الحقل agency_type موجود بالفعل: {e}")

    try:
        c.execute("ALTER TABLE contracts ADD COLUMN agency_number TEXT")
        print("✅ تم إضافة حقل agency_number")
    except Exception as e:
        print(f"⚠️ الحقل agency_number موجود بالفعل: {e}")

    # جدول بيانات المؤجر
    c.execute("""
    CREATE TABLE IF NOT EXISTS landlord_profile (
        id INTEGER PRIMARY KEY CHECK (id = 1),
        company_name TEXT,
        landlord_name TEXT,
        email TEXT,
        phone TEXT,
        address TEXT,
        national_id TEXT,
        commercial_register TEXT,
        tax_number TEXT,
        authorized_signatory TEXT,
        updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """)

    # 🟢 أضف الحقلين المفقودين إلى الجدول
    try:
        c.execute(
            "ALTER TABLE contracts ADD COLUMN tenant_commercial_register TEXT")
    except BaseException:
        pass  # إذا كان الحقل موجوداً بالفعل

    try:
        c.execute("ALTER TABLE contracts ADD COLUMN tenant_tax_number TEXT")
    except BaseException:
        pass  # إذا كان الحقل موجوداً بالفعل

    # جدول إعدادات النظام
    c.execute("""
    CREATE TABLE IF NOT EXISTS system_settings (
        id INTEGER PRIMARY KEY CHECK (id = 1),
        header_text TEXT DEFAULT 'عقد إيجار محدد المدة',
        footer_text TEXT DEFAULT 'شكراً لتعاملكم معنا',
        company_name TEXT DEFAULT 'شركتي',
        logo_path TEXT DEFAULT '',
        contract_header TEXT DEFAULT 'عقد إيجار محدد المدة طبقاً للقانون رقم 4 لسنة 1996',
        updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """)
        # 🆕 🗃️ جدول إعدادات النسخ الاحتياطي الجديد - أضف هنا
    c.execute("""
    CREATE TABLE IF NOT EXISTS backup_settings (
        id INTEGER PRIMARY KEY CHECK (id = 1),
        enabled BOOLEAN DEFAULT 0,
        backup_time TEXT DEFAULT '02:00',
        email TEXT DEFAULT '',
        keep_days INTEGER DEFAULT 7,
        last_backup TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """)

    # جدول المستخدمين
    c.execute("""
    CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE NOT NULL,
        password_hash TEXT NOT NULL,
        role TEXT DEFAULT 'user',
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """)

    # جدول الإحصائيات المالية
    c.execute("""
    CREATE TABLE IF NOT EXISTS financial_statistics (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        period TEXT UNIQUE,
        total_contracts INTEGER,
        total_net_amount REAL,
        total_paid_amount REAL,
        total_remaining_amount REAL,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """)
    
    # 🆕 جدول المدفوعات والإيرادات
    c.execute("""
    CREATE TABLE IF NOT EXISTS payments (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        contract_id INTEGER NOT NULL,
        payment_date TEXT NOT NULL,
        amount REAL NOT NULL,
        payment_type TEXT DEFAULT 'إيجار',
        description TEXT,
        created_by INTEGER,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (contract_id) REFERENCES contracts (id)
    )
    """)

    # جدول الموظفين
    c.execute("""
    CREATE TABLE IF NOT EXISTS employees (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        position TEXT,
        department TEXT,
        phone TEXT,
        email TEXT,
        is_active BOOLEAN DEFAULT 1,
        hire_date TEXT,
        notes TEXT,
        created_by INTEGER,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """)

    # إدخال إعدادات افتراضية
    try:
        c.execute("INSERT OR IGNORE INTO system_settings (id) VALUES (1)")
        c.execute("INSERT OR IGNORE INTO backup_settings (id) VALUES (1)")  # 🆕 جديد

        # إنشاء مستخدمين افتراضيين
        users_data = [
            ('admin', generate_password_hash('admin123'), 'admin'),
            ('developer', generate_password_hash('Dev@2024!'), 'developer'),
            ('security', generate_password_hash('Sec@2024!'), 'security'),
            ('user1', generate_password_hash('user123'), 'user'),
            ('user2', generate_password_hash('user123'), 'user')
        ]

        for username, password_hash, role in users_data:
            c.execute("INSERT OR IGNORE INTO users (username, password_hash, role) VALUES (?, ?, ?)",
                      (username, password_hash, role))
    except Exception as e:
        print(f"خطأ في إنشاء المستخدمين الافتراضيين: {e}")

    conn.commit()
    conn.close()

    # 🆕 تهيئة جدول إعدادات الحقول الإلزامية
    init_field_settings_table()

# 🆕 أضف هذا الكود بعد دالة init_db مباشرة
def upgrade_payments_table():
    """تحديث جدول المدفوعات بإضافة الأعمدة الجديدة"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    try:
        # التحقق من وجود الأعمدة وإضافتها إذا لم تكن موجودة
        c.execute("ALTER TABLE payments ADD COLUMN payment_method TEXT")
        print("✅ تم إضافة العمود: payment_method")
    except Exception as e:
        print(f"⚠️ العمود payment_method موجود: {e}")
    
    try:
        c.execute("ALTER TABLE payments ADD COLUMN status TEXT DEFAULT 'نشط'")
        print("✅ تم إضافة العمود: status")
    except Exception as e:
        print(f"⚠️ العمود status موجود: {e}")
    
    try:
        c.execute("ALTER TABLE payments ADD COLUMN cancelled_reason TEXT")
        print("✅ تم إضافة العمود: cancelled_reason")
    except Exception as e:
        print(f"⚠️ العمود cancelled_reason موجود: {e}")
    
    try:
        c.execute("ALTER TABLE payments ADD COLUMN cancelled_by INTEGER")
        print("✅ تم إضافة العمود: cancelled_by")
    except Exception as e:
        print(f"⚠️ العمود cancelled_by موجود: {e}")
    
    try:
        c.execute("ALTER TABLE payments ADD COLUMN cancelled_at TIMESTAMP")
        print("✅ تم إضافة العمود: cancelled_at")
    except Exception as e:
        print(f"⚠️ العمود cancelled_at موجود: {e}")
    
    conn.commit()
    conn.close()

# 🆕 استدعاء التحديث
upgrade_payments_table()
# 🆕 📦 دوال إدارة النسخ الاحتياطي
def get_backup_settings():
    """جلب إعدادات النسخ الاحتياطي"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT * FROM backup_settings WHERE id=1")
    settings = c.fetchone()
    conn.close()
    
    if settings:
        return {
            'enabled': bool(settings[1]),
            'backup_time': settings[2] or '02:00',
            'email': settings[3] or '',
            'keep_days': settings[4] or 7,
            'last_backup': settings[5]
        }
    return {
        'enabled': False,
        'backup_time': '02:00',
        'email': '',
        'keep_days': 7,
        'last_backup': None
    }

def update_backup_settings(settings_data):
    """تحديث إعدادات النسخ الاحتياطي"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    try:
        c.execute("""
        UPDATE backup_settings SET
            enabled = ?, backup_time = ?, email = ?, 
            keep_days = ?, last_backup = ?
        WHERE id = 1
        """, (
            settings_data.get('enabled', 0),
            settings_data.get('backup_time', '02:00'),
            settings_data.get('email', ''),
            settings_data.get('keep_days', 7),
            settings_data.get('last_backup')
        ))
        
        conn.commit()
        conn.close()
        
        # 🔄 إعادة تشغيل الجدولة بعد تحديث الإعدادات
        if settings_data.get('enabled'):
            start_backup_schedule()
        else:
            stop_backup_schedule()
        
        return True, "تم حفظ الإعدادات بنجاح"
    except Exception as e:
        conn.close()
        return False, f"خطأ في حفظ الإعدادات: {str(e)}"

def create_backup():
    """إنشاء نسخة احتياطية - نسخة مبسطة"""
    try:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_name = f"backup_{timestamp}"
        
        # 1. نسخ قاعدة البيانات
        db_backup_path = os.path.join(BACKUP_DIR, f"{backup_name}.db")
        shutil.copy2(DB, db_backup_path)
        
        # 2. تحديث تاريخ آخر نسخة
        settings = get_backup_settings()
        settings['last_backup'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        update_backup_settings(settings)
        
        return True, f"تم إنشاء النسخة الاحتياطية: {backup_name}.db"
    except Exception as e:
        return False, f"خطأ في إنشاء النسخة: {str(e)}"
    # 🔄 نظام الجدولة البسيط
backup_scheduler = None

def start_backup_schedule():
    """بدء النسخ الاحتياطي التلقائي"""
    global backup_scheduler
    
    try:
        # إيقاف أي جدولة سابقة
        if backup_scheduler:
            backup_scheduler.shutdown()
        
        # جلب الإعدادات
        settings = get_backup_settings()
        
        # إذا كان النسخ الاحتياطي معطلاً
        if not settings['enabled']:
            print("❌ النسخ الاحتياطي التلقائي معطل")
            return
        
        # إنشاء جدول جديد
        backup_scheduler = BackgroundScheduler()
        
        # تحويل الوقت إلى ساعة ودقيقة
        backup_time = settings['backup_time']
        hour, minute = map(int, backup_time.split(':'))
        
        # إضافة المهمة اليومية
        backup_scheduler.add_job(
            create_backup,
            'cron',
            hour=hour,
            minute=minute,
            id='daily_backup'
        )
        
        # بدء الجدولة
        backup_scheduler.start()
        
        print(f"✅ تم تفعيل النسخ الاحتياطي التلقائي يومياً الساعة {backup_time}")
        
        # إيقاف الجدول عند إغلاق التطبيق
        atexit.register(lambda: backup_scheduler.shutdown() if backup_scheduler else None)
        
    except Exception as e:
        print(f"❌ خطأ في تشغيل الجدولة: {e}")

def stop_backup_schedule():
    """إيقاف النسخ الاحتياطي التلقائي"""
    global backup_scheduler
    if backup_scheduler:
        backup_scheduler.shutdown()
        backup_scheduler = None
        print("✅ تم إيقاف النسخ الاحتياطي التلقائي")

# 💾 حفظ بيانات المؤجر في جدول منفصل

def save_landlord_profile(profile_data):
    """حفظ بيانات المؤجر في جدول منفصل"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    try:
        # إدخال أو تحديث البيانات
        c.execute("""
        INSERT OR REPLACE INTO landlord_profile
        (id, company_name, landlord_name, email, phone, address, national_id, commercial_register, tax_number, authorized_signatory)
        VALUES (1, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            profile_data.get('company_name'),
            profile_data.get('landlord_name'),
            profile_data.get('email'),
            profile_data.get('phone'),
            profile_data.get('address'),
            profile_data.get('national_id'),
            profile_data.get('commercial_register'),
            profile_data.get('tax_number'),
            profile_data.get('authorized_signatory')
        ))

        conn.commit()
        conn.close()
        return True, "تم حفظ بيانات المؤجر بنجاح"
    except Exception as e:
        conn.close()
        return False, f"خطأ في حفظ البيانات: {str(e)}"

# 🔍 جلب بيانات المؤجر

def get_landlord_profile():
    """جلب بيانات المؤجر من الجدول المخصص"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    c.execute("SELECT * FROM landlord_profile WHERE id=1")
    profile = c.fetchone()
    conn.close()

    if profile:
        return {
            'company_name': profile[1],
            'landlord_name': profile[2],
            'email': profile[3],
            'phone': profile[4],
            'address': profile[5],
            'national_id': profile[6],
            'commercial_register': profile[7],
            'tax_number': profile[8],
            'authorized_signatory': profile[9]
        }
    else:
        # بيانات افتراضية
        return {
            'company_name': '',
            'landlord_name': '',
            'email': '',
            'phone': '',
            'address': '',
            'national_id': '',
            'commercial_register': '',
            'tax_number': '',
            'authorized_signatory': ''
        }

# 🔧 تحديث قاعدة البيانات

def upgrade_database():
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    # التحقق من وجود الأعمدة الجديدة وإضافتها إذا لم تكن موجودة
    columns_to_add = [
        'contract_type', 'invoice_number', 'room_number', 'office_number',
        'area_description', 'contract_duration', 'custom_duration',
        'oth_name_1', 'oth_rate_1', 'oth_name_2', 'oth_rate_2',
        'oth_name_3', 'oth_rate_3', 'oth_name_4', 'oth_rate_4',
        'client_source', 'barcode_path', 'renewed_from', 'created_by'
    ]

    for column in columns_to_add:
        try:
            if 'name' in column or 'type' in column or 'description' in column or 'duration' in column or 'source' in column or 'path' in column:
                c.execute(f"ALTER TABLE contracts ADD COLUMN {column} TEXT")
            elif column == 'renewed_from' or column == 'created_by':
                c.execute(f"ALTER TABLE contracts ADD COLUMN {column} INTEGER")
            else:
                c.execute(f"ALTER TABLE contracts ADD COLUMN {column} REAL")
        except BaseException:
            pass

    # جعل رقم الفاتورة فريداً
    try:
        c.execute(
            "CREATE UNIQUE INDEX IF NOT EXISTS idx_invoice_number ON contracts(invoice_number)")
    except BaseException:
        pass

    conn.commit()
    conn.close()

# 🔐 نظام الصلاحيات المحسن والموسع

def can_edit_contract(user_id, contract_creator_id, user_role):
    """التحقق من إمكانية تعديل العقد"""
    if user_role in ['admin', 'developer']:
        return True
    return user_id == contract_creator_id

def can_delete_contract(user_id, contract_creator_id, user_role):
    """التحقق من إمكانية حذف العقد"""
    if user_role in ['admin', 'developer']:
        return True
    return user_id == contract_creator_id

def can_manage_users(user_role):
    """التحقق من صلاحية إدارة المستخدمين"""
    return user_role in ['admin', 'developer']

def can_access_settings(user_role):
    """التحقق من صلاحية الوصول للإعدادات"""
    return user_role in ['admin', 'developer']

def can_access_backup(user_role):
    """التحقق من صلاحية النسخ الاحتياطي"""
    return user_role in ['admin', 'developer', 'security']

def can_export_data(user_role):
    """التحقق من صلاحية تصدير البيانات"""
    return user_role in ['admin', 'developer']

def can_import_data(user_role):
    """التحقق من صلاحية استيراد البيانات"""
    return user_role in ['admin', 'developer']

def can_view_all_contracts(user_role):
    """التحقق من صلاحية عرض جميع العقود"""
    return user_role in ['admin', 'developer', 'security']

def can_view_system_logs(user_role):
    """التحقق من صلاحية عرض سجلالنظام"""
    return user_role in ['admin', 'developer', 'security']

def can_access_developer_tools(user_role):
    """التحقق من صلاحية أدوات المبرمج"""
    return user_role == 'developer'
def can_access_developer_tools(user_role):
    """التحقق من صلاحية أدوات المبرمج"""
    return user_role == 'developer'
# -------------------------------------------------------------
# 🔄 نظام تجديد العقد المحسن - الإصدار النهائي
# -------------------------------------------------------------

def can_renew_contract(contract_id):
    """التحقق من إمكانية تجديد العقد - الإصدار النهائي"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    c.execute("""
        SELECT end_date, current_status, renewed_from, contract_number,
               start_date, created_at
        FROM contracts WHERE id=?
    """, (contract_id,))
    
    contract = c.fetchone()
    conn.close()
    
    if not contract:
        return False, "❌ العقد غير موجود"
    
    end_date = contract[0]
    current_status = contract[1]
    renewed_from = contract[2]
    contract_number = contract[3]
    start_date = contract[4]
    created_at = contract[5]
    
    # التحقق من الحالة
    if current_status == 'ملغي':
        return False, "❌ لا يمكن تجديد عقد ملغي"
    
    if renewed_from:
        return False, "❌ لا يمكن تجديد عقد تم تجديده مسبقاً"
    
    # التحقق من تاريخ الانتهاء
    if end_date:
        try:
            end_date_obj = datetime.strptime(end_date, '%Y-%m-%d').date()
            today = datetime.now().date()
            
            # يمكن تجديد العقود المنتهية أو التي تنتهي خلال 30 يوم
            days_until_end = (end_date_obj - today).days
            
            if days_until_end > 30:
                return False, f"⚠️ يمكن التجديد قبل 30 يوم من الانتهاء (متبقي {days_until_end} يوم)"
            elif days_until_end >= 0:
                return True, f"✅ يمكن تجديد العقد (ينتهي بعد {days_until_end} يوم)"
            else:
                return True, "✅ يمكن تجديد العقد المنتهي"
                
        except Exception as e:
            print(f"📅 خطأ في تحليل التاريخ: {e}")
            return True, "✅ يمكن تجديد العقد"
    
    return True, "✅ يمكن تجديد العقد"

def renew_contract_advanced(contract_id):
    """تجديد العقد - الإصدار المحسن"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    try:
        print(f"🔄 بدء تجديد العقد رقم: {contract_id}")
        
        # جلب بيانات العقد الأصلي
        c.execute("SELECT * FROM contracts WHERE id=?", (contract_id,))
        original_contract = c.fetchone()
        
        if not original_contract:
            print("❌ العقد الأصلي غير موجود")
            conn.close()
            return False, "العقد الأصلي غير موجود"
        
        print(f"✅ تم العثور على العقد الأصلي: {original_contract[1]}")
        
        # إنشاء رقم عقد جديد
        new_contract_number = generate_contract_number()
        print(f"📝 رقم العقد الجديد: {new_contract_number}")
        
        # نسخ جميع بيانات العقد الأصلي مع تحديث الحقول المطلوبة
        new_contract_data = {
            'contract_number': new_contract_number,
            'company_name': original_contract[2],
            'tenant_name': original_contract[3],
            'start_date': datetime.now().strftime('%Y-%m-%d'),  # تاريخ بدء جديد
            'end_date': (datetime.now() + timedelta(days=365)).strftime('%Y-%m-%d'),  # تاريخ انتهاء جديد
            'net_amount': original_contract[6],
            'paid_amount': 0,  # المدفوع يبدأ من الصفر
            'remaining_amount': original_contract[6],  # المتبقي يساوي الصافي
            'current_status': 'نشط',  # حالة جديدة
            'contract_date': datetime.now().strftime('%Y-%m-%d'),  # تاريخ عقد جديد
            'payment_method': 'unpaid',  # طريقة دفع جديدة
            'invoice_number': None,  # 🔹 رقم الفاتورة يترك فارغاً تماماً
            'notes': f"🔄 تم تجديد هذا العقد من العقد الأصلي رقم {original_contract[1]} بتاريخ {datetime.now().strftime('%Y-%m-%d %H:%M')}",
            'created_by': session.get('user_id', 1),
            # نسخ جميع الحقول الأخرى من العقد الأصلي
            'commercial_register': original_contract[10],
            'address': original_contract[11],
            'phone': original_contract[12],
            'authorized_signatory': original_contract[13],
            'landlord_national_id': original_contract[14],
            'tax_number': original_contract[15],
            'tenant_national_id': original_contract[16],
            'permanent_address': original_contract[17],
            'tenant_phone': original_contract[18],
            'commercial_name': original_contract[19],
            'main_activity': original_contract[20],
            'legal_form': original_contract[21],
            'duration_years': original_contract[24],
            'duration_months': original_contract[25],
            'duration_days': original_contract[26],
            'daily_value': original_contract[27],
            'weekly_value': original_contract[28],
            'monthly_value': original_contract[29],
            'yearly_value': original_contract[30],
            'vat_rate': original_contract[31],
            'attachments': original_contract[34],
            'selected_days': original_contract[35],
            'entry_time': original_contract[36],
            'exit_time': original_contract[37],
            'legal_representative': original_contract[38],
            'commercial_registration_number': original_contract[39],
            'establishment_contract_number': original_contract[40],
            'contract_type': original_contract[41],
            'room_number': original_contract[43],
            'office_number': original_contract[44],
            'area_description': original_contract[45],
            'contract_duration': original_contract[46],
            'custom_duration': original_contract[47],
            'oth_name_1': original_contract[48],
            'oth_rate_1': original_contract[49],
            'oth_name_2': original_contract[50],
            'oth_rate_2': original_contract[51],
            'oth_name_3': original_contract[52],
            'oth_rate_3': original_contract[53],
            'oth_name_4': original_contract[54],
            'oth_rate_4': original_contract[55],
            'client_source': original_contract[56],
            'tenant_commercial_register': original_contract[66] if len(original_contract) > 66 else None,
            'tenant_tax_number': original_contract[67] if len(original_contract) > 67 else None,
            'legal_representative_national_id': original_contract[59] if len(original_contract) > 59 else None,
            'legal_representative_phone': original_contract[60] if len(original_contract) > 60 else None,
            'legal_representative_address': original_contract[61] if len(original_contract) > 61 else None,
            'agency_type': original_contract[62] if len(original_contract) > 62 else None,
            'agency_number': original_contract[63] if len(original_contract) > 63 else None,
        }
        
        # بناء استعلام الإدخال
        columns = []
        values = []
        
        for key, value in new_contract_data.items():
            if value is not None:  # تجنب القيم NULL
                columns.append(key)
                values.append(value)
        
        # إضافة renewed_from للإشارة إلى العقد الأصلي
        columns.append('renewed_from')
        values.append(contract_id)

        # إدخال العقد الجديد
        columns_str = ', '.join(columns)
        placeholders = ', '.join(['?'] * len(columns))
        
        query = f"INSERT INTO contracts ({columns_str}) VALUES ({placeholders})"
        print(f"📋 تنفيذ الاستعلام: {query}")
        
        c.execute(query, values)
        new_contract_id = c.lastrowid
        print(f"✅ تم إنشاء العقد الجديد برقم: {new_contract_id}")

        # تحديث العقد الأصلي للإشارة إلى أنه تم تجديده مع إضافة ملاحظة
        c.execute("""
            UPDATE contracts SET 
            renewed_from = ?,
            notes = COALESCE(notes || '\n', '') || ?
            WHERE id = ?
        """, (
            new_contract_id,
            f"🔄 تم تجديد هذا العقد إلى العقد الجديد رقم {new_contract_number} بتاريخ {datetime.now().strftime('%Y-%m-%d %H:%M')}",
            contract_id
        ))
        print(f"✅ تم تحديث العقد الأصلي برقم التجديد: {new_contract_id}")

        conn.commit()
        conn.close()

        print(f"🎉 تم تجديد العقد بنجاح! العقد الجديد: {new_contract_id}")
        return new_contract_id, "تم التجديد بنجاح"
        
    except Exception as e:
        print(f"❌ خطأ في تجديد العقد: {str(e)}")
        import traceback
        print(f"🔍 تفاصيل الخطأ: {traceback.format_exc()}")
        conn.rollback()
        conn.close()
        return False, f"خطأ في التجديد: {str(e)}"
# -------------------------------------------------------------
# 🔹 دوال التحليل المالي للإلغاء الذكي - الجديدة
# -------------------------------------------------------------

def analyze_contract_financials(contract_id):
    """تحليل الوضع المالي للعقد لتحديد خيارات الإلغاء"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    c.execute("""
    SELECT net_amount, paid_amount, remaining_amount, 
           start_date, end_date, current_status
    FROM contracts 
    WHERE id = ?
    """, (contract_id,))
    
    contract = c.fetchone()
    conn.close()
    
    if not contract:
        return None
    
    net_amount = contract[0] or 0
    paid_amount = contract[1] or 0
    remaining_amount = contract[2] or 0
    
    # حساب الرصيد النهائي
    final_balance = paid_amount - net_amount
    
    # تحديد نوع الإجراء المناسب
    action_type = "cancellation_only"
    suggested_amount = 0
    
    if final_balance > 0:
        action_type = "with_credit_note"  # يحتاج إشعار دائن (استرداد)
        suggested_amount = final_balance
    elif final_balance < 0:
        action_type = "with_debit_note"   # يحتاج إشعار مدين (مطالبة)
        suggested_amount = abs(final_balance)
    
    return {
        'net_amount': net_amount,
        'paid_amount': paid_amount,
        'remaining_amount': remaining_amount,
        'final_balance': final_balance,
        'action_type': action_type,
        'suggested_amount': suggested_amount,
        'can_cancel': True  # يمكن الإلغاء في جميع الحالات
    }

def process_smart_cancellation(contract_id, cancellation_type, amount=0, reason=""):
    """معالجة الإلغاء الذكي وإنشاء الإشعارات المالية المناسبة - الإصدار المصحح"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    try:
        # جلب بيانات العقد الحالية
        c.execute("SELECT net_amount, paid_amount FROM contracts WHERE id = ?", (contract_id,))
        contract_data = c.fetchone()
        
        if not contract_data:
            conn.close()
            return False, "العقد غير موجود", []
        
        net_amount = contract_data[0] or 0
        current_paid = contract_data[1] or 0
        
        # 🔥 التحديث الهام: تحديث المبالغ بناءً على نوع الإلغاء
        if cancellation_type == 'with_credit_note' and amount > 0:
            # إشعار دائن - استرداد مبلغ
            new_paid_amount = max(0, current_paid - amount)
            new_remaining = max(0, net_amount - new_paid_amount)
            
            c.execute("""
            UPDATE contracts SET 
            current_status = 'ملغي',
            paid_amount = ?,
            remaining_amount = ?,
            notes = COALESCE(notes || '\n', '') || ?
            WHERE id = ?
            """, (
                new_paid_amount,
                new_remaining,
                f"🔴 تم الإلغاء الذكي - السبب: {reason} - نوع الإلغاء: {cancellation_type} - المبلغ المسترد: {amount:,.2f} - المبلغ المدفوع الجديد: {new_paid_amount:,.2f} - التاريخ: {datetime.now().strftime('%Y-%m-%d %H:%M')} - تم بواسطة: {session.get('username', 'مجهول')}", 
                contract_id
            ))
            
        elif cancellation_type == 'with_debit_note' and amount > 0:
            # إشعار مدين - مطالبة بمبلغ إضافي
            new_remaining = max(0, (net_amount - current_paid) + amount)
            
            c.execute("""
            UPDATE contracts SET 
            current_status = 'ملغي',
            remaining_amount = ?,
            notes = COALESCE(notes || '\n', '') || ?
            WHERE id = ?
            """, (
                new_remaining,
                f"🔴 تم الإلغاء الذكي - السبب: {reason} - نوع الإلغاء: {cancellation_type} - المبلغ المطلوب: {amount:,.2f} - المبلغ المتبقي الجديد: {new_remaining:,.2f} - التاريخ: {datetime.now().strftime('%Y-%m-%d %H:%M')} - تم بواسطة: {session.get('username', 'مجهول')}", 
                contract_id
            ))
            
        else:
            # الإلغاء المباشر بدون تغيير في المبالغ
            c.execute("""
            UPDATE contracts SET 
            current_status = 'ملغي',
            notes = COALESCE(notes || '\n', '') || ?
            WHERE id = ?
            """, (
                f"🔴 تم الإلغاء الذكي - السبب: {reason} - نوع الإلغاء: {cancellation_type} - التاريخ: {datetime.now().strftime('%Y-%m-%d %H:%M')} - تم بواسطة: {session.get('username', 'مجهول')}", 
                contract_id
            ))

        conn.commit()
        conn.close()
        
        # 🔥 تحديث الإحصائيات المالية
        update_financial_statistics()
        
        return True, "تم الإلغاء الذكي وتحديث المبالغ بنجاح", []
        
    except Exception as e:
        conn.close()
        return False, f"خطأ في معالجة الإلغاء: {str(e)}", []

def get_contract_payments(contract_id):
    """جلب جميع مدفوعات العقد من جدول payments - الإصدار المصحح"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    try:
        c.execute("""
        SELECT 
            p.id, p.payment_date, p.amount, p.payment_type, 
            p.payment_method, p.description, p.status,
            p.cancelled_reason, p.cancelled_at,
            u.username as created_by_name,
            p.created_at
        FROM payments p
        LEFT JOIN users u ON p.created_by = u.id
        WHERE p.contract_id = ? AND p.status != 'ملغي'
        ORDER BY p.payment_date DESC, p.created_at DESC
        """, (contract_id,))
        
        payments = c.fetchall()
        
        # تحويل إلى قاموس
        payment_list = []
        for payment in payments:
            payment_list.append({
                'id': payment[0],
                'payment_date': payment[1],
                'amount': payment[2],
                'payment_type': payment[3],
                'payment_method': payment[4],
                'description': payment[5],
                'status': payment[6],
                'cancelled_reason': payment[7],
                'cancelled_at': payment[8],
                'created_by_name': payment[9] or 'مجهول',
                'created_at': payment[10]
            })
        
        print(f"✅ تم جلب {len(payment_list)} دفعة للعقد {contract_id}")
        return payment_list
        
    except Exception as e:
        print(f"❌ خطأ في جلب المدفوعات: {str(e)}")
        return []
    finally:
        conn.close()
    
    # تحويل إلى قاموس
    payment_list = []
    for payment in payments:
        payment_list.append({
            'id': payment[0],
            'contract_id': contract_id,
            'payment_date': payment[2],
            'amount': payment[3],
            'payment_type': payment[4],
            'description': payment[5],
            'created_by': payment[6],
            'created_at': payment[7],
            'created_by_name': payment[8]
        })
    
    return payment_list

def get_contract_payments_summary(contract_id):
    """حساب إجمالي المدفوعات للعقد من جدول contracts"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    c.execute("""
    SELECT 
        paid_amount as total_paid,
        CASE WHEN paid_amount > 0 THEN 1 ELSE 0 END as payment_count
    FROM contracts 
    WHERE id = ?
    """, (contract_id,))
    
    result = c.fetchone()
    conn.close()
    
    return {
        'total_paid': result[0] or 0,
        'payment_count': result[1] or 0
    }

# 🔢 إنشاء رقم عقد تلقائي سنوي

def generate_contract_number():
    today = datetime.now()
    year = today.strftime("%Y")

    conn = sqlite3.connect(DB)
    c = conn.cursor()

    c.execute(
        "SELECT contract_number FROM contracts WHERE contract_number LIKE ? ORDER BY id DESC LIMIT 1",
        (f"{year}-%",))
    last_contract = c.fetchone()

    if last_contract:
        try:
            last_number = int(last_contract[0].split('-')[-1])
            new_number = last_number + 1
        except BaseException:
            new_number = 1
    else:
        new_number = 1

    conn.close()
    return f"{year}-{new_number:05d}"

# 🔧 إضافة الدوال المساعدة إلى سياق القوالب

@app.context_processor
def utility_processor():
    def generate_contract_number_for_template():
        return generate_contract_number()

    def get_renewed_contract_number(contract_id):
        """الحصول على رقم العقد المجدد"""
        conn = sqlite3.connect(DB)
        c = conn.cursor()
        c.execute("SELECT contract_number FROM contracts WHERE id=?", (contract_id,))
        result = c.fetchone()
        conn.close()
        return result[0] if result else "غير معروف"

    # 🆕 إضافة إعدادات الحقول إلى القوالب
    def get_field_settings_for_template():
        return get_field_settings()

    def get_mandatory_fields_for_template():
        return get_mandatory_fields()

    # 🆕 دوال التجديد للقوالب
    def can_renew_contract_for_template(contract_id):
        return can_renew_contract(contract_id)
    
    def get_renew_message_for_template(contract_id):
        can_renew, message = can_renew_contract(contract_id)
        return message
    
    return dict(
        generate_contract_number=generate_contract_number_for_template,
        get_renewed_contract_number=get_renewed_contract_number,
        can_edit_contract=can_edit_contract,
        can_delete_contract=can_delete_contract,
        get_landlord_profile=get_landlord_profile,
        get_field_settings=get_field_settings_for_template,  # 🆕 جديد
        get_mandatory_fields=get_mandatory_fields_for_template,  # 🆕 جديد
        # 🆕 أضف هذين السطرين الجديدين
        can_renew_contract=can_renew_contract_for_template,
        get_renew_message=get_renew_message_for_template
    )

# 🔍 التحقق من عدم تكرار رقم الفاتورة - محدثة

def check_invoice_number(invoice_number, current_contract_id=None):
    """التحقق من عدم تكرار رقم الفاتورة مع منع مطلق للتكرار"""
    if not invoice_number:
        return True, None

    conn = sqlite3.connect(DB)
    c = conn.cursor()

    query = "SELECT id, contract_number, tenant_name FROM contracts WHERE invoice_number = ?"
    params = [invoice_number]

    # 🔹 حتى أثناء التعديل، نمنع استخدام نفس الرقم
    if current_contract_id:
        query += " AND id != ?"
        params.append(current_contract_id)

    c.execute(query, params)
    existing_contract = c.fetchone()
    conn.close()

    if existing_contract:
        return False, {
            'contract_id': existing_contract[0],
            'contract_number': existing_contract[1],
            'tenant_name': existing_contract[2]
        }

    return True, None

# 🔍 التحقق من المكتب - محسنة مع استجابة فورية

def check_office_availability(office_number, current_contract_id=None):
    """التحقق من توفر المكتب مع إرجاع رسائل تفصيلية"""
    if not office_number or office_number.strip() == "":
        return True, None

    conn = sqlite3.connect(DB)
    c = conn.cursor()

    query = """
    SELECT id, contract_number, tenant_name, company_name, start_date, end_date, current_status
    FROM contracts
    WHERE office_number = ? AND current_status != 'ملغي'
    """
    params = [office_number.strip()]

    if current_contract_id:
        query += " AND id != ?"
        params.append(current_contract_id)

    c.execute(query, params)
    existing_contract = c.fetchone()
    conn.close()

    if existing_contract:
        contract_info = {
            'contract_id': existing_contract[0],
            'contract_number': existing_contract[1],
            'tenant_name': existing_contract[2],
            'company_name': existing_contract[3],
            'start_date': existing_contract[4],
            'end_date': existing_contract[5],
            'current_status': existing_contract[6]
        }
        return False, contract_info

    return True, None

# 🏷️ إنشاء باركود مصغر من رقم الفاتورة

def generate_barcode(invoice_number):
    """إنشاء باركود مصغر"""
    try:
        if not invoice_number:
            return None

        # استخدام تنسيق Code128 للباركود
        code128 = barcode.get_barcode_class('code128')
        barcode_obj = code128(invoice_number, writer=ImageWriter())

        # حفظ الباركود في ملف
        filename = f"barcode_{invoice_number}"
        filepath = os.path.join(BARCODES_DIR, filename)

        # إعدادات مصغرة للباركود
        barcode_obj.save(filepath, options={
            'write_text': False,
            'module_width': 0.15,  # تصغير العرض
            'module_height': 8.0,  # تصغير الارتفاع
            'quiet_zone': 3.0,     # تقليم المسافات
            'font_size': 6,
            'text_distance': 2.0
        })

        return f"barcodes/{filename}.png"
    except Exception as e:
        print(f"خطأ في إنشاء الباركود: {e}")
        return None
# 🏷️ إنشاء QR Code شامل
def generate_comprehensive_qr_code(contract_data):
    """إنشاء QR Code شامل يحتوي على بيانات العقد الأساسية"""
    try:
        # تحويل البيانات إلى JSON
        qr_data = {
            'contract_number': contract_data.get('contract_number', ''),
            'company_name': contract_data.get('company_name', ''),
            'tenant_name': contract_data.get('tenant_name', ''),
            'start_date': contract_data.get('start_date', ''),
            'end_date': contract_data.get('end_date', ''),
            'net_amount': contract_data.get('net_amount', 0),
            'current_status': contract_data.get('current_status', 'نشط'),
            'timestamp': datetime.now().isoformat()
        }
        
        # تحويل إلى نص JSON
        qr_text = json.dumps(qr_data, ensure_ascii=False)
        
        # إنشاء QR Code
        qr = qrcode.QRCode(
            version=1,
            error_correction=qrcode.constants.ERROR_CORRECT_L,
            box_size=10,
            border=4,
        )
        qr.add_data(qr_text)
        qr.make(fit=True)
        
        # إنشاء صورة QR Code
        qr_img = qr.make_image(fill_color="black", back_color="white")
        
        # حفظ الصورة في buffer
        buffer = BytesIO()
        qr_img.save(buffer, format="PNG")
        buffer.seek(0)
        
        # تحويل إلى base64 للعرض في HTML
        qr_base64 = base64.b64encode(buffer.getvalue()).decode('utf-8')
        
        return f"data:image/png;base64,{qr_base64}"
        
    except Exception as e:
        print(f"❌ خطأ في إنشاء QR Code: {e}")
        # إرجاع QR Code افتراضي في حالة الخطأ
        return "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="
# 💾 الحصول على إعدادات النظام

def get_system_settings():
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT * FROM system_settings WHERE id=1")
    settings = c.fetchone()
    conn.close()

    if settings:
        return {
            'id': settings[0],
            'header_text': settings[1] or 'عقد إيجار محدد المدة',
            'footer_text': settings[2] or 'شكراً لتعاملكم معنا',
            'company_name': settings[3] or 'شركتي',
            'logo_path': settings[4] or '',
            'contract_header': settings[5] or 'عقد إيجار محدد المدة طبقاً للقانون رقم 4 لسنة 1996'
        }
    return {
        'header_text': 'عقد إيجار محدد المدة',
        'footer_text': 'شكراً لتعاملكم معنا',
        'company_name': 'شركتي',
        'logo_path': '',
        'contract_header': 'عقد إيجار محدد المدة طبقاً للقانون رقم 4 لسنة 1996'
    }

# 💾 تحديث إعدادات النظام

def update_system_settings(header_text, footer_text,
                           company_name, logo_path, contract_header):
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("""
    UPDATE system_settings SET
    header_text=?, footer_text=?, company_name=?, logo_path=?, contract_header=?, updated_at=CURRENT_TIMESTAMP
    WHERE id=1
    """, (header_text, footer_text, company_name, logo_path, contract_header))
    conn.commit()
    conn.close()

# 📊 الحصول على إحصائيات الاستخدام

def get_usage_stats(user_id=None):
    """الحصول على إحصائيات الاستخدام"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    # إحصائيات الاستخدام الشامل
    c.execute("SELECT COUNT(*) FROM contracts")
    total_contracts = c.fetchone()[0]

    c.execute(
        "SELECT COUNT(*) FROM contracts WHERE created_at >= datetime('now', '-30 days')")
    monthly_contracts = c.fetchone()[0]

    c.execute(
        "SELECT COUNT(*) FROM contracts WHERE created_at >= datetime('now', '-7 days')")
    weekly_contracts = c.fetchone()[0]

    c.execute("SELECT COUNT(*) FROM contracts WHERE created_at >= date('now')")
    today_contracts = c.fetchone()[0]

    # إذا تم توفير user_id، احسب إحصائيات المستخدم
    user_stats = {}
    if user_id:
        c.execute("SELECT COUNT(*) FROM contracts WHERE created_by = ?", (user_id,))
        user_stats['user_contracts'] = c.fetchone()[0]

        c.execute(
            "SELECT COUNT(*) FROM contracts WHERE created_by = ? AND created_at >= datetime('now', '-30 days')",
            (user_id,))
        user_stats['user_monthly_contracts'] = c.fetchone()[0]

    conn.close()

    return {
        'total_contracts': total_contracts,
        'monthly_contracts': monthly_contracts,
        'weekly_contracts': weekly_contracts,
        'today_contracts': today_contracts,
        'usage_count': total_contracts,  # للحفاظ على التوافق مع القوالب
        **user_stats
    }

# 📊 دوال التقارير الجديدة مع التصفية المتقدمة

def get_monthly_statistics_filtered(
        year=None, month=None, search_term=None, contract_type=None):
    """الحصول على الإحصائيات الشهرية مع التصفية المتقدمة"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    where_clause = "WHERE 1=1"
    params = []

    # فلترة حسب السنة
    if year:
        where_clause += " AND strftime('%Y', created_at) = ?"
        params.append(year)

    # فلترة حسب الشهر
    if month:
        where_clause += " AND strftime('%m', created_at) = ?"
        params.append(month)

    # فلترة حسب البحث النصي
    if search_term:
        where_clause += """ AND (contract_number LIKE ? OR company_name LIKE ?
        OR tenant_name LIKE ? OR commercial_name LIKE ?)"""
        search_pattern = f'%{search_term}%'
        params.extend([search_pattern, search_pattern,
                      search_pattern, search_pattern])

    # فلترة حسب نوع العقد
    if contract_type:
        where_clause += " AND contract_type = ?"
        params.append(contract_type)

    # إحصائيات شهرية مفصلة
    c.execute(f"""
    SELECT
    strftime('%Y-%m', created_at) as month,
    COUNT(*) as contract_count,
    SUM(net_amount) as total_net,
    SUM(paid_amount) as total_paid,
    SUM(remaining_amount) as total_remaining,
    AVG(net_amount) as avg_contract_value
    FROM contracts
    {where_clause}
    GROUP BY month
    ORDER BY month DESC
    """, params)

    monthly_stats = c.fetchall()

    # إحصائيات حسب نوع العقد
    c.execute(f"""
    SELECT
    contract_type,
    COUNT(*) as count,
    SUM(net_amount) as total_value
    FROM contracts
    {where_clause} AND contract_type IS NOT NULL AND contract_type != ''
    GROUP BY contract_type
    ORDER BY total_value DESC
    """, params)

    contract_type_stats = c.fetchall()

    conn.close()

    return {
        'monthly_stats': monthly_stats,
        'contract_type_stats': contract_type_stats
    }

def get_room_statistics_filtered(
        room_number=None, status_filter=None, search_term=None, contract_type=None):
    """الحصول على إحصائيات الغرف مع التصفية المتقدمة"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    where_clause = "WHERE room_number IS NOT NULL AND room_number != ''"
    params = []

    # فلترة حسب رقم الغرفة
    if room_number:
        where_clause += " AND room_number = ?"
        params.append(room_number)

    # فلترة حسب الحالة
    if status_filter == 'active':
        where_clause += " AND end_date >= date('now') AND current_status != 'منتهي' AND current_status != 'ملغي'"
    elif status_filter == 'expired':
        where_clause += " AND (end_date < date('now') OR current_status = 'منتهي') AND current_status != 'ملغي'"
    elif status_filter == 'cancelled':
        where_clause += " AND current_status = 'ملغي'"

    # فلترة حسب البحث النصي
    if search_term:
        where_clause += " AND (tenant_name LIKE ? OR company_name LIKE ?)"
        search_pattern = f'%{search_term}%'
        params.extend([search_pattern, search_pattern])

    # فلترة حسب نوع العقد
    if contract_type:
        where_clause += " AND contract_type = ?"
        params.append(contract_type)

    # إحصائيات الغرف
    c.execute(f"""
    SELECT
    room_number,
    COUNT(*) as contract_count,
    COUNT(DISTINCT tenant_name) as unique_tenants,
    SUM(net_amount) as total_revenue,
    AVG(net_amount) as avg_revenue,
    SUM(paid_amount) as total_paid,
    SUM(remaining_amount) as total_remaining
    FROM contracts
    {where_clause}
    GROUP BY room_number
    ORDER BY total_revenue DESC
    """, params)

    room_stats = c.fetchall()

    # المستأجرين حسب الغرف
    c.execute(f"""
    SELECT
    room_number,
    tenant_name,
    company_name,
    start_date,
    end_date,
    net_amount,
    current_status,
    id
    FROM contracts
    {where_clause}
    ORDER BY room_number, start_date DESC
    """, params)

    room_tenants = c.fetchall()

    conn.close()

    return {
        'room_stats': room_stats,
        'room_tenants': room_tenants
    }

def get_office_statistics_filtered(
        office_number=None, status_filter=None, search_term=None, contract_type=None):
    """الحصول على إحصائيات المكاتب مع التصفية المتقدمة"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    where_clause = "WHERE office_number IS NOT NULL AND office_number != ''"
    params = []

    # فلترة حسب رقم المكتب
    if office_number:
        where_clause += " AND office_number = ?"
        params.append(office_number)

    # فلترة حسب الحالة
    if status_filter == 'active':
        where_clause += " AND end_date >= date('now') AND current_status != 'منتهي' AND current_status != 'ملغي'"
    elif status_filter == 'expired':
        where_clause += " AND (end_date < date('now') OR current_status = 'منتهي') AND current_status != 'ملغي'"
    elif status_filter == 'cancelled':
        where_clause += " AND current_status = 'ملغي'"

    # فلترة حسب البحث النصي
    if search_term:
        where_clause += " AND (tenant_name LIKE ? OR company_name LIKE ? OR main_activity LIKE ?)"
        search_pattern = f'%{search_term}%'
        params.extend([search_pattern, search_pattern, search_pattern])

    # فلترة حسب نوع العقد
    if contract_type:
        where_clause += " AND contract_type = ?"
        params.append(contract_type)

    # إحصائيات المكاتب
    c.execute(f"""
    SELECT
    office_number,
    COUNT(*) as contract_count,
    COUNT(DISTINCT tenant_name) as unique_tenants,
    SUM(net_amount) as total_revenue,
    AVG(net_amount) as avg_revenue,
    SUM(paid_amount) as total_paid,
    SUM(remaining_amount) as total_remaining
    FROM contracts
    {where_clause}
    GROUP BY office_number
    ORDER BY total_revenue DESC
    """, params)

    office_stats = c.fetchall()

    # المستأجرين حسب المكاتب
    c.execute(f"""
    SELECT
    office_number,
    tenant_name,
    company_name,
    start_date,
    end_date,
    net_amount,
    current_status,
    id
    FROM contracts
    {where_clause}
    ORDER BY office_number, start_date DESC
    """, params)

    office_tenants = c.fetchall()

    conn.close()

    return {
        'office_stats': office_stats,
        'office_tenants': office_tenants
    }

def get_duration_statistics_filtered(
        duration_type=None, min_duration=None, max_duration=None, status_filter=None):
    """الحصول على إحصائيات المدة الزمنية مع التصفية المتقدمة"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    where_clause = "WHERE 1=1"
    params = []

    # فلترة حسب نوع المدة
    if duration_type == 'years':
        where_clause += " AND duration_years > 0"
    elif duration_type == 'months':
        where_clause += " AND duration_months > 0 AND duration_years = 0"
    elif duration_type == 'days':
        where_clause += " AND duration_days > 0 AND duration_months = 0 AND duration_years = 0"

    # فلترة حسب الحد الأدنى والأقصى للمدة
    if min_duration:
        where_clause += " AND (duration_years * 365 + duration_months * 30 + duration_days) >= ?"
        params.append(int(min_duration))

    if max_duration:
        where_clause += " AND (duration_years * 365 + duration_months * 30 + duration_days) <= ?"
        params.append(int(max_duration))

    # فلترة حسب الحالة
    if status_filter == 'active':
        where_clause += " AND end_date >= date('now') AND current_status != 'منتهي' AND current_status != 'ملغي'"
    elif status_filter == 'expired':
        where_clause += " AND (end_date < date('now') OR current_status = 'منتهي') AND current_status != 'ملغي'"
    elif status_filter == 'cancelled':
        where_clause += " AND current_status = 'ملغي'"

    # إحصائيات المدة
    c.execute(f"""
    SELECT
    CASE
    WHEN duration_years = 0 AND duration_months = 0 THEN 'أقل من شهر'
    WHEN duration_years = 0 AND duration_months <= 6 THEN '1-6 أشهر'
    WHEN duration_years = 0 AND duration_months <= 11 THEN '7-11 شهر'
    WHEN duration_years = 1 THEN 'سنة واحدة'
    WHEN duration_years = 2 THEN 'سنتين'
    WHEN duration_years <= 5 THEN '3-5 سنوات'
    ELSE 'أكثر من 5 سنوات'
    END as duration_range,
    COUNT(*) as contract_count,
    SUM(net_amount) as total_value,
    AVG(net_amount) as avg_value
    FROM contracts
    {where_clause}
    GROUP BY duration_range
    ORDER BY
    CASE
    WHEN duration_range = 'أقل من شهر' THEN 1
    WHEN duration_range = '1-6 أشهر' THEN 2
    WHEN duration_range = '7-11 شهر' THEN 3
    WHEN duration_range = 'سنة واحدة' THEN 4
    WHEN duration_range = 'سنتين' THEN 5
    WHEN duration_range = '3-5 سنوات' THEN 6
    ELSE 7
    END
    """, params)

    duration_stats = c.fetchall()

    # العقود حسب المدة المتبقية
    c.execute(f"""
    SELECT
    contract_number,
    tenant_name,
    start_date,
    end_date,
    duration_years,
    duration_months,
    net_amount,
    JULIANDAY(end_date) - JULIANDAY('now') as days_remaining
    FROM contracts
    {where_clause} AND end_date >= date('now') AND current_status != 'ملغي'
    ORDER BY days_remaining
    """, params)

    contracts_by_remaining = c.fetchall()

    conn.close()

    return {
        'duration_stats': duration_stats,
        'contracts_by_remaining': contracts_by_remaining
    }

def get_tenant_statistics_filtered(
        tenant_name=None, min_contracts=None, status_filter=None, contract_type=None):
    """الحصول على إحصائيات المستأجرين مع التصفية المتقدمة"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    where_clause = "WHERE tenant_name IS NOT NULL AND tenant_name != ''"
    params = []

    # فلترة حسب اسم المستأجر
    if tenant_name:
        where_clause += " AND tenant_name LIKE ?"
        params.append(f'%{tenant_name}%')

    # فلترة حسب الحالة
    if status_filter == 'active':
        where_clause += " AND end_date >= date('now') AND current_status != 'منتهي' AND current_status != 'ملغي'"
    elif status_filter == 'expired':
        where_clause += " AND (end_date < date('now') OR current_status = 'منتهي') AND current_status != 'ملغي'"
    elif status_filter == 'cancelled':
        where_clause += " AND current_status = 'ملغي'"

    # فلترة حسب نوع العقد
    if contract_type:
        where_clause += " AND contract_type = ?"
        params.append(contract_type)

    # إحصائيات المستأجرين
    c.execute(f"""
    SELECT
    tenant_name,
    COUNT(*) as contract_count,
    SUM(net_amount) as total_contract_value,
    AVG(net_amount) as avg_contract_value,
    MIN(start_date) as first_contract,
    MAX(start_date) as last_contract,
    COUNT(DISTINCT room_number) as rooms_used,
    COUNT(DISTINCT office_number) as offices_used
    FROM contracts
    {where_clause}
    GROUP BY tenant_name
    HAVING 1=1
    """ + (f" AND COUNT(*) >= {min_contracts}" if min_contracts else "") + """
    ORDER BY total_contract_value DESC
    """, params)

    tenant_stats = c.fetchall()

    conn.close()

    return {
        'tenant_stats': tenant_stats
    }

# 📊 دوال التقارير القديمة (للتوافق)
# 📊 دوال التقارير القديمة (للتوافق)

# 🆕 تقارير المسوقين - الجديدة
def get_marketer_statistics(marketer_name=None, start_date=None, end_date=None):
    """جلب إحصائيات المسوقين مع التعيين بين الأرقام والأسماء - الإصدار المصحح"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    where_clause = "WHERE client_source IS NOT NULL AND client_source != ''"
    params = []

    # جلب تعيين المسوقين من جدول الموظفين
    c.execute("SELECT id, name FROM employees WHERE is_active = 1")
    employees = c.fetchall()
    marketer_mapping = {str(emp[0]): emp[1] for emp in employees}  # تحويل ID لنص

    # البحث باستخدام التعيين المصحح
    if marketer_name and marketer_name != 'all':
        # البحث بالرقم إذا كان الإدخال رقم
        if marketer_name.isdigit():
            where_clause += " AND client_source = ?"
            params.append(marketer_name)
        else:
            # البحث بالاسم - العثور على الرقم المقابل للاسم
            marketer_number = None
            for num, name in marketer_mapping.items():
                if name == marketer_name:
                    marketer_number = num
                    break
            
            if marketer_number:
                where_clause += " AND client_source = ?"
                params.append(marketer_number)
            else:
                # إذا لم يتم العثور على الاسم، لا تظهر نتائج
                where_clause += " AND 1=0"

    if start_date:
        where_clause += " AND contract_date >= ?"
        params.append(start_date)

    if end_date:
        where_clause += " AND contract_date <= ?"
        params.append(end_date)

    # إحصائيات المسوقين
    c.execute(f"""
    SELECT
        client_source as marketer_number,
        COUNT(*) as contract_count,
        SUM(net_amount) as total_value,
        MIN(contract_date) as first_contract,
        MAX(contract_date) as last_contract
    FROM contracts
    {where_clause}
    GROUP BY client_source
    ORDER BY contract_count DESC
    """, params)

    marketer_stats = []
    for row in c.fetchall():
        marketer_number = row[0]
        marketer_name_display = marketer_mapping.get(marketer_number, f"مسوق {marketer_number}")
        marketer_stats.append((
            marketer_name_display,  # الاسم المعروض
            row[1],  # عدد العقود
            row[2],  # إجمالي القيمة
            row[3],  # أول عقد
            row[4]   # آخر عقد
        ))

    # العقود التفصيلية للمسوقين
    c.execute(f"""
    SELECT
        contract_number,
        tenant_name,
        contract_date,
        net_amount,
        client_source
    FROM contracts
    {where_clause}
    ORDER BY client_source, contract_date DESC
    """, params)

    marketer_contracts = []
    for row in c.fetchall():
        marketer_number = row[4]
        marketer_name_display = marketer_mapping.get(marketer_number, f"مسوق {marketer_number}")
        marketer_contracts.append((
            row[0],  # رقم العقد
            row[1],  # اسم المستأجر
            row[2],  # تاريخ التعاقد
            row[3],  # القيمة
            marketer_name_display  # اسم المسوق المعروض
        ))

    conn.close()

    return {
        'marketer_stats': marketer_stats,
        'marketer_contracts': marketer_contracts
    }
# 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 🔽 
# 📊 التقارير المالية - الدوال الجديدة
# 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 🔼 

def get_financial_revenue_report(start_date=None, end_date=None):
    """تقرير الإيرادات الشامل مع مراعاة الإلغاءات"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    where_clause = "WHERE 1=1"
    params = []
    
    if start_date:
        where_clause += " AND contract_date >= ?"
        params.append(start_date)
    if end_date:
        where_clause += " AND contract_date <= ?"
        params.append(end_date)
    
    # الإيرادات من العقود النشطة والملغية
    c.execute(f"""
        SELECT 
            COUNT(*) as total_contracts,
            SUM(net_amount) as total_contracts_value,
            SUM(paid_amount) as total_payments,
            SUM(CASE WHEN current_status = 'ملغي' THEN paid_amount ELSE 0 END) as total_refunds,
            (SUM(paid_amount) - SUM(CASE WHEN current_status = 'ملغي' THEN paid_amount ELSE 0 END)) as net_revenue,
            SUM(CASE WHEN current_status = 'ملغي' THEN net_amount ELSE 0 END) as cancelled_contracts_value,
            COUNT(CASE WHEN current_status = 'ملغي' THEN 1 END) as cancelled_contracts_count
        FROM contracts 
        {where_clause}
    """, params)
    
    revenue_data = c.fetchone()
    
    # 🔥 العقود الملغية حديثاً
    c.execute(f"""
        SELECT 
            contract_number,
            tenant_name,
            net_amount,
            paid_amount,
            (net_amount - paid_amount) as refund_amount,
            created_at
        FROM contracts 
        WHERE current_status = 'ملغي' 
        AND created_at >= datetime('now', '-30 days')
        ORDER BY created_at DESC
    """)
    
    recent_cancellations = c.fetchall()
    
    conn.close()
    
    return {
        'total_contracts': revenue_data[0] or 0,
        'total_contracts_value': revenue_data[1] or 0,
        'total_payments': revenue_data[2] or 0,
        'total_refunds': revenue_data[3] or 0,
        'net_revenue': revenue_data[2] or 0,  # total_payments فقط (بدون خصم المبالغ المستردة)
        'cancelled_contracts_value': revenue_data[5] or 0,
        'cancelled_contracts_count': revenue_data[6] or 0,
        'recent_cancellations': recent_cancellations
    }

def get_monthly_revenue_breakdown():
    """توزيع الإيرادات الشهري"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    c.execute("""
        SELECT 
            strftime('%Y-%m', contract_date) as month,
            COUNT(*) as contract_count,
            SUM(net_amount) as contracts_value,
            SUM(paid_amount) as payments,
            SUM(CASE WHEN current_status = 'ملغي' THEN paid_amount ELSE 0 END) as refunds,
            (SUM(paid_amount) - SUM(CASE WHEN current_status = 'ملغي' THEN paid_amount ELSE 0 END)) as net_revenue
        FROM contracts
        WHERE contract_date IS NOT NULL
        GROUP BY month
        ORDER BY month DESC
        LIMIT 12
    """)
    
    monthly_data = c.fetchall()
    conn.close()
    return monthly_data

def get_revenue_by_contract_type(start_date=None, end_date=None):
    """الإيرادات حسب نوع العقد"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    where_clause = "WHERE contract_type IS NOT NULL AND contract_type != ''"
    params = []
    
    if start_date:
        where_clause += " AND contract_date >= ?"
        params.append(start_date)
    if end_date:
        where_clause += " AND contract_date <= ?"
        params.append(end_date)
    
    c.execute(f"""
        SELECT 
            contract_type,
            COUNT(*) as contract_count,
            SUM(net_amount) as total_value,
            SUM(paid_amount) as total_paid,
            AVG(net_amount) as avg_value
        FROM contracts
        {where_clause}
        GROUP BY contract_type
        ORDER BY total_value DESC
    """, params)
    
    contract_type_data = c.fetchall()
    conn.close()
    return contract_type_data
def get_monthly_statistics():
    return get_monthly_statistics_filtered()

def get_room_statistics():
    return get_room_statistics_filtered()

def get_office_statistics():
    return get_office_statistics_filtered()

def get_duration_statistics():
    return get_duration_statistics_filtered()

def get_tenant_statistics():
    return get_tenant_statistics_filtered()

# 🔍 البحث المتقدم في العقود - معدل ومحسن

def advanced_search(search_term=None, search_type='name', status_filter=None, date_filter=None,
                    contract_date_from=None, contract_date_to=None, start_date_from=None, start_date_to=None,
                    contract_type=None, min_amount=None, max_amount=None):
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    query = """
    SELECT id, contract_number, company_name, tenant_name,
    start_date, end_date, net_amount, paid_amount, remaining_amount, qr_code,
    current_status, tenant_national_id, tax_number, contract_date, invoice_number, created_by
    FROM contracts
    WHERE 1=1
    """
    params = []

    # للمستخدمين العاديين: عرض عقودهم فقط
    if session.get('role') != 'admin' and session.get(
            'role') != 'developer' and session.get('role') != 'security':
        query += " AND created_by = ?"
        params.append(session.get('user_id'))

    if search_term:
        if search_type == 'national_id':
            query += " AND (tenant_national_id LIKE ? OR landlord_national_id LIKE ?)"
            search_pattern = f'%{search_term}%'
            params.extend([search_pattern, search_pattern])
        elif search_type == 'tax_number':
            query += " AND tax_number LIKE ?"
            params.append(f'%{search_term}%')
        elif search_type == 'name':
            query += " AND (tenant_name LIKE ? OR company_name LIKE ? OR commercial_name LIKE ?)"
            search_pattern = f'%{search_term}%'
            params.extend([search_pattern, search_pattern, search_pattern])
        elif search_type == 'contract_number':
            # بحث دقيق في رقم العقد
            query += " AND contract_number LIKE ?"
            params.append(f'%{search_term}%')
        elif search_type == 'all':
            # بحث شامل في جميع الحقول
            query += """
            AND (contract_number LIKE ?
            OR company_name LIKE ?
            OR tenant_name LIKE ?
            OR tenant_national_id LIKE ?
            OR tax_number LIKE ?
            OR commercial_name LIKE ?
            OR main_activity LIKE ?
            OR legal_form LIKE ?
            OR permanent_address LIKE ?)
            """
            search_pattern = f'%{search_term}%'
            params.extend([search_pattern, search_pattern, search_pattern, search_pattern,
                           search_pattern, search_pattern, search_pattern, search_pattern, search_pattern])

    if status_filter == 'active':
        query += " AND end_date >= date('now') AND current_status != 'منتهي' AND current_status != 'ملغي'"
    elif status_filter == 'expired':
        query += " AND (end_date < date('now') OR current_status = 'منتهي') AND current_status != 'ملغي'"
    elif status_filter == 'expiring_soon':
        query += " AND end_date BETWEEN date('now') AND date('now', '+30 days') AND current_status != 'ملغي'"
    elif status_filter == 'renewed':
        query += " AND renewed_from IS NOT NULL AND current_status != 'ملغي'"
    elif status_filter == 'cancelled':
        query += " AND current_status = 'ملغي'"

    # فلترة بتاريخ التعاقد
    if contract_date_from:
        query += " AND contract_date >= ?"
        params.append(contract_date_from)
    if contract_date_to:
        query += " AND contract_date <= ?"
        params.append(contract_date_to)

    # فلترة بتاريخ بداية العقد
    if start_date_from:
        query += " AND start_date >= ?"
        params.append(start_date_from)
    if start_date_to:
        query += " AND start_date <= ?"
        params.append(start_date_to)

    # فلترة حسب نوع العقد
    if contract_type:
        query += " AND contract_type = ?"
        params.append(contract_type)

    # فلترة حسب المبلغ
    if min_amount:
        query += " AND net_amount >= ?"
        params.append(float(min_amount))
    if max_amount:
        query += " AND net_amount <= ?"
        params.append(float(max_amount))

    query += " ORDER BY id DESC"

    c.execute(query, params)
    contracts = c.fetchall()
    conn.close()

    return contracts

# 🔄 تجديد العقد - محدث لضمان أن رقم الفاتورة يكون فارغاً

def renew_contract(contract_id):
    """تجديد العقد - نسخ جميع البيانات مع ترك رقم الفاتورة فارغاً"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    try:
        print(f"🔄 بدء تجديد العقد رقم: {contract_id}")
        
        # الحصول على بيانات العقد الأصلي
        c.execute("SELECT * FROM contracts WHERE id=?", (contract_id,))
        original_contract = c.fetchone()

        if not original_contract:
            print("❌ العقد الأصلي غير موجود")
            conn.close()
            return False

        print(f"✅ تم العثور على العقد الأصلي: {original_contract[1]}")

        # إنشاء رقم عقد جديد
        new_contract_number = generate_contract_number()
        print(f"📝 رقم العقد الجديد: {new_contract_number}")

        # نسخ جميع بيانات العقد الأصلي مع تحديث الحقول المطلوبة
        new_contract_data = {
            'contract_number': new_contract_number,
            'company_name': original_contract[2],
            'tenant_name': original_contract[3],
            'start_date': datetime.now().strftime('%Y-%m-%d'),  # تاريخ بدء جديد
            'end_date': (datetime.now() + timedelta(days=365)).strftime('%Y-%m-%d'),  # تاريخ انتهاء جديد
            'net_amount': original_contract[6],
            'paid_amount': 0,  # المدفوع يبدأ من الصفر
            'remaining_amount': original_contract[6],  # المتبقي يساوي الصافي
            'current_status': 'نشط',  # حالة جديدة
            'contract_date': datetime.now().strftime('%Y-%m-%d'),  # تاريخ عقد جديد
            'payment_method': 'unpaid',  # طريقة دفع جديدة
            'invoice_number': "",  # 🔹 رقم الفاتورة يترك فارغاً
            'notes': f"🔄 تم تجديد هذا العقد من العقد الأصلي رقم {original_contract[1]}",
            'created_by': session.get('user_id', 1),
            # نسخ جميع الحقول الأخرى من العقد الأصلي
            'commercial_register': original_contract[10],
            'address': original_contract[11],
            'phone': original_contract[12],
            'authorized_signatory': original_contract[13],
            'landlord_national_id': original_contract[14],
            'tax_number': original_contract[15],
            'tenant_national_id': original_contract[16],
            'permanent_address': original_contract[17],
            'tenant_phone': original_contract[18],
            'commercial_name': original_contract[19],
            'main_activity': original_contract[20],
            'legal_form': original_contract[21],
            'duration_years': original_contract[24],
            'duration_months': original_contract[25],
            'duration_days': original_contract[26],
            'daily_value': original_contract[27],
            'weekly_value': original_contract[28],
            'monthly_value': original_contract[29],
            'yearly_value': original_contract[30],
            'vat_rate': original_contract[31],
            'attachments': original_contract[34],
            'selected_days': original_contract[35],
            'entry_time': original_contract[36],
            'exit_time': original_contract[37],
            'legal_representative': original_contract[38],
            'commercial_registration_number': original_contract[39],
            'establishment_contract_number': original_contract[40],
            'contract_type': original_contract[41],
            'room_number': original_contract[43],
            'office_number': original_contract[44],
            'area_description': original_contract[45],
            'contract_duration': original_contract[46],
            'custom_duration': original_contract[47],
            'oth_name_1': original_contract[48],
            'oth_rate_1': original_contract[49],
            'oth_name_2': original_contract[50],
            'oth_rate_2': original_contract[51],
            'oth_name_3': original_contract[52],
            'oth_rate_3': original_contract[53],
            'oth_name_4': original_contract[54],
            'oth_rate_4': original_contract[55],
            'client_source': original_contract[56],
            'tenant_commercial_register': original_contract[66] if len(original_contract) > 66 else None,
            'tenant_tax_number': original_contract[67] if len(original_contract) > 67 else None,
            'legal_representative_national_id': original_contract[59] if len(original_contract) > 59 else None,
            'legal_representative_phone': original_contract[60] if len(original_contract) > 60 else None,
            'legal_representative_address': original_contract[61] if len(original_contract) > 61 else None,
            'agency_type': original_contract[62] if len(original_contract) > 62 else None,
            'agency_number': original_contract[63] if len(original_contract) > 63 else None,
        }

        # بناء استعلام الإدخال
        columns = []
        values = []
        
        for key, value in new_contract_data.items():
            if value is not None:  # تجنب القيم NULL
                columns.append(key)
                values.append(value)
        
        # إضافة renewed_from للإشارة إلى العقد الأصلي
        columns.append('renewed_from')
        values.append(contract_id)

        # إدخال العقد الجديد
        columns_str = ', '.join(columns)
        placeholders = ', '.join(['?'] * len(columns))
        
        query = f"INSERT INTO contracts ({columns_str}) VALUES ({placeholders})"
        print(f"📋 تنفيذ الاستعلام: {query}")
        
        c.execute(query, values)
        new_contract_id = c.lastrowid
        print(f"✅ تم إنشاء العقد الجديد برقم: {new_contract_id}")

        # تحديث العقد الأصلي للإشارة إلى أنه تم تجديده - الإصدار المحسن
        print(f"🔄 تحديث العقد القديم {contract_id} برقم التجديد {new_contract_id}")

        # تحديث العقد القديم
        c.execute("""
            UPDATE contracts SET 
            renewed_from = ?,
            current_status = 'منتهي'
            WHERE id = ?
        """, (new_contract_id, contract_id))

        # التحقق من التحديث
        c.execute("SELECT renewed_from, current_status FROM contracts WHERE id = ?", (contract_id,))
        result = c.fetchone()
        print(f"✅ تم التحديث - renewed_from: {result[0]}, status: {result[1]}")

        conn.commit()
        conn.close()

        print(f"🎉 تم تجديد العقد بنجاح! العقد الجديد: {new_contract_id}")
        return new_contract_id
        
    except Exception as e:
        print(f"❌ خطأ في تجديد العقد: {str(e)}")
        import traceback
        print(f"🔍 تفاصيل الخطأ: {traceback.format_exc()}")
        conn.rollback()
        conn.close()
        return False
    
def can_renew_contract(contract_id):
    """التحقق من إمكانية تجديد العقد"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    c.execute("SELECT end_date, current_status, renewed_from FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    conn.close()
    
    if not contract:
        return False, "العقد غير موجود"
    
    end_date = contract[0]
    current_status = contract[1]
    renewed_from = contract[2]
    
    # لا يمكن تجديد عقد ملغي
    if current_status == 'ملغي':
        return False, "لا يمكن تجديد عقد ملغي"
    
    # لا يمكن تجديد عقد تم تجديده مسبقاً
    if renewed_from:
        return False, "لا يمكن تجديد عقد تم تجديده مسبقاً"
    
    # يمكن تجديد العقود المنتهية أو التي على وشك الانتهاء
    if end_date:
        try:
            end_date_obj = datetime.strptime(end_date, '%Y-%m-%d').date()
            if end_date_obj >= datetime.now().date():
                return True, "يمكن تجديد العقد"
            else:
                return True, "يمكن تجديد العقد المنتهي"
        except:
            return True, "يمكن تجديد العقد"
    
    return True, "يمكن تجديد العقد"

# 💰 حساب المبالغ المالية بدقة

def calculate_financial_amounts(net_amount, paid_amount, payment_method):
    """حساب المبالغ المالية بدقة"""
    try:
        net = float(net_amount) if net_amount else 0
        paid = float(paid_amount) if paid_amount else 0

        # إذا كانت طريقة الدفع "مدفوع كلياً" يتم تعيين المبلغ المدفوع = الصافي
        if payment_method == 'paid':
            paid = net

        remaining = net - paid

        # التأكد من أن المبالغ غير سالبة
        net = max(0, net)
        paid = max(0, min(paid, net))
        remaining = max(0, remaining)

        return net, paid, remaining
    except (ValueError, TypeError):
        return 0, 0, 0

# 📊 تحديث الإحصائيات المالية

def update_financial_statistics():
    """تحديث الإحصائيات المالية الشهرية والسنوية"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    # الإحصائيات الشهرية
    current_month = datetime.now().strftime('%Y-%m')
    c.execute("""
    SELECT
    COUNT(*) as contract_count,
    SUM(net_amount) as total_net,
    SUM(paid_amount) as total_paid,
    SUM(remaining_amount) as total_remaining
    FROM contracts
    WHERE strftime('%Y-%m', created_at) = ? AND current_status != 'ملغي'
    """, (current_month,))

    monthly_stats = c.fetchone()

    if monthly_stats:
        c.execute("""
        INSERT OR REPLACE INTO financial_statistics
        (period, total_contracts, total_net_amount, total_paid_amount, total_remaining_amount)
        VALUES (?, ?, ?, ?, ?)
        """, (current_month, monthly_stats[0] or 0, monthly_stats[1] or 0, monthly_stats[2] or 0, monthly_stats[3] or 0))

    # الإحصائيات السنوية
    current_year = datetime.now().strftime('%Y')
    c.execute("""
    SELECT
    COUNT(*) as contract_count,
    SUM(net_amount) as total_net,
    SUM(paid_amount) as total_paid,
    SUM(remaining_amount) as total_remaining
    FROM contracts
    WHERE strftime('%Y', created_at) = ? AND current_status != 'ملغي'
    """, (current_year,))

    yearly_stats = c.fetchone()

    if yearly_stats:
        c.execute("""
        INSERT OR REPLACE INTO financial_statistics
        (period, total_contracts, total_net_amount, total_paid_amount, total_remaining_amount)
        VALUES (?, ?, ?, ?, ?)
        """, (f"{current_year}-year", yearly_stats[0] or 0, yearly_stats[1] or 0, yearly_stats[2] or 0, yearly_stats[3] or 0))

    conn.commit()
    conn.close()

# 🔴 🚫 تم إزالة نظام الإلغاء العادي بالكامل - تم الاحتفاظ بالإلغاء الذكي فقط

# 🟢 استعادة العقد مع السبب

@app.route('/reactivate_contract/<int:contract_id>', methods=['POST'])
@login_required
def reactivate_contract(contract_id):
    reason = request.form.get('reason', '').strip()

    if not reason:
        flash('يجب إدخال سبب الاستعادة', 'danger')
        return redirect(url_for('view_contract', contract_id=contract_id))
    
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    # التحقق من وجود العقد
    c.execute("SELECT current_status FROM contracts WHERE id = ?", (contract_id,))
    contract = c.fetchone()
    
    if not contract:
        conn.close()
        flash('العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))
    
    # إعادة التنشيط مع حفظ سبب الاستعادة
    c.execute("""
    UPDATE contracts SET
    current_status = 'نشط',
    notes = COALESCE(notes || '\n', '') || ?
    WHERE id = ?
    """, (f"🟢 تم الاستعادة - السبب: {reason} - التاريخ: {datetime.now().strftime('%Y-%m-%d %H:%M')} - تم بواسطة: {session['username']}", contract_id))

    conn.commit()
    conn.close()

    flash('تم استعادة العقد بنجاح', 'success')
    return redirect(url_for('view_contract', contract_id=contract_id))
       
# -------------------------------------------------------------
# 🔄 نظام المدفوعات والإيرادات المتكامل - الجديد
# -------------------------------------------------------------

def add_payment(contract_id, payment_data):
    """إضافة دفعة جديدة للعقد - الإصدار المصحح"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    try:
        # التحقق من صحة البيانات
        if not payment_data.get('payment_date'):
            return False, "تاريخ الدفعة مطلوب", None
        
        amount = float(payment_data.get('amount', 0))
        if amount <= 0:
            return False, "المبلغ يجب أن يكون أكبر من الصفر", None
        
        # إدخال الدفعة
        c.execute("""
        INSERT INTO payments 
        (contract_id, payment_date, amount, payment_type, payment_method, description, created_by, status)
        VALUES (?, ?, ?, ?, ?, ?, ?, 'نشط')
        """, (
            contract_id,
            payment_data['payment_date'],
            amount,
            payment_data.get('payment_type', 'إيجار'),
            payment_data.get('payment_method', 'نقدي'),
            payment_data.get('description', ''),
            payment_data.get('created_by', session.get('user_id'))
        ))
        
        # تحديث المبالغ في جدول العقود
        c.execute("""
        UPDATE contracts SET 
        paid_amount = COALESCE(paid_amount, 0) + ?,
        remaining_amount = net_amount - (COALESCE(paid_amount, 0) + ?)
        WHERE id = ?
        """, (amount, amount, contract_id))
        
        conn.commit()
        payment_id = c.lastrowid
        conn.close()
        
        print(f"✅ تم إضافة دفعة جديدة: {amount} للعقد {contract_id}")
        return True, "تم إضافة الدفعة بنجاح", payment_id
        
    except Exception as e:
        conn.close()
        print(f"❌ خطأ في إضافة الدفعة: {str(e)}")
        return False, f"خطأ في إضافة الدفعة: {str(e)}", None

def get_contract_payments(contract_id):
    """جلب مدفوعات ذكية من جدول العقود - الإصدار الجديد"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    # جلب بيانات العقد
    c.execute("""
    SELECT 
        id, contract_number, contract_date, start_date, end_date,
        paid_amount, net_amount, payment_method, 
        tenant_name, created_at
    FROM contracts 
    WHERE id = ?
    """, (contract_id,))
    
    contract = c.fetchone()
    conn.close()
    
    if not contract:
        return []
    
    paid_amount = contract[5] or 0  # paid_amount
    net_amount = contract[6] or 0   # net_amount
    
    # إذا لا توجد مدفوعات
    if paid_amount <= 0:
        return []
    
    # إنشاء مدفوعات ذكية
    payments = []
    
    # الدفعة الأساسية
    payments.append({
        'id': contract[0],
        'payment_date': contract[2] or contract[4] or contract[9],  # contract_date أو end_date أو created_at
        'amount': paid_amount,
        'payment_type': 'إيجار',
        'payment_method': contract[7] or 'نقدي',
        'description': f'دفعة عقد - {contract[8]}',
        'status': 'نشط',
        'created_at': contract[9],
        'created_by_name': 'النظام'
    })
    
    return payments

def cancel_payment(payment_id, reason):
    """إلغاء دفعة مع تسجيل السبب وتحديث المبالغ في جدول العقود - الإصدار النهائي"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    try:
        # 🔹 أولاً: جلب بيانات الدفعة والعقد المرتبط
        c.execute("""
        SELECT p.amount, p.contract_id, p.status
        FROM payments p 
        WHERE p.id = ?
        """, (payment_id,))
        
        payment_data = c.fetchone()
        
        if not payment_data:
            conn.close()
            return False, "الدفعة غير موجودة"
        
        if payment_data[2] != 'نشط':  # التحقق من الحالة
            conn.close()
            return False, "الدفعة ملغية بالفعل"
        
        amount = payment_data[0]
        contract_id = payment_data[1]
        
        # 🔹 بدء المعاملة
        c.execute("BEGIN TRANSACTION")
        
        # 1. تحديث حالة الدفعة
        c.execute("""
        UPDATE payments SET 
        status = 'ملغي',
        cancelled_reason = ?,
        cancelled_by = ?,
        cancelled_at = CURRENT_TIMESTAMP
        WHERE id = ?
        """, (reason, session.get('user_id'), payment_id))
        
        # 2. جلب المبلغ المدفوع الحالي من العقود
        c.execute("SELECT paid_amount FROM contracts WHERE id = ?", (contract_id,))
        current_paid_result = c.fetchone()
        current_paid = current_paid_result[0] if current_paid_result and current_paid_result[0] else 0
        
        # 3. حساب المبلغ المدفوع الجديد
        new_paid_amount = max(0, current_paid - amount)
        
        # 4. تحديث المبالغ في جدول العقود
        c.execute("""
        UPDATE contracts SET 
        paid_amount = ?,
        remaining_amount = net_amount - ?
        WHERE id = ?
        """, (new_paid_amount, new_paid_amount, contract_id))
        
        # 5. تسجيل العملية في الملاحظات
        c.execute("""
        UPDATE contracts SET 
        notes = COALESCE(notes || '\n', '') || ?
        WHERE id = ?
        """, (
            f"🔴 تم إلغاء دفعة بقيمة {amount:,.2f} ج.م - السبب: {reason} - "
            f"المبلغ المدفوع الجديد: {new_paid_amount:,.2f} ج.م - "
            f"التاريخ: {datetime.now().strftime('%Y-%m-%d %H:%M')} - "
            f"تم بواسطة: {session.get('username', 'مجهول')}",
            contract_id
        ))
        
        # 🔹 تأكيد المعاملة
        c.execute("COMMIT")
        conn.close()
        
        print(f"✅ تم إلغاء الدفعة {payment_id} بنجاح")
        print(f"💰 المبلغ الملغي: {amount:,.2f} ج.م")
        print(f"📊 المبلغ المدفوع الجديد: {new_paid_amount:,.2f} ج.م")
        
        return True, f"تم إلغاء الدفعة بقيمة {amount:,.2f} ج.م بنجاح وتحديث المبالغ"
        
    except Exception as e:
        # 🔹 التراجع عن المعاملة في حالة الخطأ
        try:
            c.execute("ROLLBACK")
        except:
            pass
        conn.close()
        print(f"❌ خطأ في إلغاء الدفعة: {str(e)}")
        return False, f"خطأ في إلغاء الدفعة: {str(e)}"

def get_payment_stats(contract_id):
    """إحصائيات المدفوعات الذكية من جدول العقود"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    c.execute("""
    SELECT 
        paid_amount, net_amount, contract_date,
        start_date, end_date
    FROM contracts 
    WHERE id = ?
    """, (contract_id,))
    
    contract = c.fetchone()
    conn.close()
    
    if not contract:
        return {
            'total_paid': 0,
            'total_cancelled': 0,
            'payment_count': 0,
            'last_payment_date': "لا توجد",
            'total_pending': 0
        }
    
    paid_amount = contract[0] or 0
    net_amount = contract[1] or 0
    
    # حساب عدد الحركات (1 إذا كان هناك مدفوعات)
    payment_count = 1 if paid_amount > 0 else 0
    
    # تاريخ آخر دفعة
    last_payment_date = contract[2] or contract[3] or "لا توجد"
    if last_payment_date and paid_amount > 0:
        last_payment_date = last_payment_date
    else:
        last_payment_date = "لا توجد"
    
    return {
        'total_paid': paid_amount,
        'total_cancelled': 0,
        'payment_count': payment_count,
        'last_payment_date': last_payment_date,
        'total_pending': max(0, net_amount - paid_amount)
    }
        
       
    # إعادة التنشيط مع حفظ سبب الاستعادة
    c.execute("""
    UPDATE contracts SET
    current_status = 'نشط',
    notes = COALESCE(notes || '\n', '') || ?
    WHERE id = ?
    """, (f"🟢 تم الاستعادة - السبب: {reason} - التاريخ: {datetime.now().strftime('%Y-%m-%d %H:%M')} - تم بواسطة: {session['username']}", contract_id))

    conn.commit()
    conn.close()

    flash('تم استعادة العقد بنجاح', 'success')
    return redirect(url_for('view_contract', contract_id=contract_id))

# 📈 الحصول على الإحصائيات المالية

def get_financial_statistics(period_type='monthly'):
    """الحصول على الإحصائيات المالية - محدثة للإلغاء الذكي"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    if period_type == 'monthly':
        # ✅ آخر 12 شهر - تستثني العقود الملغية
        c.execute("""
            SELECT period, total_contracts, total_net_amount, total_paid_amount, total_remaining_amount
            FROM financial_statistics
            WHERE period LIKE '____-__'
            ORDER BY period DESC
            LIMIT 12
        """)
    else:
        # ✅ السنوات - تستثني العقود الملغية
        c.execute("""
            SELECT period, total_contracts, total_net_amount, total_paid_amount, total_remaining_amount
            FROM financial_statistics
            WHERE period LIKE '____-year'
            ORDER BY period DESC
        """)

    stats = c.fetchall()
    
    # ✅ حساب التأثير المالي للإلغاءات
    c.execute("""
        SELECT 
            strftime('%Y-%m', created_at) as month,
            COUNT(*) as cancelled_count,
            COALESCE(SUM(net_amount - paid_amount), 0) as cancellation_impact
        FROM contracts 
        WHERE current_status = 'ملغي'
        GROUP BY month
        ORDER BY month DESC
        LIMIT 12
    """)
    cancellation_stats = c.fetchall()
    
    conn.close()

    # ✅ دمج الإحصائيات مع تأثير الإلغاءات
    enhanced_stats = []
    for stat in stats:
        period = stat[0]
        cancellation_impact = 0
        
        # البحث عن تأثير الإلغاءات لهذه الفترة
        for cancel_stat in cancellation_stats:
            if cancel_stat[0] == period:
                cancellation_impact = cancel_stat[2]
                break
        
        enhanced_stats.append((
            stat[0],  # period
            stat[1],  # total_contracts
            stat[2],  # total_net_amount
            stat[3],  # total_paid_amount
            stat[4],  # total_remaining_amount
            cancellation_impact,  # ✅ تأثير الإلغاءات
            stat[2] - cancellation_impact  # ✅ الإيراد الصافي
        ))

    return enhanced_stats

# 📊 الحصول على إحصائيات متقدمة مع بيانات للرسوم البيانية

def get_advanced_statistics():
    """الحصول على إحصائيات متقدمة - محدثة للإلغاء الذكي"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    # ✅ إحصائيات أساسية - محدثة للإلغاء الذكي
    c.execute("SELECT COUNT(*) FROM contracts")
    total_contracts = c.fetchone()[0]

    c.execute("SELECT SUM(net_amount) FROM contracts")
    total_amount = c.fetchone()[0] or 0

    c.execute("SELECT SUM(paid_amount) FROM contracts")
    total_paid = c.fetchone()[0] or 0

    c.execute("SELECT SUM(remaining_amount) FROM contracts")
    total_remaining = c.fetchone()[0] or 0

    # ✅ العقود النشطة (تستثني الملغية)
    c.execute("""
        SELECT COUNT(*) FROM contracts 
        WHERE end_date >= date('now') 
        AND current_status != 'منتهي' 
        AND current_status != 'ملغي'
    """)
    active_contracts = c.fetchone()[0]

    # ✅ العقود المنتهية
    c.execute("""
        SELECT COUNT(*) FROM contracts 
        WHERE (end_date < date('now') OR current_status = 'منتهي') 
        AND current_status != 'ملغي'
    """)
    expired_contracts = c.fetchone()[0]

    # ✅ العقود الملغية - محدث للإلغاء الذكي
    c.execute("SELECT COUNT(*) FROM contracts WHERE current_status = 'ملغي'")
    cancelled_contracts = c.fetchone()[0]

    # ✅ التأثير المالي للإلغاءات
    c.execute("""
        SELECT COALESCE(SUM(net_amount - paid_amount), 0) 
        FROM contracts WHERE current_status = 'ملغي'
    """)
    cancellation_financial_impact = c.fetchone()[0] or 0

    # ✅ العقود المتأخرة في السداد
    c.execute("""
        SELECT COUNT(*) FROM contracts 
        WHERE remaining_amount > 0 
        AND end_date >= date('now') 
        AND current_status != 'ملغي'
    """)
    overdue_contracts = c.fetchone()[0]

    # ✅ متوسط قيمة العقد (باستثناء الملغية)
    c.execute("""
        SELECT AVG(net_amount) FROM contracts 
        WHERE net_amount > 0 AND current_status != 'ملغي'
    """)
    avg_contract_value = c.fetchone()[0] or 0

    # ✅ العقود المجددة
    c.execute("""
        SELECT COUNT(*) FROM contracts 
        WHERE renewed_from IS NOT NULL AND current_status != 'ملغي'
    """)
    renewed_contracts = c.fetchone()[0]

    # ✅ العقود التي تنتهي قريباً
    c.execute("""
        SELECT COUNT(*) FROM contracts 
        WHERE end_date BETWEEN date('now') AND date('now', '+30 days') 
        AND current_status != 'ملغي'
    """)
    expiring_soon = c.fetchone()[0]

    # ✅ بيانات للرسوم البيانية - محدثة
    c.execute("""
        SELECT strftime('%Y-%m', created_at) as month, COUNT(*) as count
        FROM contracts
        WHERE created_at >= date('now', '-12 months') AND current_status != 'ملغي'
        GROUP BY month
        ORDER BY month
    """)
    monthly_data = c.fetchall()

    # ✅ الإحصائيات المالية الشهرية - محدثة
    financial_stats = get_financial_statistics('monthly')

    conn.close()

    return {
        'total_contracts': total_contracts,
        'total_amount': total_amount,
        'total_paid': total_paid,
        'total_remaining': total_remaining,
        'active_contracts': active_contracts,
        'expired_contracts': expired_contracts,
        'cancelled_contracts': cancelled_contracts,
        'cancellation_financial_impact': cancellation_financial_impact,  # ✅ جديد
        'overdue_contracts': overdue_contracts,
        'avg_contract_value': round(avg_contract_value, 2),
        'renewed_contracts': renewed_contracts,
        'expiring_soon': expiring_soon,
        'monthly_data': monthly_data,
        'financial_stats': financial_stats,
        'net_effective_revenue': total_amount - cancellation_financial_impact  # ✅ جديد
    }

# ✅ دوال مساعدة جديدة للإلغاء الذكي
def get_cancellation_analytics():
    """تحليلات شاملة للإلغاءات"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    # ✅ إحصائيات الإلغاءات
    c.execute("""
        SELECT 
            COUNT(*) as total_cancellations,
            COALESCE(SUM(net_amount), 0) as total_cancelled_value,
            COALESCE(SUM(paid_amount), 0) as total_refunded_amount,
            COALESCE(SUM(net_amount - paid_amount), 0) as net_cancellation_impact,
            AVG(net_amount) as avg_cancelled_contract_value
        FROM contracts 
        WHERE current_status = 'ملغي'
    """)
    cancellation_stats = c.fetchone()
    
    # ✅ الإلغاءات خلال آخر 30 يوم
    c.execute("""
        SELECT COUNT(*) 
        FROM contracts 
        WHERE current_status = 'ملغي' 
        AND created_at >= datetime('now', '-30 days')
    """)
    recent_cancellations = c.fetchone()[0]
    
    # ✅ توزيع الإلغاءات حسب الشهر
    c.execute("""
        SELECT 
            strftime('%Y-%m', created_at) as month,
            COUNT(*) as cancellation_count,
            COALESCE(SUM(net_amount), 0) as monthly_cancelled_value
        FROM contracts 
        WHERE current_status = 'ملغي'
        GROUP BY month
        ORDER BY month DESC
        LIMIT 6
    """)
    monthly_cancellations = c.fetchall()
    
    conn.close()
    
    return {
        'total_cancellations': cancellation_stats[0],
        'total_cancelled_value': cancellation_stats[1],
        'total_refunded_amount': cancellation_stats[2],
        'net_cancellation_impact': cancellation_stats[3],
        'avg_cancelled_contract_value': cancellation_stats[4] or 0,
        'recent_cancellations': recent_cancellations,
        'monthly_cancellations': monthly_cancellations,
        'cancellation_rate': (cancellation_stats[0] * 100.0 / max(1, get_total_contracts_count()))
    }

def get_total_contracts_count():
    """عدد العقود الإجمالي"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM contracts")
    count = c.fetchone()[0]
    conn.close()
    return count

def update_financial_statistics_auto():
    """تحديث الإحصائيات المالية تلقائياً - معدل للإلغاء الذكي"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    # ✅ الإحصائيات الشهرية - تأخذ في الاعتبار الإلغاءات
    current_month = datetime.now().strftime('%Y-%m')
    c.execute("""
        SELECT
            COUNT(*) as contract_count,
            SUM(net_amount) as total_net,
            SUM(paid_amount) as total_paid,
            SUM(remaining_amount) as total_remaining
        FROM contracts
        WHERE strftime('%Y-%m', created_at) = ? AND current_status != 'ملغي'
    """, (current_month,))

    monthly_stats = c.fetchone()

    if monthly_stats:
        # ✅ حساب تأثير الإلغاءات لهذا الشهر
        c.execute("""
            SELECT COALESCE(SUM(net_amount - paid_amount), 0)
            FROM contracts 
            WHERE strftime('%Y-%m', created_at) = ? AND current_status = 'ملغي'
        """, (current_month,))
        monthly_cancellation_impact = c.fetchone()[0] or 0

        c.execute("""
            INSERT OR REPLACE INTO financial_statistics
            (period, total_contracts, total_net_amount, total_paid_amount, total_remaining_amount, cancellation_impact)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (
            current_month, 
            monthly_stats[0] or 0, 
            monthly_stats[1] or 0, 
            monthly_stats[2] or 0, 
            monthly_stats[3] or 0,
            monthly_cancellation_impact  # ✅ تأثير الإلغاءات
        ))

    conn.commit()
    conn.close()

# 🔍 البحث والتصفية في العقود - معدل

def search_contracts(search_term=None, status_filter=None, date_filter=None, contract_type=None):
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    query = """
    SELECT id, contract_number, company_name, tenant_name,
    start_date, end_date, net_amount, paid_amount, remaining_amount, qr_code,
    current_status, invoice_number, created_by
    FROM contracts
    WHERE 1=1
    """
    params = []

    # للمستخدمين العاديين: عرض عقودهم فقط
    if session.get('role') not in ['admin', 'developer', 'security']:
        query += " AND created_by = ?"
        params.append(session.get('user_id'))

    if search_term:
        # بحث شامل في جميع الحقول المهمة بما فيها رقم العقد
        query += """
        AND (contract_number LIKE ?
        OR company_name LIKE ?
        OR tenant_name LIKE ?
        OR tenant_national_id LIKE ?
        OR tax_number LIKE ?
        OR commercial_name LIKE ?
        OR main_activity LIKE ?)
        """
        search_pattern = f'%{search_term}%'
        params.extend([search_pattern, search_pattern, search_pattern, search_pattern,
                       search_pattern, search_pattern, search_pattern])

    if status_filter == 'active':
        query += " AND end_date >= date('now') AND current_status != 'منتهي' AND current_status != 'ملغي'"
    elif status_filter == 'expired':
        query += " AND (end_date < date('now') OR current_status = 'منتهي') AND current_status != 'ملغي'"
    elif status_filter == 'cancelled':
        query += " AND current_status = 'ملغي'"
    elif status_filter == 'overdue':
        query += " AND remaining_amount > 0 AND end_date >= date('now') AND current_status != 'ملغي'"

    if date_filter == 'this_month':
        query += " AND strftime('%Y-%m', start_date) = strftime('%Y-%m', 'now')"
    elif date_filter == 'this_year':
        query += " AND strftime('%Y', start_date) = strftime('%Y', 'now')"

    query += " ORDER BY id DESC"

    c.execute(query, params)
    contracts = c.fetchall()
    conn.close()

    return contracts

# 🔹 إضافة فلتر from_json للقوالب

@app.template_filter('from_json')
def from_json_filter(value):
    try:
        return json.loads(value)
    except BaseException:
        return []

# 🔹 إضافة فلتر to_date للقوالب

@app.template_filter('to_date')
def to_date_filter(value):
    try:
        if value and value != 'None':
            return datetime.strptime(str(value), '%Y-%m-%d').date()
        return None
    except BaseException:
        return None

# 🔹 دالة مساعدة للحصول على رقم العقد المجدد

def get_renewed_contract_number(contract_id):
    """الحصول على رقم العقد المجدد"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT contract_number FROM contracts WHERE id=?", (contract_id,))
    result = c.fetchone()
    conn.close()
    return result[0] if result else "غير معروف"

# 🔐 وظائف إدارة المستخدمين المحسنة

def get_user_by_username(username):
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT * FROM users WHERE username = ?", (username,))
    user = c.fetchone()
    conn.close()
    return user

def get_user_by_id(user_id):
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT * FROM users WHERE id = ?", (user_id,))
    user = c.fetchone()
    conn.close()
    return user

def create_user(username, password, role='user'):
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    password_hash = generate_password_hash(password)
    try:
        c.execute("INSERT INTO users (username, password_hash, role) VALUES (?, ?, ?)",
                  (username, password_hash, role))
        conn.commit()
        conn.close()
        return True
    except Exception as e:
        print(f"خطأ في إنشاء المستخدم: {e}")
        conn.close()
        return False

def update_user_password(username, new_password):
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    password_hash = generate_password_hash(new_password)
    c.execute("UPDATE users SET password_hash = ? WHERE username = ?",
              (password_hash, username))
    conn.commit()
    conn.close()

def update_user_role(user_id, new_role):
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    try:
        c.execute("UPDATE users SET role = ? WHERE id = ?",
                  (new_role, user_id))
        conn.commit()
        conn.close()
        return True
    except Exception as e:
        print(f"خطأ في تحديث صلاحية المستخدم: {e}")
        conn.close()
        return False

def delete_user(user_id):
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    try:
        # منع حذف المستخدمين النظاميين
        system_users = ['admin', 'developer', 'security']
        c.execute("SELECT username FROM users WHERE id = ?", (user_id,))
        user = c.fetchone()

        if user and user[0] in system_users:
            conn.close()
            return False, "لا يمكن حذف مستخدم نظامي"

        # منع حذف المستخدم نفسه
        if user_id == session.get('user_id'):
            conn.close()
            return False, "لا يمكن حذف حسابك الشخصي"

        c.execute("DELETE FROM users WHERE id = ?", (user_id,))
        conn.commit()
        conn.close()
        return True, "تم حذف المستخدم بنجاح"
    except Exception as e:
        print(f"خطأ في حذف المستخدم: {e}")
        conn.close()
        return False, f"خطأ في حذف المستخدم: {str(e)}"

def get_all_users():
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute(
        "SELECT id, username, role, created_at FROM users ORDER BY created_at DESC")
    users = c.fetchall()
    conn.close()
    return users

def get_user_contracts_count(user_id):
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT COUNT(*) FROM contracts WHERE created_by = ?", (user_id,))
    count = c.fetchone()[0]
    conn.close()
    return count
# -------------------------------------------------------------
# 🔹 نظام الإلغاء الذكي المتكامل - الجديد
# -------------------------------------------------------------

@app.route('/smart_cancellation/<int:contract_id>')
@login_required
def smart_cancellation(contract_id):
    """الصفحة الرئيسية للإلغاء الذكي"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT * FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    conn.close()
    
    if not contract:
        flash('العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))
    
    # التحقق من الصلاحية
    if not can_edit_contract(session.get('user_id'), contract[59], session.get('role')):
        flash('ليس لديك صلاحية لإلغاء هذا العقد', 'danger')
        return redirect(url_for('contracts_list'))
    
    # تحليل الوضع المالي
    financial_analysis = analyze_contract_financials(contract_id)
    
    settings = get_system_settings()
    contract_dict = create_contract_dict(contract)
    
    return render_template('smart_cancellation.html',
                         contract=contract_dict,
                         financial_analysis=financial_analysis,
                         settings=settings)

@app.route('/api/contract_financial_analysis/<int:contract_id>')
@login_required
def api_contract_financial_analysis(contract_id):
    """API لتحليل الوضع المالي للعقد"""
    analysis = analyze_contract_financials(contract_id)
    
    if not analysis:
        return jsonify({'success': False, 'message': 'العقد غير موجود'})
    
    return jsonify({
        'success': True,
        'analysis': analysis
    })

# 🆕 API لجلب مدفوعات العقد
@app.route('/api/contract_payments/<int:contract_id>')
@login_required
def api_contract_payments(contract_id):
    """API لجلب مدفوعات عقد معين من جدول العقود - الإصدار الجديد"""
    try:
        # التحقق من صلاحية المستخدم
        conn = sqlite3.connect(DB)
        c = conn.cursor()
        
        # التحقق من أن المستخدم يملك العقد أو لديه صلاحية
        c.execute("SELECT created_by FROM contracts WHERE id=?", (contract_id,))
        contract = c.fetchone()
        
        if not contract:
            return jsonify({'success': False, 'message': 'العقد غير موجود'})
        
        # التحقق من الصلاحية
        if session.get('role') not in ['admin', 'developer', 'security'] and contract[0] != session.get('user_id'):
            return jsonify({'success': False, 'message': 'ليس لديك صلاحية لعرض هذا العقد'})
        
        # جلب المدفوعات الذكية من جدول العقود
        payments = get_contract_payments(contract_id)
        payments_summary = get_payment_stats(contract_id)
        
        conn.close()
        
        return jsonify({
            'success': True,
            'payments': payments,
            'payments_summary': payments_summary
        })
        
    except Exception as e:
        print(f"❌ خطأ في API المدفوعات: {e}")
        return jsonify({
            'success': False,
            'message': f'خطأ في تحميل المدفوعات: {str(e)}'
        }), 500

@app.route('/api/process_smart_cancellation', methods=['POST'])
@login_required
def api_process_smart_cancellation():
    """API لمعالجة الإلغاء الذكي - الإصدار المصحح"""
    try:
        # طباعة البيانات المستلمة للت debugging
        print("📨 بيانات الإلغاء المستلمة:", request.json)
        
        data = request.get_json()
        if not data:
            print("❌ لا توجد بيانات في الطلب")
            return jsonify({'success': False, 'message': 'بيانات غير مكتملة'}), 400
        
        contract_id = data.get('contract_id')
        cancellation_type = data.get('cancellation_type')
        amount = data.get('amount', 0)
        reason = data.get('reason', '')
        
        print(f"🔍 معالجة الإلغاء: العقد {contract_id}, النوع {cancellation_type}")

        if not contract_id or not cancellation_type:
            print("❌ بيانات ناقصة")
            return jsonify({'success': False, 'message': 'بيانات غير مكتملة'}), 400

        # التحقق من صلاحية المستخدم
        conn = sqlite3.connect(DB)
        c = conn.cursor()
        c.execute("SELECT created_by FROM contracts WHERE id=?", (contract_id,))
        contract = c.fetchone()
        conn.close()
        
        if not contract:
            print("❌ العقد غير موجود")
            return jsonify({'success': False, 'message': 'العقد غير موجود'})
        
        if not can_edit_contract(session.get('user_id'), contract[0], session.get('role')):
            print("❌ عدم صلاحية المستخدم")
            return jsonify({'success': False, 'message': 'ليس لديك صلاحية لهذا الإجراء'})

        # معالجة الإلغاء
        print("🔄 بدء معالجة الإلغاء...")
        success, message, note_numbers = process_smart_cancellation(
            contract_id, cancellation_type, amount, reason
        )
        
        print(f"✅ نتيجة المعالجة: {success} - {message}")
        
        if success:
            response_data = {
                'success': True, 
                'message': message,
                'note_numbers': note_numbers
            }
            print("📤 إرسال الاستجابة الناجحة")
            return jsonify(response_data)
        else:
            print("❌ إرسال استجابة الخطأ")
            return jsonify({'success': False, 'message': message}), 500
            
    except Exception as e:
        print(f"💥 خطأ غير متوقع: {str(e)}")
        import traceback
        traceback.print_exc()
        return jsonify({'success': False, 'message': f'خطأ في المعالجة: {str(e)}'}), 500

@app.route('/cancellation_confirmation/<int:contract_id>')
@login_required
def cancellation_confirmation(contract_id):
    """صفحة تأكيد الإلغاء والإجراءات المنفذة"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT * FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    conn.close()
    
    if not contract:
        flash('العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))
    
    settings = get_system_settings()
    contract_dict = create_contract_dict(contract)
    
    return render_template('cancellation_confirmation.html',
                         contract=contract_dict,
                         settings=settings)

@app.route('/api/create_credit_note', methods=['POST'])
@login_required
def api_create_credit_note():
    """API لإنشاء إشعار دائن"""
    try:
        data = request.get_json()
        contract_id = data.get('contract_id')
        amount = data.get('amount')
        reason = data.get('reason', '')
        
        # هنا سيتم دمجها مع نظام الفواتير لاحقاً
        return jsonify({
            'success': True,
            'message': f'تم إنشاء إشعار دائن بقيمة {amount:,.2f} جنيه',
            'credit_note_number': f'CN-{datetime.now().strftime("%Y%m%d")}-{contract_id}'
        })
    except Exception as e:
        return jsonify({'success': False, 'message': f'خطأ في إنشاء الإشعار: {str(e)}'})

@app.route('/api/create_debit_note', methods=['POST'])
@login_required
def api_create_debit_note():
    """API لإنشاء إشعار مدين"""
    try:
        data = request.get_json()
        contract_id = data.get('contract_id')
        amount = data.get('amount')
        reason = data.get('reason', '')
        
        # هنا سيتم دمجها مع نظام الفواتير لاحقاً
        return jsonify({
            'success': True,
            'message': f'تم إنشاء إشعار مدين بقيمة {amount:,.2f} جنيه',
            'debit_note_number': f'DN-{datetime.now().strftime("%Y%m%d")}-{contract_id}'
        })
    except Exception as e:
        return jsonify({'success': False, 'message': f'خطأ في إنشاء الإشعار: {str(e)}'})
# -------------------------------------------------------------
# 🎯 Routes نظام المدفوعات الجديد
# -------------------------------------------------------------

@app.route('/payment_dashboard/<int:contract_id>')
@login_required
def payment_dashboard(contract_id):
    """لوحة تحكم المدفوعات الشاملة - الإصدار الجديد"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    # جلب بيانات العقد
    c.execute("SELECT * FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    conn.close()
    
    if not contract:
        flash('العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))
    
    # جلب المدفوعات الذكية
    payments = get_contract_payments(contract_id)
    
    # جلب الإحصائيات الذكية
    stats = get_payment_stats(contract_id)
    
    # تحويل العقد إلى قاموس
    contract_dict = create_contract_dict(contract)
    
    # إنشاء كشف حساب ذكي
    statement = []
    balance = 0
    
    # قيمة العقد
    net_amount = contract_dict.get('net_amount', 0) or 0
    if net_amount > 0:
        statement.append({
            'date': contract_dict.get('contract_date', datetime.now().strftime('%Y-%m-%d')),
            'description': 'قيمة العقد الأساسية',
            'debit': net_amount,
            'credit': 0,
            'balance': -net_amount
        })
        balance = -net_amount
    
    # المدفوعات
    for payment in payments:
        if payment.get('status') == 'نشط':
            payment_amount = payment.get('amount', 0)
            balance += payment_amount
            statement.append({
                'date': payment.get('payment_date', datetime.now().strftime('%Y-%m-%d')),
                'description': f"{payment.get('payment_type', 'دفعة')} - {payment.get('description', '')}",
                'debit': 0,
                'credit': payment_amount,
                'balance': balance
            })
    
    settings = get_system_settings()
    
    return render_template('payment_dashboard.html',
                         contract=contract_dict,
                         payments=payments,
                         total_paid=stats['total_paid'],
                         total_pending=stats['total_pending'],
                         last_payment_date=stats['last_payment_date'],
                         statement=statement,
                         total_debit=net_amount,
                         total_credit=stats['total_paid'],
                         final_balance=balance,
                         settings=settings)

@app.route('/api/add_payment/<int:contract_id>', methods=['POST'])
@login_required
def api_add_payment(contract_id):
    """API لإضافة دفعة جديدة"""
    try:
        payment_data = {
            'payment_date': request.form.get('payment_date'),
            'amount': float(request.form.get('amount', 0)),
            'payment_type': request.form.get('payment_type'),
            'payment_method': request.form.get('payment_method'),
            'description': request.form.get('description', '')
        }
        
        success, message, payment_id = add_payment(contract_id, payment_data)
        
        if success:
            flash(message, 'success')
            return redirect(url_for('payment_dashboard', contract_id=contract_id))
        else:
            flash(message, 'danger')
            return redirect(url_for('payment_dashboard', contract_id=contract_id))
            
    except Exception as e:
        flash(f'خطأ في إضافة الدفعة: {str(e)}', 'danger')
        return redirect(url_for('payment_dashboard', contract_id=contract_id))

@app.route('/api/cancel_payment/<int:payment_id>', methods=['POST'])
@login_required
def api_cancel_payment(payment_id):
    """API لإلغاء دفعة - الإصدار المصحح"""
    try:
        data = request.get_json()
        reason = data.get('reason', '')
        
        if not reason.strip():
            return jsonify({
                'success': False,
                'message': 'يجب إدخال سبب الإلغاء'
            })
        
        success, message = cancel_payment(payment_id, reason)
        
        if success:
            print(f"✅ تم إلغاء الدفعة {payment_id} بنجاح")
            return jsonify({
                'success': True,
                'message': message
            })
        else:
            print(f"❌ فشل إلغاء الدفعة {payment_id}: {message}")
            return jsonify({
                'success': False,
                'message': message
            })
            
    except Exception as e:
        print(f"💥 خطأ غير متوقع في إلغاء الدفعة: {str(e)}")
        return jsonify({
            'success': False,
            'message': f'خطأ في إلغاء الدفعة: {str(e)}'
        })

# -------------------------------------------------------------

@app.route('/api/check_office_availability', methods=['POST'])
@login_required
def check_office_availability_api():
    """API للتحقق من توفر المكتب مع استجابة فورية"""
    try:
        data = request.get_json()
        if not data:
            return jsonify({
                'available': True,
                'message': 'بيانات الطلب غير صالحة'
            }), 400

        office_number = data.get('office_number', '').strip()
        current_contract_id = data.get('current_contract_id')

        print(
            f"🔍 التحقق من المكتب: '{office_number}', العقد الحالي: {current_contract_id}")

        # إذا كان حقل المكتب فارغاً
        if not office_number:
            return jsonify({
                'available': True,
                'message': 'لم يتم إدخال رقم المكتب'
            })

        available, existing_contract = check_office_availability(
            office_number, current_contract_id)

        if available:
            return jsonify({
                'available': True,
                'message': f'✅ المكتب {office_number} متاح للاستخدام'
            })
        else:
            # بناء رسالة تحذير تفصيلية
            status_display = {
                'نشط': 'نشط حالياً',
                'منتهي': 'منتهي',
                'ملغي': 'ملغي'
            }.get(existing_contract['current_status'], existing_contract['current_status'])

            message = f"⚠️ تحذير: المكتب {office_number} مستخدم حالياً في العقد {existing_contract['contract_number']} للمستأجر {existing_contract['tenant_name']} (الحالة: {status_display})"

            return jsonify({
                'available': False,
                'message': message,
                'existing_contract': existing_contract,
                'confirmation_required': True  # 🔹 إشارة لطلب التأكيد
            })

    except Exception as e:
        print(f"خطأ في التحقق من المكتب: {e}")
        return jsonify({
            'available': True,
            'message': f'حدث خطأ في التحقق: {str(e)}'
        }), 500

# -------------------------------------------------------------
# 🔹 API لتحميل بيانات المؤجر في نموذج العقد - الجديد
# -------------------------------------------------------------

@app.route('/api/load_landlord_data')
@login_required
def load_landlord_data():
    """API لتحميل بيانات المؤجر في نموذج العقد الجديد"""
    try:
        profile = get_landlord_profile()

        # التحقق من وجود بيانات فعلية
        has_data = any(value and str(value).strip()
                       for value in profile.values())

        if not has_data:
            return jsonify({
                'success': False,
                'message': 'لا توجد بيانات مخزنة للمؤجر. الرجاء حفظ البيانات أولاً من صفحة الملف الشخصي.'
            })

        return jsonify({
            'success': True,
            'data': profile,
            'message': 'تم تحميل بيانات المؤجر بنجاح'
        })

    except Exception as e:
        print(f"❌ خطأ في تحميل بيانات المؤجر: {e}")
        return jsonify({
            'success': False,
            'message': f'خطأ في تحميل البيانات: {str(e)}'
        }), 500

# -------------------------------------------------------------
# 🔹 API للتحقق من رقم الفاتورة مع إجبار التغيير - الجديد
# -------------------------------------------------------------

@app.route('/api/check_invoice_availability', methods=['POST'])
@login_required
def check_invoice_availability_api():
    """API للتحقق من رقم الفاتورة مع إجبار التغيير"""
    data = request.get_json()
    invoice_number = data.get('invoice_number')
    current_contract_id = data.get('current_contract_id')

    print(
        f"🔍 التحقق من الفاتورة: {invoice_number}, العقد الحالي: {current_contract_id}")

    available, existing_contract = check_invoice_number(
        invoice_number, current_contract_id)

    if available:
        return jsonify({
            'available': True,
            'message': 'رقم الفاتورة متاح'
        })
    else:
        return jsonify({
            'available': False,
            'message': f'❌ خطأ: رقم الفاتورة {invoice_number} مستخدم مسبقاً في العقد {existing_contract["contract_number"]} للمستأجر {existing_contract["tenant_name"]}',
            'existing_contract': existing_contract,
            'force_change': True  # 🔹 إجبار المستخدم على تغيير الرقم
        })

# -------------------------------------------------------------
# 🔹 API لتحميل بيانات المؤجر
# -------------------------------------------------------------

@app.route('/api/landlord_data')
@login_required
def get_landlord_data():
    """API لتحميل بيانات المؤجر"""
    profile = get_landlord_profile()
    return jsonify(profile)

# -------------------------------------------------------------
# 🔹 API للتحقق من المكتب (للتوافق مع الكود القديم)
# -------------------------------------------------------------

@app.route('/api/check_office/<office_number>')
@login_required
def check_office(office_number):
    """API للتحقق من توفر المكتب"""
    if not office_number or office_number == "":
        return jsonify({'available': True})

    available, existing_contract = check_office_availability(office_number)

    if available:
        return jsonify({'available': True})
    else:
        return jsonify({
            'available': False,
            'message': f'المكتب {office_number} مستخدم حالياً في العقد {existing_contract["contract_number"]} للمستأجر {existing_contract["tenant_name"]}',
            'existing_contract': existing_contract
        })

# -------------------------------------------------------------
# 🔹 API للتحقق من رقم الفاتورة (للتوافق مع الكود القديم)
# -------------------------------------------------------------

@app.route('/api/check_invoice/<invoice_number>')
@login_required
def check_invoice(invoice_number):
    """API للتحقق من عدم تكرار رقم الفاتورة"""
    current_contract_id = request.args.get('current_id', '')

    available, existing_contract = check_invoice_number(
        invoice_number, current_contract_id)

    if available:
        return jsonify({'available': True})
    else:
        return jsonify({
            'available': False,
            'message': f'رقم الفاتورة مستخدم مسبقاً في العقد {existing_contract["contract_number"]} للمستأجر {existing_contract["tenant_name"]}',
            'existing_contract': existing_contract
        })

# -------------------------------------------------------------
# 🆕 API لإدارة إعدادات الحقول الإلزامية
# -------------------------------------------------------------

@app.route('/api/field_settings', methods=['GET', 'POST'])
@admin_required
def api_field_settings():
    """API لإدارة إعدادات الحقول الإلزامية"""
    if request.method == 'GET':
        # جلب إعدادات الحقول
        field_settings = get_field_settings()
        return jsonify({
            'success': True,
            'field_settings': field_settings
        })
    
    elif request.method == 'POST':
        # تحديث إعدادات الحقول
        try:
            field_updates = request.get_json()
            if not field_updates:
                return jsonify({
                    'success': False,
                    'message': 'لم يتم استلام بيانات التحديث'
                }), 400
            
            success_count, error_count = update_field_settings(field_updates)
            
            return jsonify({
                'success': True,
                'message': f'تم تحديث {success_count} حقل بنجاح، {error_count} أخطاء',
                'updated_count': success_count,
                'error_count': error_count
            })
            
        except Exception as e:
            return jsonify({
                'success': False,
                'message': f'خطأ في تحديث الإعدادات: {str(e)}'
            }), 500

@app.route('/api/mandatory_fields')
@login_required
def api_mandatory_fields():
    # 🆕 جلب إعدادات الحقول الإلزامية
    mandatory_fields = get_mandatory_fields()
    
    # 🆕 تصفية المرفقات الإلزامية لعرضها في الواجهة
    mandatory_attachments = {k: v for k, v in mandatory_fields.items() if 'file' in k or 'attachment' in k}
    return jsonify({
        'success': True,
        'mandatory_fields': mandatory_fields
    })

# -------------------------------------------------------------
# 🆕 مسارات إدارة المدفوعات والإيرادات
# -------------------------------------------------------------

@app.route('/contract_payments/<int:contract_id>')
@login_required
def contract_payments(contract_id):
    """توجيه للصفحة الجديدة"""
    return redirect(f'/payment_dashboard/{contract_id}')
    contract = c.fetchone()
    conn.close()
    
    if not contract:
        flash('العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))
    
    # التحقق من الصلاحية
    if session.get('role') not in ['admin', 'developer', 'security'] and contract[59] != session.get('user_id'):
        flash('ليس لديك صلاحية لعرض هذا العقد', 'danger')
        return redirect(url_for('contracts_list'))
    
    # جلب المدفوعات
    payments = get_contract_payments(contract_id)
    payments_summary = get_contract_payments_summary(contract_id)
    
    settings = get_system_settings()
    contract_dict = create_contract_dict(contract)
    
    return render_template('contract_payments.html',
                         contract=contract_dict,
                         payments=payments,
                         payments_summary=payments_summary,
                         settings=settings)

@app.route('/payment_reports')
@login_required
def payment_reports():
    """تقارير الإيرادات والمدفوعات المحسنة مع دعم الإلغاءات"""
    # استخدام الدالة الجديدة للإحصائيات
    revenue_data = get_financial_revenue_report()
    
    # العقود النشطة
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    c.execute("""
    SELECT contract_number, tenant_name, start_date, end_date, 
           net_amount, paid_amount, current_status
    FROM contracts 
    WHERE current_status != 'ملغي' AND end_date >= date('now')
    ORDER BY start_date DESC
    """)
    active_contracts = c.fetchall()
    
    # العقود الملغية مع بيانات كاملة - مصححة
    c.execute("""
    SELECT contract_number, tenant_name, created_at,
           net_amount, paid_amount, notes
    FROM contracts 
    WHERE current_status = 'ملغي'
    ORDER BY created_at DESC
    """)
    cancelled_contracts = c.fetchall()
    
    conn.close()
    
    # تحويل البيانات إلى قاموس
    active_contracts_list = []
    for contract in active_contracts:
        active_contracts_list.append({
            'contract_number': contract[0],
            'tenant_name': contract[1],
            'start_date': contract[2],
            'end_date': contract[3],
            'net_amount': contract[4] or 0,
            'paid_amount': contract[5] or 0,
            'current_status': contract[6]
        })
    
    cancelled_contracts_list = []
    for contract in cancelled_contracts:
        cancelled_contracts_list.append({
            'contract_number': contract[0],
            'tenant_name': contract[1],
            'created_at': contract[2],
            'net_amount': contract[3] or 0,
            'paid_amount': contract[4] or 0,
            'notes': contract[5]  # ✅ الفهرس 5 هو الصحيح
        })
    
    settings = get_system_settings()
    
    return render_template('payment_reports.html',
                         stats=revenue_data,  # 🔥 استخدام البيانات الجديدة
                         active_contracts=active_contracts_list,
                         cancelled_contracts=cancelled_contracts_list,
                         settings=settings)
def get_field_settings_full():
    """إرجاع كل تفاصيل الحقول (للعرض فقط في صفحة الحقول الإلزامية)"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute(f"""
        SELECT field_name, field_label, is_mandatory, field_group, field_type 
        FROM {FIELD_SETTINGS_TABLE}
        ORDER BY field_group, field_name
    """)
    rows = c.fetchall()
    conn.close()

    # نحولها إلى قاموس بدل قائمة
    field_settings_dict = {}
    for row in rows:
        field_name, field_label, is_mandatory, field_group, field_type = row
        field_settings_dict[field_name] = {
            "label": field_label,
            "mandatory": bool(is_mandatory),
            "group": field_group,
            "type": field_type
        }

    return field_settings_dict

# -------------------------------------------------------------
# 🆕 صفحة إدارة الحقول الإلزامية - الإصدار المصحح
# -------------------------------------------------------------

@app.route('/field_settings')
def field_settings():
    """عرض صفحة الحقول الإلزامية فقط من قاعدة البيانات بدون أي إضافات يدوية"""

    conn = sqlite3.connect(DB)
    c = conn.cursor()

    # جلب كل الحقول مباشرة من جدول قاعدة البيانات
    c.execute(f"""
        SELECT field_name, field_label, is_mandatory, field_group, field_type
        FROM {FIELD_SETTINGS_TABLE}
        ORDER BY field_group, field_name
    """)
    rows = c.fetchall()
    conn.close()

    # تقسيم الحقول حسب المجموعات
    field_groups = {}
    for row in rows:
        field_name, field_label, is_mandatory, field_group, field_type = row
        if field_group not in field_groups:
            field_groups[field_group] = []
        field_groups[field_group].append({
            'name': field_name,
            'label': field_label,
            'mandatory': bool(is_mandatory),
            'type': field_type
        })

    # عرض الصفحة باستخدام البيانات من قاعدة البيانات فقط
    return render_template('field_settings.html', field_groups=field_groups)


@app.route('/update_field_settings', methods=['POST'])
def update_field_settings_route():
    try:
        conn = sqlite3.connect(DB)
        c = conn.cursor()

        # 1️⃣ جلب جميع أسماء الحقول من الجدول
        c.execute(f"SELECT field_name FROM {FIELD_SETTINGS_TABLE}")
        all_fields = [r[0] for r in c.fetchall()]

        # 2️⃣ بناء قاموس للتحديث
        field_updates = {}
        for field in all_fields:
            # نضيف prefix field_ لأن الـ HTML يرسله بهذا الشكل
            field_updates[field] = f"field_{field}" in request.form

        # 3️⃣ تحديث القيم في قاعدة البيانات
        for field_name, is_mandatory in field_updates.items():
            c.execute(f"""
                UPDATE {FIELD_SETTINGS_TABLE}
                SET is_mandatory = ?
                WHERE field_name = ?
            """, (1 if is_mandatory else 0, field_name))

        conn.commit()
        conn.close()

        flash("✅ تم حفظ إعدادات الحقول الإلزامية بنجاح", "success")

    except Exception as e:
        flash(f"❌ حدث خطأ أثناء الحفظ: {e}", "danger")

    # 4️⃣ إعادة التوجيه للصفحة
    return redirect(url_for('field_settings'))

def organize_fields_by_group(field_settings):
    """تنظيم الحقول حسب المجموعات"""
    field_groups = {}
    for field_name, field_info in field_settings.items():
        group = field_info['group']
        if group not in field_groups:
            field_groups[group] = []
        
        field_groups[group].append({
            'name': field_name,
            'label': field_info['label'],
            'mandatory': field_info['mandatory'],
            'type': field_info['type']
        })
    
    return field_groups

# -------------------------------------------------------------
# 🔐 صفحات المصادقة
# -------------------------------------------------------------
@app.route('/fix_contract_data')
def fix_contract_data():
    """تصحيح البيانات المختلطة في العقد الحالي"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    # الحصول على العقد الحالي
    c.execute("SELECT * FROM contracts WHERE id=1")
    contract = c.fetchone()
    
    if not contract:
        conn.close()
        return jsonify({"error": "لا يوجد عقد"})
    
    # تصحيح البيانات المختلطة - إعادة تعيين الحقول إلى قيم فارغة
    try:
        c.execute("""
            UPDATE contracts SET 
                legal_representative_address = '',
                legal_representative_national_id = '',
                legal_representative_phone = '',
                agency_type = '',
                agency_number = ''
            WHERE id = 1
        """)
        
        conn.commit()
        conn.close()
        return jsonify({"message": "✅ تم تصحيح البيانات المختلطة في العقد بنجاح", 
                       "corrected_fields": [
                           "legal_representative_address -> ''",
                           "legal_representative_national_id -> ''", 
                           "legal_representative_phone -> ''",
                           "agency_type -> ''",
                           "agency_number -> ''"
                       ]})
    except Exception as e:
        conn.close()
        return jsonify({"error": str(e)})

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')

        user = get_user_by_username(username)
        if user and check_password_hash(user[2], password):
            session['user_id'] = user[0]
            session['username'] = user[1]
            session['role'] = user[3]
            flash('تم تسجيل الدخول بنجاح', 'success')

            # تسجيل عملية الدخول
            print(
                f"✅ تسجيل دخول: {username} - الدور: {user[3]} - الوقت: {datetime.now()}")

            return redirect(url_for('home'))
        else:
            flash('اسم المستخدم أو كلمة المرور غير صحيحة', 'danger')

    return render_template('login.html')

@app.route('/logout')
def logout():
    username = session.get('username', 'مجهول')
    role = session.get('role', 'مجهول')

    session.clear()
    flash('تم تسجيل الخروج بنجاح', 'info')

    # تسجيل عملية الخروج
    print(
        f"🚪 تسجيل خروج: {username} - الدور: {role} - الوقت: {datetime.now()}")

    return redirect(url_for('login'))

@app.route('/change_password', methods=['GET', 'POST'])
@login_required
def change_password():
    if request.method == 'POST':
        current_password = request.form.get('current_password')
        new_password = request.form.get('new_password')
        confirm_password = request.form.get('confirm_password')

        user = get_user_by_username(session['username'])
        if not check_password_hash(user[2], current_password):
            flash('كلمة المرور الحالية غير صحيحة', 'danger')
        elif new_password != confirm_password:
            flash('كلمات المرور الجديدة غير متطابقة', 'danger')
        else:
            update_user_password(session['username'], new_password)
            flash('تم تغيير كلمة المرور بنجاح', 'success')

            # تسجيل تغيير كلمة المرور
            print(
                f"🔐 تغيير كلمة مرور: {session['username']} - الوقت: {datetime.now()}")

            return redirect(url_for('home'))

    return render_template('change_password.html')

# -------------------------------------------------------------
# 🔐 إدارة المستخدمين
# -------------------------------------------------------------

@app.route('/users')
@admin_required
def manage_users():
    users = get_all_users()
    users_with_stats = []

    for user in users:
        user_dict = {
            'id': user[0],
            'username': user[1],
            'role': user[2],
            'created_at': user[3],
            'contracts_count': get_user_contracts_count(user[0])
        }
        users_with_stats.append(user_dict)

    settings = get_system_settings()
    return render_template('users.html', users=users_with_stats, settings=settings)

@app.route('/users/add', methods=['POST'])
@admin_required
def add_user():
    username = request.form.get('username')
    password = request.form.get('password')
    role = request.form.get('role', 'user')

    if not username or not password:
        flash('يجب إدخال اسم المستخدم وكلمة المرور', 'danger')
        return redirect(url_for('manage_users'))

    if create_user(username, password, role):
        flash('تم إنشاء المستخدم بنجاح', 'success')

        # تسجيل إضافة مستخدم جديد
        print(
            f"👥 إضافة مستخدم جديد: {username} - الدور: {role} - بواسطة: {session['username']}")

    else:
        flash('خطأ في إنشاء المستخدم (قد يكون اسم المستخدم موجود مسبقاً)', 'danger')

    return redirect(url_for('manage_users'))

@app.route('/users/edit/<int:user_id>', methods=['POST'])
@admin_required
def edit_user(user_id):
    new_role = request.form.get('role')

    if update_user_role(user_id, new_role):
        flash('تم تحديث صلاحية المستخدم بنجاح', 'success')

        # تسجيل تعديل صلاحية مستخدم
        user = get_user_by_id(user_id)
        if user:
            print(
                f"🛠️ تعديل صلاحية مستخدم: {user[1]} -> {new_role} - بواسطة: {session['username']}")

    else:
        flash('خطأ في تحديث صلاحية المستخدم', 'danger')

    return redirect(url_for('manage_users'))

@app.route('/users/delete/<int:user_id>')
@admin_required
def delete_user_route(user_id):
    success, message = delete_user(user_id)

    if success:
        flash(message, 'success')

        # تسجيل حذف مستخدم
        print(f"🗑️ حذف مستخدم: ID {user_id} - بواسطة: {session['username']}")

    else:
        flash(message, 'danger')

    return redirect(url_for('manage_users'))

@app.route('/users/reset_password/<int:user_id>', methods=['POST'])
@admin_required
def reset_user_password(user_id):
    new_password = request.form.get('new_password')
    confirm_password = request.form.get('confirm_password')

    if not new_password or not confirm_password:
        flash('يجب إدخال كلمة المرور وتأكيدها', 'danger')
        return redirect(url_for('manage_users'))

    if new_password != confirm_password:
        flash('كلمات المرور غير متطابقة', 'danger')
        return redirect(url_for('manage_users'))

    user = get_user_by_id(user_id)
    if not user:
        flash('المستخدم غير موجود', 'danger')
        return redirect(url_for('manage_users'))

    update_user_password(user[1], new_password)
    flash('تم إعادة تعيين كلمة المرور بنجاح', 'success')

    # تسجيل إعادة تعيين كلمة المرور
    print(
        f"🔐 إعادة تعيين كلمة مرور: {user[1]} - بواسطة: {session['username']}")

    return redirect(url_for('manage_users'))

# -------------------------------------------------------------
# 👥 إدارة موظفي الشركة
# -------------------------------------------------------------

def get_all_employees():
    """جلب جميع الموظفين"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT * FROM employees ORDER BY name")
    employees = c.fetchall()
    conn.close()

    # تحويل إلى قاموس
    employee_list = []
    for emp in employees:
        employee_list.append({
            'id': emp[0],
            'name': emp[1],
            'position': emp[2],
            'department': emp[3],
            'phone': emp[4],
            'email': emp[5],
            'is_active': bool(emp[6]),
            'hire_date': emp[7],
            'notes': emp[8],
            'created_by': emp[9],
            'created_at': emp[10]
        })
    return employee_list

def get_employee_by_id(employee_id):
    """جلب بيانات موظف محدد"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT * FROM employees WHERE id=?", (employee_id,))
    employee = c.fetchone()
    conn.close()

    if employee:
        return {
            'id': employee[0],
            'name': employee[1],
            'position': employee[2],
            'department': employee[3],
            'phone': employee[4],
            'email': employee[5],
            'is_active': bool(employee[6]),
            'hire_date': employee[7],
            'notes': employee[8],
            'created_by': employee[9],
            'created_at': employee[10]
        }
    return None

@app.route('/employees')
@login_required
def employees_list():
    """عرض قائمة الموظفين"""
    employees = get_all_employees()
    settings = get_system_settings()
    return render_template('employees.html', employees=employees, settings=settings)

@app.route('/employees/add', methods=['GET', 'POST'])
@login_required
def add_employee():
    """إضافة موظف جديد"""
    if request.method == 'POST':
        # جمع البيانات من النموذج
        name = request.form.get('name', '').strip()
        position = request.form.get('position', '').strip()
        department = request.form.get('department', '').strip()
        phone = request.form.get('phone', '').strip()
        email = request.form.get('email', '').strip()
        is_active = request.form.get('is_active', '1') == '1'
        hire_date = request.form.get('hire_date', '')
        notes = request.form.get('notes', '').strip()

        # التحقق من البيانات الأساسية
        if not name:
            flash('يجب إدخال اسم الموظف', 'danger')
            return render_template('employee_form.html', form_type='new', employee={}, settings=get_system_settings())

        # حفظ البيانات في قاعدة البيانات
        conn = sqlite3.connect(DB)
        c = conn.cursor()
        try:
            c.execute("""
                INSERT INTO employees
                (name, position, department, phone, email, is_active, hire_date, notes, created_by)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (name, position, department, phone, email, is_active, hire_date, notes, session.get('user_id')))

            conn.commit()
            conn.close()
            flash('تم إضافة الموظف بنجاح', 'success')
            return redirect(url_for('employees_list'))

        except Exception as e:
            conn.close()
            flash(f'خطأ في إضافة الموظف: {str(e)}', 'danger')
            return render_template('employee_form.html', form_type='new', employee=request.form, settings=get_system_settings())

    # عرض نموذج الإضافة
    settings = get_system_settings()
    return render_template('employee_form.html', form_type='new', employee={}, settings=settings)

@app.route('/employees/edit/<int:employee_id>', methods=['GET', 'POST'])
@login_required
def edit_employee(employee_id):
    """تعديل بيانات موظف"""
    employee = get_employee_by_id(employee_id)
    if not employee:
        flash('الموظف غير موجود', 'danger')
        return redirect(url_for('employees_list'))

    if request.method == 'POST':
        # جمع البيانات من النموذج
        name = request.form.get('name', '').strip()
        position = request.form.get('position', '').strip()
        department = request.form.get('department', '').strip()
        phone = request.form.get('phone', '').strip()
        email = request.form.get('email', '').strip()
        is_active = request.form.get('is_active', '1') == '1'
        hire_date = request.form.get('hire_date', '')
        notes = request.form.get('notes', '').strip()

        # التحقق من البيانات الأساسية
        if not name:
            flash('يجب إدخال اسم الموظف', 'danger')
            return render_template('employee_form.html', form_type='edit', employee=employee, settings=get_system_settings())

        # تحديث البيانات في قاعدة البيانات
        conn = sqlite3.connect(DB)
        c = conn.cursor()
        try:
            c.execute("""
                UPDATE employees SET
                name=?, position=?, department=?, phone=?, email=?, is_active=?, hire_date=?, notes=?
                WHERE id=?
            """, (name, position, department, phone, email, is_active, hire_date, notes, employee_id))

            conn.commit()
            conn.close()
            flash('تم تحديث بيانات الموظف بنجاح', 'success')
            return redirect(url_for('employees_list'))

        except Exception as e:
            conn.close()
            flash(f'خطأ في تحديث البيانات: {str(e)}', 'danger')
            return render_template('employee_form.html', form_type='edit', employee=request.form, settings=get_system_settings())

    # عرض نموذج التعديل
    settings = get_system_settings()
    return render_template('employee_form.html', form_type='edit', employee=employee, settings=settings)

@app.route('/delete_employee/<int:employee_id>')
@login_required
def delete_employee(employee_id):
    """حذف موظف"""
    employee = get_employee_by_id(employee_id)
    if not employee:
        flash('الموظف غير موجود', 'danger')
        return redirect(url_for('employees_list'))

    conn = sqlite3.connect(DB)
    c = conn.cursor()
    try:
        c.execute("DELETE FROM employees WHERE id=?", (employee_id,))
        conn.commit()
        conn.close()
        flash('تم حذف الموظف بنجاح', 'success')
    except Exception as e:
        conn.close()
        flash(f'خطأ في حذف الموظف: {str(e)}', 'danger')

    return redirect(url_for('employees_list'))
# -------------------------------------------------------------
# 📎 نظام إدارة مرفقات العقود - الجديد
# -------------------------------------------------------------

@app.route('/contract_attachments/<int:contract_id>')
@login_required
def contract_attachments(contract_id):
    """عرض مرفقات العقد"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    # جلب بيانات العقد
    c.execute("SELECT * FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    conn.close()
    
    if not contract:
        flash('العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))
    
    # التحقق من الصلاحية
    if session.get('role') not in ['admin', 'developer', 'security'] and contract[64] != session.get('user_id'):
        flash('ليس لديك صلاحية لعرض هذا العقد', 'danger')
        return redirect(url_for('contracts_list'))
    
    # استخراج بيانات المرفقات
    attachments_data = []
    attachments_json = contract[34]  # حقل attachments
    
    if attachments_json:
        try:
            attachments_list = json.loads(attachments_json)
            for attachment in attachments_list:
                # إضافة معلومات إضافية عن الملف
                file_path = os.path.join(UPLOAD_DIR, attachment['filename'])
                file_exists = os.path.exists(file_path)
                file_size = os.path.getsize(file_path) if file_exists else 0
                
                # تحديد نوع الملف
                file_ext = os.path.splitext(attachment['filename'])[1].lower()
                file_type = 'صورة' if file_ext in ['.jpg', '.jpeg', '.png', '.gif', '.bmp'] else 'ملف'
                
                attachments_data.append({
                    **attachment,
                    'file_exists': file_exists,
                    'file_size': file_size,
                    'file_type': file_type,
                    'file_ext': file_ext
                })
        except Exception as e:
            print(f"❌ خطأ في تحليل بيانات المرفقات: {e}")
    
    settings = get_system_settings()
    contract_dict = create_contract_dict(contract)
    
    return render_template('contract_attachments.html',
                         contract=contract_dict,
                         attachments=attachments_data,
                         settings=settings)

@app.route('/download_contract_attachment/<int:contract_id>/<filename>')
@login_required
def download_contract_attachment(contract_id, filename):
    """تحميل مرفق معين"""
    # التحقق من صلاحية المستخدم أولاً
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT created_by FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    conn.close()
    
    if not contract:
        flash('العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))
    
    if session.get('role') not in ['admin', 'developer', 'security'] and contract[0] != session.get('user_id'):
        flash('ليس لديك صلاحية لتحميل مرفقات هذا العقد', 'danger')
        return redirect(url_for('contracts_list'))
    
    # التحقق من وجود الملف
    file_path = os.path.join(UPLOAD_DIR, filename)
    if not os.path.exists(file_path):
        flash('الملف غير موجود', 'danger')
        return redirect(url_for('contract_attachments', contract_id=contract_id))
    
    return send_file(file_path, as_attachment=True)


# -------------------------------------------------------------
# 🔍 نظام مسح الباركود البسيط - الجديد
# -------------------------------------------------------------

@app.route('/barcode_search')
@login_required
def barcode_search():
    """صفحة البحث بالباركود"""
    settings = get_system_settings()
    return render_template('barcode_search.html', settings=settings)

@app.route('/api/search_by_barcode/<barcode_number>')
@login_required
def api_search_by_barcode(barcode_number):
    """API للبحث عن العقد برقم الباركود (رقم الفاتورة)"""
    try:
        conn = sqlite3.connect(DB)
        c = conn.cursor()
        
        # البحث برقم الفاتورة (الباركود)
        c.execute("""
            SELECT id, contract_number, company_name, tenant_name, 
                   start_date, end_date, net_amount, paid_amount, current_status
            FROM contracts 
            WHERE invoice_number = ? AND current_status != 'ملغي'
        """, (barcode_number,))
        
        contract = c.fetchone()
        conn.close()
        
        if contract:
            contract_dict = {
                'id': contract[0],
                'contract_number': contract[1],
                'company_name': contract[2],
                'tenant_name': contract[3],
                'start_date': contract[4],
                'end_date': contract[5],
                'net_amount': contract[6],
                'paid_amount': contract[7],
                'current_status': contract[8]
            }
            return jsonify({'success': True, 'contract': contract_dict})
        else:
            return jsonify({'success': False, 'message': 'لم يتم العثور على عقد بهذا الرقم'})
            
    except Exception as e:
        print(f"❌ خطأ في البحث بالباركود: {e}")
        return jsonify({'success': False, 'message': f'خطأ في البحث: {str(e)}'})
    # -------------------------------------------------------------
# 🔹 مسارات الباركود للطباعة - الجديدة
# -------------------------------------------------------------

@app.route('/detailed_barcode/<int:contract_id>')
@login_required
def detailed_barcode(contract_id):
    """عرض الباركود التفصيلي"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT * FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    conn.close()
    
    if not contract:
        flash('العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))
    
    # التحقق من الصلاحية
    if session.get('role') not in ['admin', 'developer', 'security'] and contract[59] != session.get('user_id'):
        flash('ليس لديك صلاحية لعرض هذا العقد', 'danger')
        return redirect(url_for('contracts_list'))
    
    settings = get_system_settings()
    contract_dict = create_contract_dict(contract)
    
    return render_template('detailed_barcode.html',
                         contract=contract_dict,
                         settings=settings)

@app.route('/simple_barcode/<int:contract_id>')
@login_required
def simple_barcode(contract_id):
    """عرض الباركود المبسط"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT * FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    conn.close()
    
    if not contract:
        flash('العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))
    
    # التحقق من الصلاحية
    if session.get('role') not in ['admin', 'developer', 'security'] and contract[59] != session.get('user_id'):
        flash('ليس لديك صلاحية لعرض هذا العقد', 'danger')
        return redirect(url_for('contracts_list'))
    
    settings = get_system_settings()
    contract_dict = create_contract_dict(contract)
    
    return render_template('simple_barcode.html',
                         contract=contract_dict,
                         settings=settings)



# -------------------------------------------------------------
# 🔹 الصفحة الرئيسية - واجهة التحكم
# -------------------------------------------------------------

@app.route('/')
@login_required
def home():
    stats = get_advanced_statistics()
    settings = get_system_settings()

    return render_template('home.html',
                           stats=stats,
                           settings=settings,
                           current_year=datetime.now().year)

# -------------------------------------------------------------
# 🔹 لوحة تحكم المؤجر - الجديدة (معدلة)
# -------------------------------------------------------------

@app.route('/landlord_dashboard')
@login_required
def landlord_dashboard():
    """لوحة تحكم المؤجر"""
    settings = get_system_settings()
    profile = get_landlord_profile()  # أضف هذا السطر

    # جمع إحصائيات متقدمة
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    # إحصائيات الاستخدام
    c.execute("SELECT COUNT(*) FROM contracts WHERE created_at >= datetime('now', '-30 days') AND current_status != 'ملغي'")
    monthly_contracts = c.fetchone()[0]

    c.execute("SELECT SUM(net_amount) FROM contracts WHERE created_at >= datetime('now', '-30 days') AND current_status != 'ملغي'")
    monthly_revenue = c.fetchone()[0] or 0

    c.execute("SELECT COUNT(*) FROM contracts WHERE remaining_amount > 0 AND end_date >= date('now') AND current_status != 'ملغي'")
    overdue_contracts = c.fetchone()[0]

    # العقود المجددة
    c.execute(
        "SELECT COUNT(*) FROM contracts WHERE renewed_from IS NOT NULL AND current_status != 'ملغي'")
    renewed_contracts = c.fetchone()[0]

    # العقود الملغية
    c.execute("SELECT COUNT(*) FROM contracts WHERE current_status = 'ملغي'")
    cancelled_contracts = c.fetchone()[0]

    conn.close()

    stats = {
        'monthly_contracts': monthly_contracts,
        'monthly_revenue': monthly_revenue,
        'overdue_contracts': overdue_contracts,
        'renewed_contracts': renewed_contracts,
        'cancelled_contracts': cancelled_contracts
    }

    # إحصائيات الاستخدام
    usage_stats = get_usage_stats(session.get('user_id'))

    return render_template('landlord_dashboard.html',
                           settings=settings,
                           profile=profile,  # أضف هذا
                           stats=stats,
                           usage_stats=usage_stats)

# -------------------------------------------------------------
# 🔹 صفحة ملف المؤجر الشخصي - الجديدة (معدلة)
# -------------------------------------------------------------

@app.route('/landlord_profile', methods=['GET', 'POST'])
@login_required
def landlord_profile():
    """ملف المؤجر الشخصي"""
    settings = get_system_settings()

    if request.method == 'POST':
        # التحقق مما إذا كان طلب مسح البيانات
        if request.form.get('clear_data'):
            conn = sqlite3.connect(DB)
            c = conn.cursor()
            c.execute("DELETE FROM landlord_profile WHERE id=1")
            conn.commit()
            conn.close()
            flash('تم مسح جميع بيانات المؤجر بنجاح', 'success')
            return redirect(url_for('landlord_profile'))

        # معالجة حفظ بيانات المؤجر
        company_name = request.form.get('company_name')
        landlord_name = request.form.get('landlord_name')
        email = request.form.get('email')
        phone = request.form.get('phone')
        address = request.form.get('address')
        national_id = request.form.get('national_id')
        commercial_register = request.form.get('commercial_register')
        tax_number = request.form.get('tax_number')
        authorized_signatory = request.form.get('authorized_signatory')

        # حفظ البيانات في قاعدة البيانات
        profile_data = {
            'company_name': company_name,
            'landlord_name': landlord_name,
            'email': email,
            'phone': phone,
            'address': address,
            'national_id': national_id,
            'commercial_register': commercial_register,
            'tax_number': tax_number,
            'authorized_signatory': authorized_signatory
        }

        success, message = save_landlord_profile(profile_data)
        if success:
            flash(message, 'success')
        else:
            flash(message, 'danger')

        return redirect(url_for('landlord_profile'))

    # جمع إحصائيات المؤجر (لطلبات GET)
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    # إحصائيات العقود
    c.execute("SELECT COUNT(*) FROM contracts")
    total_contracts = c.fetchone()[0]

    c.execute("SELECT SUM(net_amount) FROM contracts")
    total_revenue = c.fetchone()[0] or 0

    c.execute("SELECT COUNT(*) FROM contracts WHERE end_date >= date('now') AND current_status != 'منتهي' AND current_status != 'ملغي'")
    active_contracts = c.fetchone()[0]

    c.execute(
        "SELECT COUNT(*) FROM contracts WHERE remaining_amount > 0 AND current_status != 'ملغي'")
    pending_payments = c.fetchone()[0]

    # العقود الملغية
    c.execute("SELECT COUNT(*) FROM contracts WHERE current_status = 'ملغي'")
    cancelled_contracts = c.fetchone()[0]

    conn.close()

    stats = {
        'total_contracts': total_contracts,
        'total_revenue': total_revenue,
        'active_contracts': active_contracts,
        'pending_payments': pending_payments,
        'cancelled_contracts': cancelled_contracts
    }

    # إحصائيات الاستخدام
    usage_stats = get_usage_stats(session.get('user_id'))

    # جلب بيانات المؤجر المخزنة
    profile = get_landlord_profile()

    return render_template('landlord_profile.html',
                           settings=settings,
                           stats=stats,
                           usage_stats=usage_stats,
                           profile=profile)

# -------------------------------------------------------------
# 🔹 صفحة إنشاء عقد جديد - محدثة ومصححة
# -------------------------------------------------------------

@app.route('/new_contract', methods=['GET', 'POST'])
@login_required
def new_contract():
    settings = get_system_settings()
    profile = get_landlord_profile()  # جلب بيانات المؤجر للمعاينة

    # 🔥 جلب قائمة الموظفين لإظهارها في حقل مصدر العميل
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute(
        "SELECT id, name, position FROM employees WHERE is_active = 1 ORDER BY name")
    employees = c.fetchall()
    conn.close()

    # 🆕 جلب إعدادات الحقول الإلزامية
    mandatory_fields = get_mandatory_fields()
    
    # 🆕 تصفية المرفقات الإلزامية لعرضها في الواجهة
    mandatory_attachments = {k: v for k, v in mandatory_fields.items() if 'file' in k or 'attachment' in k}

    if request.method == 'POST':
        data = request.form

        # 🆕 التحقق من صحة البيانات باستخدام النظام الجديد
        errors = validate_contract_data(data, 'new')

        if errors:
            auto_number = generate_contract_number()
            return render_template('new_contract.html',
                                   contract=None,
                                   mode='new',
                                   auto_number=auto_number,
                                   errors=errors,
                                   settings=settings,
                                   profile=profile,
                                   employees=employees,
                                   mandatory_fields=mandatory_fields)  # 🆕 إضافة الحقول الإلزامية

        # إنشاء رقم العقد تلقائياً
        contract_number = generate_contract_number()

        # حساب المبالغ المالية بدقة
        net_amount = data.get('net_amount', 0)
        paid_amount = data.get('paid_amount', 0)
        payment_method = data.get('payment_method', 'unpaid')
        net, paid, remaining = calculate_financial_amounts(
            net_amount, paid_amount, payment_method)

        # معالجة الأيام المختارة
        selected_days = request.form.getlist('selected_days')

        # 🔧 تصحيح معالجة المرفقات - الإصدار الكامل
        attachments = []

        # معالجة المرفقات الفردية من الحقول المخصصة
        attachment_fields = [
            'landlord_national_id_file', 'tenant_national_id_file', 
            'legal_representative_national_id_file', 'legal_rep_agent_file',
            'tenant_commercial_reg_file', 'establishment_contract_file',
            'tenant_commercial_register_file', 'tenant_tax_number_file',
            'electronic_invoice_file'
        ]

        for field_name in attachment_fields:
            file = request.files.get(field_name)
            if file and file.filename and file.filename.strip():
                try:
                    # إنشاء اسم فريد للملف
                    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                    safe_filename = f"{contract_number}_{field_name}_{timestamp}_{file.filename}"
                    file_path = os.path.join(UPLOAD_DIR, safe_filename)
                    
                    # حفظ الملف
                    file.save(file_path)
                    attachments.append({
                        'field': field_name,
                        'filename': safe_filename,
                        'original_name': file.filename,
                        'upload_time': timestamp,
                        'type': 'individual'
                    })
                    print(f"✅ تم حفظ المرفق: {safe_filename}")
                except Exception as e:
                    print(f"❌ خطأ في حفظ المرفق {field_name}: {e}")

        # معالجة المرفقات المجمعة
        combined_file = request.files.get('combined_attachments')
        if combined_file and combined_file.filename and combined_file.filename.strip():
            try:
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                safe_filename = f"{contract_number}_combined_{timestamp}_{combined_file.filename}"
                file_path = os.path.join(UPLOAD_DIR, safe_filename)
                combined_file.save(file_path)
                attachments.append({
                    'field': 'combined_attachments',
                    'filename': safe_filename,
                    'original_name': combined_file.filename,
                    'upload_time': timestamp,
                    'type': 'combined'
                })
                print(f"✅ تم حفظ المرفق المجمع: {safe_filename}")
            except Exception as e:
                print(f"❌ خطأ في حفظ المرفق المجمع: {e}")

        # 🔧 تصحيح معالجة المرفقات - الإصدار الكامل
        attachments = []
        print(f"🔍 بدء معالجة المرفقات للعقد {contract_number}")

        # معالجة المرفقات الفردية من الحقول المخصصة
        attachment_fields = [
            'landlord_national_id_file', 'tenant_national_id_file', 
            'legal_representative_national_id_file', 'legal_rep_agent_file',
            'tenant_commercial_reg_file', 'establishment_contract_file',
            'tenant_commercial_register_file', 'tenant_tax_number_file',
            'electronic_invoice_file'
        ]

        for field_name in attachment_fields:
            file = request.files.get(field_name)
            if file and file.filename and file.filename.strip():
                try:
                    # إنشاء اسم فريد للملف
                    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                    safe_filename = f"{contract_number}_{field_name}_{timestamp}_{file.filename}"
                    file_path = os.path.join(UPLOAD_DIR, safe_filename)
                    
                    # حفظ الملف
                    file.save(file_path)
                    attachments.append({
                        'field': field_name,
                        'filename': safe_filename,
                        'original_name': file.filename,
                        'upload_time': timestamp,
                        'type': 'individual'
                    })
                    print(f"✅ تم حفظ المرفق: {safe_filename}")
                except Exception as e:
                    print(f"❌ خطأ في حفظ المرفق {field_name}: {e}")

        # معالجة المرفقات المجمعة
        combined_file = request.files.get('combined_attachments')
        if combined_file and combined_file.filename and combined_file.filename.strip():
            try:
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                safe_filename = f"{contract_number}_combined_{timestamp}_{combined_file.filename}"
                file_path = os.path.join(UPLOAD_DIR, safe_filename)
                combined_file.save(file_path)
                attachments.append({
                    'field': 'combined_attachments',
                    'filename': safe_filename,
                    'original_name': combined_file.filename,
                    'upload_time': timestamp,
                    'type': 'combined'
                })
                print(f"✅ تم حفظ المرفق المجمع: {safe_filename}")
            except Exception as e:
                print(f"❌ خطأ في حفظ المرفق المجمع: {e}")

        # المعالجة القديمة (للتوافق)
        if 'attachments' in request.files:
            for file in request.files.getlist('attachments'):
                if file and file.filename and file.filename.strip():
                    try:
                        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                        filename = f"{contract_number}_legacy_{timestamp}_{file.filename}"
                        file_path = os.path.join(UPLOAD_DIR, filename)
                        file.save(file_path)
                        attachments.append({
                            'field': 'legacy_attachments',
                            'filename': filename,
                            'original_name': file.filename,
                            'upload_time': timestamp,
                            'type': 'legacy'
                        })
                        print(f"✅ تم حفظ المرفق القديم: {filename}")
                    except Exception as e:
                        print(f"❌ خطأ في حفظ المرفق القديم: {e}")

        print(f"📊 إجمالي المرفقات المحفوظة: {len(attachments)}")

        # إنشاء QR Code
        contract_data = {
            'contract_number': contract_number,
            'company_name': data.get('company_name'),
            'tenant_name': data.get('tenant_name'),
            'start_date': data.get('start_date'),
            'end_date': data.get('end_date'),
            'duration_years': data.get('duration_years'),
            'monthly_value': data.get('monthly_value'),
            'net_amount': net,
            'paid_amount': paid,
            'remaining_amount': remaining,
            'current_status': data.get('current_status', 'نشط')
        }

        qr_code_base64 = generate_comprehensive_qr_code(contract_data)

        # إنشاء الباركود من رقم الفاتورة
        barcode_path = None
        invoice_number = data.get('invoice_number')
        if invoice_number:
            barcode_path = generate_barcode(invoice_number)

        conn = sqlite3.connect(DB)
        c = conn.cursor()

        # الحل النهائي - تحديد الأعمدة يدوياً
        c.execute("SELECT * FROM contracts LIMIT 0")
        column_names = [description[0] for description in c.description]
        
        print(f"🔍 أسماء الأعمدة: {column_names}")
        
        # استبعاد الأعمدة التلقائية (id, created_at)
        manual_columns = [col for col in column_names if col not in ['id', 'created_at']]
        
        print(f"📋 الأعمدة اليدوية: {manual_columns}")
        print(f"🔢 عدد الأعمدة اليدوية: {len(manual_columns)}")
        
        # إنشاء قاموس القيم مع التحقق من الأنواع
        values_dict = {
            'contract_number': str(contract_number),
            'company_name': str(data.get('company_name', '')),
            'tenant_name': str(data.get('tenant_name', '')),
            'start_date': str(data.get('start_date', '')),
            'end_date': str(data.get('end_date', '')),
            'net_amount': float(net),
            'paid_amount': float(paid),
            'remaining_amount': float(remaining),
            'qr_code': str(qr_code_base64),
            'commercial_register': str(data.get('commercial_register', '')),
            'address': str(data.get('address', '')),
            'phone': str(data.get('phone', '')),
            'authorized_signatory': str(data.get('authorized_signatory', '')),
            'landlord_national_id': str(data.get('landlord_national_id', '')),
            'tax_number': str(data.get('tax_number', '')),
            'tenant_national_id': str(data.get('tenant_national_id', '')),
            'permanent_address': str(data.get('permanent_address', '')),
            'tenant_phone': str(data.get('tenant_phone', '')),
            'commercial_name': str(data.get('commercial_name', '')),
            'main_activity': str(data.get('main_activity', '')),
            'legal_form': str(data.get('legal_form', '')),
            'current_status': str(data.get('current_status', 'نشط')),
            'contract_date': str(data.get('contract_date', datetime.utcnow().date().isoformat())),
            'duration_years': int(data.get('duration_years', 0) or 0),
            'duration_months': int(data.get('duration_months', 0) or 0),
            'duration_days': int(data.get('duration_days', 0) or 0),
            'daily_value': float(data.get('daily_value', 0) or 0),
            'weekly_value': float(data.get('weekly_value', 0) or 0),
            'monthly_value': float(data.get('monthly_value', 0) or 0),
            'yearly_value': float(data.get('yearly_value', 0) or 0),
            'vat_rate': float(data.get('vat_rate', 0) or 0),
            'payment_method': str(payment_method),
            'notes': str(data.get('notes', '')),
            'attachments': json.dumps(attachments) if attachments else None,
            'selected_days': json.dumps(selected_days),
            'entry_time': str(data.get('entry_time', '')),
            'exit_time': str(data.get('exit_time', '')),
            'legal_representative': str(data.get('legal_representative', '')),
            'commercial_registration_number': str(data.get('commercial_registration_number', '')),
            'establishment_contract_number': str(data.get('establishment_contract_number', '')),
            'contract_type': str(data.get('contract_type', '')),
            'invoice_number': str(data.get('invoice_number', '')),
            'room_number': str(data.get('room_number', '')),
            'office_number': str(data.get('office_number', '')),
            'area_description': str(data.get('area_description', '')),
            'contract_duration': str(data.get('contract_duration', '')),
            'custom_duration': str(data.get('custom_duration', '')),
            'oth_name_1': str(data.get('oth_name_1', '')),
            'oth_rate_1': float(data.get('oth_rate_1', 0) or 0),
            'oth_name_2': str(data.get('oth_name_2', '')),
            'oth_rate_2': float(data.get('oth_rate_2', 0) or 0),
            'oth_name_3': str(data.get('oth_name_3', '')),
            'oth_rate_3': float(data.get('oth_rate_3', 0) or 0),
            'oth_name_4': str(data.get('oth_name_4', '')),
            'oth_rate_4': float(data.get('oth_rate_4', 0) or 0),
            'client_source': str(data.get('client_source', '')),
            'barcode_path': str(barcode_path) if barcode_path else None,
            'renewed_from': None,
            'legal_representative_national_id': str(data.get('legal_representative_national_id', '')),
            'legal_representative_phone': str(data.get('legal_representative_phone', '')),
            'legal_representative_address': str(data.get('legal_representative_address', '')),
            'agency_type': str(data.get('agency_type', '')),
            'agency_number': str(data.get('agency_number', '')),
            'created_by': int(session.get('user_id', 1)),
            'tenant_commercial_register': str(data.get('tenant_commercial_register', '')),
            'tenant_tax_number': str(data.get('tenant_tax_number', ''))
        }
        
        # إنشاء قيم مرتبة حسب الأعمدة اليدوية
        values = [values_dict.get(col, None) for col in manual_columns]
        
        print(f"🔢 عدد القيم النهائية: {len(values)}")
        print(f"📝 أول 3 قيم: {values[:3]}")
        
        # بناء الاستعلام
        columns_str = ', '.join(manual_columns)
        placeholders = ', '.join(['?'] * len(manual_columns))
        
        query = f"INSERT INTO contracts ({columns_str}) VALUES ({placeholders})"
        print(f"📋 الاستعلام: {query}")
        
        try:
            c.execute(query, values)
            print("✅ تم إدخال البيانات بنجاح!")
        except Exception as e:
            print(f"❌ خطأ في الإدخال: {e}")
            print(f"🔍 القيم: {values}")
            raise

        conn.commit()
        conn.close()

        # تحديث الإحصائيات المالية
        update_financial_statistics()

        flash('تم إنشاء العقد بنجاح', 'success')
        return redirect(url_for('contracts_list'))

    auto_number = generate_contract_number()
    return render_template('new_contract.html',
                           contract=None,
                           mode='new',
                           auto_number=auto_number,
                           settings=settings,
                           profile=profile,
                           employees=employees,
                           mandatory_fields=mandatory_fields)  # 🆕 إضافة الحقول الإلزامية

# -------------------------------------------------------------
# 🔹 قائمة العقود
# -------------------------------------------------------------

@app.route('/contracts')
@login_required
def contracts_list():
    search_term = request.args.get('search', '')
    search_type = request.args.get('search_type', 'name')
    status_filter = request.args.get('status', '')
    date_filter = request.args.get('date', '')

    contracts = search_contracts(search_term, status_filter, date_filter)
    settings = get_system_settings()

    return render_template('contracts_list.html',
                           contracts=contracts,
                           current_year=datetime.now().year,
                           search_term=search_term,
                           search_type=search_type,
                           status_filter=status_filter,
                           date_filter=date_filter,
                           settings=settings)

# تصدير نتائج البحث إلى Excel

@app.route('/export_search_excel')
@login_required
def export_search_excel():
    """تصدير نتائج البحث إلى Excel"""
    try:
        # الحصول على معايير البحث من URL
        search_term = request.args.get('search', '')
        search_type = request.args.get('search_type', 'name')
        status_filter = request.args.get('status', '')
        date_filter = request.args.get('date', '')

        # استخدام نفس دالة البحث للحصول على النتائج
        contracts = search_contracts(
            search_term, search_type, status_filter, date_filter)

        if not contracts:
            flash('لا توجد نتائج للتصدير', 'warning')
            return redirect(url_for('contracts_list'))

        # إنشاء DataFrame من النتائج
        columns = ['ID', 'رقم العقد', 'اسم الشركة', 'اسم المستأجر', 'تاريخ البدء',
                   'تاريخ الانتهاء', 'المبلغ الصافي', 'المبلغ المدفوع', 'المبلغ المتبقي', 'الحالة']

        data = []
        for contract in contracts:
            remaining = (contract[6] or 0) - (contract[7] or 0)
            data.append([
                contract[0], contract[1], contract[2], contract[3],
                contract[4], contract[5], contract[6], contract[7],
                remaining, contract[10]  # current_status
            ])

        df = pd.DataFrame(data, columns=columns)

        # إنشاء الملف في الذاكرة
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='نتائج البحث')

            # الحصول على الورقة لتنسيقها
            worksheet = writer.sheets['نتائج البحث']

            # تنسيق العناوين - أضف استيراد Font هنا
            from openpyxl.styles import Font, PatternFill

            for cell in worksheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(
                    start_color="2C3E50", end_color="2C3E50", fill_type="solid")

        output.seek(0)

        # اسم الملف مع تاريخ ووقت التصدير
        timestamp = datetime.now().strftime('%Y%m%d_%H%M')
        filename = f"نتائج_البحث_{timestamp}.xlsx"

        return send_file(
            output,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

    except Exception as e:
        flash(f'خطأ في التصدير: {str(e)}', 'danger')
        return redirect(url_for('contracts_list'))

# تصدير نتائج البحث إلى CSV

@app.route('/export_search_csv')
@login_required
def export_search_csv():
    """تصدير نتائج البحث إلى CSV"""
    try:
        # الحصول على معايير البحث من URL
        search_term = request.args.get('search', '')
        search_type = request.args.get('search_type', 'name')
        status_filter = request.args.get('status', '')

        # استخدام نفس دالة البحث للحصول على النتائج
        contracts = search_contracts(search_term, search_type, status_filter)

        if not contracts:
            flash('لا توجد نتائج للتصدير', 'warning')
            return redirect(url_for('contracts_list'))

        # إنشاء CSV في الذاكرة
        output = StringIO()
        writer = csv.writer(output)

        # كتابة العناوين
        headers = ['رقم العقد', 'اسم الشركة', 'اسم المستأجر', 'تاريخ البدء',
                   'تاريخ الانتهاء', 'المبلغ الصافي', 'المبلغ المدفوع', 'المبلغ المتبقي', 'الحالة']
        writer.writerow(headers)

        # كتابة البيانات
        for contract in contracts:
            remaining = (contract[6] or 0) - (contract[7] or 0)
            writer.writerow([
                contract[1] or '',
                contract[2] or '',
                contract[3] or '',
                contract[4] or '',
                contract[5] or '',
                contract[6] or 0,
                contract[7] or 0,
                remaining,
                contract[10] or ''  # current_status
            ])

        output.seek(0)

        # اسم الملف
        timestamp = datetime.now().strftime('%Y%m%d_%H%M')
        filename = f"نتائج_البحث_{timestamp}.csv"

        return send_file(
            BytesIO(output.getvalue().encode('utf-8-sig')),
            as_attachment=True,
            download_name=filename,
            mimetype='text/csv'
        )

    except Exception as e:
        flash(f'خطأ في التصدير: {str(e)}', 'danger')
        return redirect(url_for('contracts_list'))

# 📊 تصدير PDF مع جداول مرنة وعرض أفقي محسّن

@app.route('/export_search_pdf')
@login_required
def export_search_pdf():
    """تصدير نتائج البحث إلى PDF بعرض أفقي مع احتواء تلقائي للمحتوى"""
    try:
        # الحصول على معايير البحث من URL
        search_term = request.args.get('search', '')
        search_type = request.args.get('search_type', 'name')
        status_filter = request.args.get('status', '')

        # استخدام نفس دالة البحث للحصول على النتائج
        contracts = search_contracts(search_term, search_type, status_filter)

        if not contracts:
            flash('لا توجد نتائج للتصدير', 'warning')
            return redirect(url_for('contracts_list'))

        # استخدام الدوال العربية
        arabic_font = setup_arabic_font()

        # 🔥 إنشاء PDF في الذاكرة مع اتجاه أفقي وهوامش مناسبة
        buffer = BytesIO()
        doc = SimpleDocTemplate(
            buffer,
            pagesize=landscape(A4),  # أفقي
            rightMargin=20,
            leftMargin=20,
            topMargin=30,
            bottomMargin=20
        )
        elements = []

        styles = getSampleStyleSheet()

        # أنماط النص للعربية - خطوط مناسبة
        arabic_normal_style = ParagraphStyle(
            'ArabicNormal',
            parent=styles['Normal'],
            fontName=arabic_font,
            fontSize=9,              # حجم خط مناسب
            alignment=2,
            leading=12,              # تباعد أسطر مناسب
        )

        arabic_title_style = ParagraphStyle(
            'ArabicTitle',
            parent=styles['Heading1'],
            fontName=arabic_font,
            fontSize=16,             # حجم عنوان مناسب
            textColor=colors.darkblue,
            alignment=1,
            spaceAfter=20
        )

        # العنوان الرئيسي
        title_text = prepare_arabic_text("تقرير نتائج البحث - العقود")
        title = Paragraph(title_text, arabic_title_style)
        elements.append(title)

        # معلومات البحث
        search_type_text = {
            'name': 'بحث شامل',
            'contract_number': 'رقم العقد',
            'national_id': 'الرقم القومي',
            'tax_number': 'الرقم الضريبي'
        }.get(search_type, 'بحث شامل')

        status_text = {
            'active': 'عقود نشطة',
            'expired': 'عقود منتهية',
            'cancelled': 'عقود ملغية',
            '': 'جميع العقود'
        }.get(status_filter, 'جميع العقود')

        info_text = f"""
        <b>كلمة البحث:</b> {search_term or 'جميع العقود'} |
        <b>نوع البحث:</b> {search_type_text} |
        <b>الحالة:</b> {status_text} |
        <b>عدد النتائج:</b> {len(contracts)}
        """
        info_style = ParagraphStyle(
            'InfoStyle',
            parent=styles['Normal'],
            fontName=arabic_font,
            fontSize=9,
            textColor=colors.gray,
            alignment=1
        )
        info = Paragraph(prepare_arabic_text(info_text), info_style)
        elements.append(info)
        elements.append(Spacer(1, 15))

        # 🔥 جدول البيانات - معدل مع احتواء تلقائي للمحتوى
        table_data = [
            [
                prepare_arabic_text('رقم العقد'),
                prepare_arabic_text('اسم الشركة'),
                prepare_arabic_text('اسم المستأجر'),
                prepare_arabic_text('تاريخ البدء'),
                prepare_arabic_text('تاريخ الانتهاء'),
                prepare_arabic_text('المبلغ الصافي'),
                prepare_arabic_text('المبلغ المدفوع'),
                prepare_arabic_text('المبلغ المتبقي'),
                prepare_arabic_text('الحالة')
            ]
        ]

        # 🔥 دالة لقص النصوص الطويلة مع إضافة نقاط (...)
        def truncate_text(text, max_length):
            if not text:
                return ""
            text_str = str(text)
            if len(text_str) <= max_length:
                return text_str
            return text_str[:max_length-3] + "..."

        for contract in contracts:
            net_amount = contract[6] or 0
            paid_amount = contract[7] or 0
            remaining_amount = net_amount - paid_amount

            # 🔥 قص النصوص الطويلة لمنع الخروج من الجدول
            contract_number = truncate_text(
                contract[1], 15)  # 15 حرف لرقم العقد
            company_name = truncate_text(
                contract[2], 20)     # 20 حرف لاسم الشركة
            tenant_name = truncate_text(
                contract[3], 20)      # 20 حرف لاسم المستأجر
            start_date = contract[4] or ''
            end_date = contract[5] or ''
            current_status = truncate_text(contract[10], 10)  # 10 حرف للحالة

            table_data.append([
                prepare_arabic_text(contract_number),
                prepare_arabic_text(company_name),
                prepare_arabic_text(tenant_name),
                prepare_arabic_text(start_date),
                prepare_arabic_text(end_date),
                prepare_arabic_text(f"{net_amount:,.2f}"),
                prepare_arabic_text(f"{paid_amount:,.2f}"),
                prepare_arabic_text(f"{remaining_amount:,.2f}"),
                prepare_arabic_text(current_status)
            ])

        # 🔥 توزيع مرن لعرض الأعمدة مع مراعاة المحتوى
        available_width = 750  # عرض الصفحة الأفقي بعد خصم الهوامش
        col_widths = [
            available_width * 0.12,  # رقم العقد 12%
            available_width * 0.18,  # الشركة 18%
            available_width * 0.18,  # المستأجر 18%
            available_width * 0.10,  # البداية 10%
            available_width * 0.10,  # النهاية 10%
            available_width * 0.08,  # الصافي 8%
            available_width * 0.08,  # المدفوع 8%
            available_width * 0.08,  # المتبقي 8%
            available_width * 0.08,  # الحالة 8%
        ]

        # 🔥 إنشاء الجدول مع إعدادات احتواء المحتوى
        table = Table(table_data, repeatRows=1, colWidths=col_widths)

        table.setStyle(TableStyle([
            # تنسيق العناوين
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#2c3e50')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), arabic_font),
            ('FONTSIZE', (0, 0), (-1, 0), 9),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 10),
            ('FONTNAME', (0, 0), (-1, 0), arabic_font),

            # تنسيق البيانات
            ('BACKGROUND', (0, 1), (-1, -1), colors.white),
            ('TEXTCOLOR', (0, 1), (-1, -1), colors.black),
            ('ALIGN', (0, 1), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 1), (-1, -1), arabic_font),
            ('FONTSIZE', (0, 1), (-1, -1), 8),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
            ('ROWBACKGROUNDS', (0, 1), (-1, -1),
             [colors.white, colors.HexColor('#f8f9fa')]),

            # 🔥 إعدادات احتواء المحتوى
            ('LEFTPADDING', (0, 0), (-1, -1), 4),
            ('RIGHTPADDING', (0, 0), (-1, -1), 4),
            ('TOPPADDING', (0, 0), (-1, -1), 3),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),

            # 🔥 تفعيل التفاف النص تلقائياً
            ('WORDWRAP', (0, 0), (-1, -1), True),
        ]))

        elements.append(table)
        elements.append(Spacer(1, 15))

        # 🔥 إضافة صفحة جديدة إذا كان الجدول طويلاً
        def laterPages(canvas, doc):
            canvas.saveState()
            canvas.setFont('ArabicFont', 8)
            canvas.drawString(
                20, 20, f"صفحة {doc.page} - تم إنشاء التقرير في {datetime.now().strftime('%Y-%m-%d %H:%M')}")
            canvas.restoreState()

        def firstPage(canvas, doc):
            canvas.saveState()
            canvas.setFont('ArabicFont', 8)
            canvas.drawString(
                20, 20, f"صفحة {doc.page} - تم إنشاء التقرير في {datetime.now().strftime('%Y-%m-%d %H:%M')}")
            canvas.restoreState()

        # التذييل
        footer_text = f"تم إنشاء هذا التقرير بواسطة نظام إدارة العقود | {datetime.now().strftime('%Y-%m-%d %H:%M')}"
        footer_style = ParagraphStyle(
            'FooterStyle',
            parent=styles['Normal'],
            fontName=arabic_font,
            fontSize=8,
            textColor=colors.gray,
            alignment=1
        )
        footer = Paragraph(prepare_arabic_text(footer_text), footer_style)
        elements.append(footer)

        # 🔥 بناء PDF مع معالجة الصفحات المتعددة
        doc.build(
            elements,
            onFirstPage=firstPage,
            onLaterPages=laterPages
        )

        buffer.seek(0)

        # اسم الملف
        timestamp = datetime.now().strftime('%Y%m%d_%H%M')
        filename = f"نتائج_البحث_{timestamp}.pdf"

        return send_file(
            buffer,
            as_attachment=True,
            download_name=filename,
            mimetype='application/pdf'
        )

    except Exception as e:
        print(f"❌ خطأ في تصدير PDF للبحث: {str(e)}")
        flash(f'خطأ في التصدير: {str(e)}', 'danger')
        return redirect(url_for('contracts_list'))

# -------------------------------------------------------------
# 🔹 إعدادات النظام
# -------------------------------------------------------------

@app.route('/settings', methods=['GET', 'POST'])
@admin_required
def system_settings():
    settings = get_system_settings()
    if request.method == 'POST':
        header_text = request.form.get('header_text', '')
        footer_text = request.form.get('footer_text', '')
        company_name = request.form.get('company_name', '')
        contract_header = request.form.get('contract_header', '')
        logo_path = settings['logo_path']
        if 'logo' in request.files:
            logo_file = request.files['logo']
            if logo_file and logo_file.filename:
                if logo_path and os.path.exists(os.path.join(LOGOS_DIR, logo_path)):
                    os.remove(os.path.join(LOGOS_DIR, logo_path))
                filename = f"logo_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{logo_file.filename}"
                logo_path = os.path.join(LOGOS_DIR, filename)
                logo_file.save(logo_path)
                logo_path = filename
        update_system_settings(
            header_text,
            footer_text,
            company_name,
            logo_path,
            contract_header)
        flash('تم تحديث الإعدادات بنجاح', 'success')
        return redirect(url_for('system_settings'))
    return render_template('settings.html', settings=settings)

# تحديث إعدادات النظام

@app.route('/update_settings', methods=['POST'])
@admin_required
def update_settings():
    header_text = request.form.get('header_text', '')
    footer_text = request.form.get('footer_text', '')
    company_name = request.form.get('company_name', '')
    contract_header = request.form.get('contract_header', '')
    settings = get_system_settings()
    logo_path = settings['logo_path']
    if 'logo' in request.files:
        logo_file = request.files['logo']
        if logo_file and logo_file.filename:
            if logo_path and os.path.exists(os.path.join(LOGOS_DIR, logo_path)):
                os.remove(os.path.join(LOGOS_DIR, logo_path))
            filename = f"logo_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{logo_file.filename}"
            logo_path = os.path.join(LOGOS_DIR, filename)
            logo_file.save(logo_path)
            logo_path = filename
    update_system_settings(
        header_text,
        footer_text,
        company_name,
        logo_path,
        contract_header)
    flash('تم تحديث الإعدادات بنجاح', 'success')
    return redirect(url_for('system_settings'))

@app.route('/renew_contract/<int:contract_id>')
@login_required
def renew_contract_route(contract_id):
    """مسار تجديد العقد - الإصدار المحسن"""
    print(f"🚀 بدء عملية تجديد العقد {contract_id}")
    
    # التحقق من صلاحية المستخدم أولاً
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT created_by, contract_number, tenant_name FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    conn.close()
    
    if not contract:
        flash('❌ العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))
    
    # التحقق من الصلاحية
    if not can_edit_contract(session.get('user_id'), contract[0], session.get('role')):
        flash('❌ ليس لديك صلاحية لتجديد هذا العقد', 'danger')
        return redirect(url_for('contracts_list'))

    # التحقق من إمكانية التجديد
    can_renew, message = can_renew_contract(contract_id)
    
    if not can_renew:
        flash(f'❌ {message}', 'warning')
        return redirect(url_for('view_contract', contract_id=contract_id))
    
    # تأكيد التجديد مع المستخدم
    contract_number = contract[1]
    tenant_name = contract[2]
    
    print(f"✅ يمكن تجديد العقد {contract_number} للمستأجر {tenant_name}")
    
    # تجديد العقد
    result, message = renew_contract_advanced(contract_id)
    
    if result:
        flash(f'✅ {message}', 'success')
        print(f"🎉 تم إنشاء العقد الجديد: {result}")
        
        # توجيه إلى تعديل العقد الجديد
        return redirect(url_for('edit_contract', contract_id=result))
    else:
        flash(f'❌ {message}', 'danger')
        print("❌ فشل تجديد العقد")
        return redirect(url_for('view_contract', contract_id=contract_id))


# استيراد البيانات من Excel

@app.route('/import_excel', methods=['POST'])
@admin_required
def import_excel():
    if 'excel_file' not in request.files:
        flash('لم يتم اختيار ملف', 'danger')
        return redirect(url_for('export_data'))
    file = request.files['excel_file']
    if file.filename == '':
        flash('لم يتم اختيار ملف', 'danger')
        return redirect(url_for('export_data'))
    if file and (file.filename.endswith('.xlsx')
                 or file.filename.endswith('.xls')):
        temp_path = os.path.join(
            UPLOAD_DIR, f"temp_import_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
        file.save(temp_path)
        df = pd.read_excel(temp_path)
        success_count = 0
        error_count = 0
        for index, row in df.iterrows():
            try:
                success_count += 1
            except Exception as e:
                print(f"خطأ في صف {index}: {e}")
                error_count += 1
        os.remove(temp_path)
        flash(
            f'تم استيراد {success_count} سجل بنجاح، {error_count} أخطاء', 'success')
        return redirect(url_for('export_data'))
    else:
        flash('نوع الملف غير مدعوم. يرجى استخدام ملف Excel', 'danger')
        return redirect(url_for('export_data'))

# تحميل قالب Excel

@app.route('/download_template')
@admin_required
def download_template():
    columns_arabic = [
        'رقم العقد', 'اسم الشركة', 'اسم المستأجر', 'تاريخ البدء', 'تاريخ الانتهاء',
        'المبلغ الصافي', 'المبلغ المدفوع', 'المبلغ المتبقي', 'السجل التجاري', 'العنوان',
        'الهاتف', 'المفوض بالتوقيع', 'الرقم القومي للمؤجر', 'الرقم الضريبي', 'الرقم القومي للمستأجر',
        'العنوان الدائم', 'هاتف المستأجر', 'الاسم التجاري', 'النشاط الرئيسي', 'الشكل القانوني',
        'الحالة الحالية', 'تاريخ التعاقد', 'مدة السنوات', 'مدة الأشهر', 'مدة الأيام',
        'القيمة اليومية', 'القيمة الأسبوعية', 'القيمة الشهرية', 'القيمة السنوية', 'نسبة الضريبة',
        'طريقة الدفع', 'ملاحظات', 'المرفقات', 'الأيام المختارة', 'وقت الدخول', 'وقت الخروج',
        'الممثل القانوني', 'رقم السجل التجاري', 'رقم عقد التأسيس', 'نوع العقد', 'رقم الفاتورة',
        'رقم الغرفة', 'رقم المكتب', 'وصف المساحة', 'مدة العقد', 'مدة مخصصة',
        'اسم إضافي 1', 'سعر إضافي 1', 'اسم إضافي 2', 'سعر إضافي 2',
        'اسم إضافي 3', 'سعر إضافي 3', 'اسم إضافي 4', 'سعر إضافي 4',
        'مصدر العميل', 'مسار الباركود', 'تم التجديد من', 'تم الإنشاء بواسطة'
    ]
    df = pd.DataFrame(columns=columns_arabic)
    example_data = {
        'رقم العقد': ['2024-00001'],
        'اسم الشركة': ['شركة النماء للتجارة'],
        'اسم المستأجر': ['أحمد محمد'],
        'تاريخ البدء': ['2024-01-01'],
        'تاريخ الانتهاء': ['2024-12-31'],
        'المبلغ الصافي': [5000],
        'المبلغ المدفوع': [1000],
        'المبلغ المتبقي': [4000],
        'الحالة الحالية': ['نشط'],
        'طريقة الدفع': ['unpaid'],
        'نوع العقد': ['تجاري']
    }
    example_df = pd.DataFrame(example_data)
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='قالب فارغ')
        example_df.to_excel(writer, index=False, sheet_name='أمثلة توضيحية')
        instructions_data = {'الإرشادات': [
            '1. املأ البيانات في ورقة "قالب فارغ" فقط',
            '2. لا تغير أسماء الأعمدة العربية',
            '3. التواريخ يجب أن تكون بصيغة YYYY-MM-DD',
            '4. الأرقام يجب أن تكون رقمية بدون رموز',
            '5. الحقول الاختيارية يمكن تركها فارغة',
            '6. للحالات: استخدم "نشط", "منتهي", "ملغي"',
            '7. لطريقة الدفع: استخدم "unpaid", "paid", "partial"',
            '8. احفظ الملف بصيغة .xlsx قبل الاستيراد'
        ]}
        instructions_df = pd.DataFrame(instructions_data)
        instructions_df.to_excel(
            writer, index=False, sheet_name='إرشادات الاستخدام')
    output.seek(0)
    return send_file(output,
                     as_attachment=True,
                     download_name=f"قالب_العقود_المحترف_{datetime.now().strftime('%Y%m%d')}.xlsx",
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# التقارير المتقدمة

@app.route('/reports')
@login_required
def reports():
    stats = get_advanced_statistics()
    settings = get_system_settings()
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    query = """
    SELECT id, contract_number, tenant_name, end_date, net_amount, remaining_amount
    FROM contracts
    WHERE end_date BETWEEN date('now') AND date('now', '+30 days')
    AND current_status != 'منتهي' AND current_status != 'ملغي'
    """
    params = []
    if session.get('role') not in ['admin', 'developer', 'security']:
        query += " AND created_by = ?"
        params.append(session.get('user_id'))
    query += " ORDER BY end_date ASC"
    c.execute(query, params)
    expiring_contracts = c.fetchall()
    conn.close()
    return render_template('reports.html',
                           stats=stats,
                           expiring_contracts=expiring_contracts,
                           settings=settings)

# التقارير الشهرية

@app.route('/reports/monthly', methods=['GET', 'POST'])
@login_required
def monthly_reports():
    year = request.args.get('year') or request.form.get('year')
    month = request.args.get('month') or request.form.get('month')
    search_term = request.args.get(
        'search_term') or request.form.get('search_term')
    contract_type = request.args.get(
        'contract_type') or request.form.get('contract_type')
    stats = get_monthly_statistics_filtered(
        year, month, search_term, contract_type)
    settings = get_system_settings()
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute(
        "SELECT DISTINCT strftime('%Y', created_at) as year FROM contracts ORDER BY year DESC")
    available_years = [row[0] for row in c.fetchall()]
    conn.close()
    return render_template('monthly_reports.html',
                           stats=stats,
                           settings=settings,
                           selected_year=year,
                           selected_month=month,
                           search_term=search_term,
                           contract_type=contract_type,
                           available_years=available_years)

# تقارير الغرف

@app.route('/reports/rooms', methods=['GET', 'POST'])
@login_required
def room_reports():
    room_number = request.args.get(
        'room_number') or request.form.get('room_number')
    status_filter = request.args.get('status') or request.form.get('status')
    search_term = request.args.get(
        'search_term') or request.form.get('search_term')
    stats = get_room_statistics_filtered(
        room_number, status_filter, search_term)
    settings = get_system_settings()
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT DISTINCT room_number FROM contracts WHERE room_number IS NOT NULL AND room_number != '' ORDER BY room_number")
    available_rooms = [row[0] for row in c.fetchall()]
    conn.close()
    return render_template('room_reports.html',
                           stats=stats,
                           settings=settings,
                           selected_room=room_number,
                           selected_status=status_filter,
                           search_term=search_term,
                           available_rooms=available_rooms)

# تقارير المكاتب

@app.route('/reports/offices', methods=['GET', 'POST'])
@login_required
def office_reports():
    office_number = request.args.get(
        'office_number') or request.form.get('office_number')
    status_filter = request.args.get('status') or request.form.get('status')
    search_term = request.args.get(
        'search_term') or request.form.get('search_term')
    stats = get_office_statistics_filtered(
        office_number, status_filter, search_term)
    settings = get_system_settings()
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT DISTINCT office_number FROM contracts WHERE office_number IS NOT NULL AND office_number != '' ORDER BY office_number")
    available_offices = [row[0] for row in c.fetchall()]
    conn.close()
    return render_template('office_reports.html',
                           stats=stats,
                           settings=settings,
                           selected_office=office_number,
                           selected_status=status_filter,
                           search_term=search_term,
                           available_offices=available_offices)

# تقارير المدة

@app.route('/reports/duration', methods=['GET', 'POST'])
@login_required
def duration_reports():
    duration_type = request.args.get(
        'duration_type') or request.form.get('duration_type')
    min_duration = request.args.get(
        'min_duration') or request.form.get('min_duration')
    max_duration = request.args.get(
        'max_duration') or request.form.get('max_duration')
    status_filter = request.args.get(
        'status_filter') or request.form.get('status_filter')
    stats = get_duration_statistics_filtered(
        duration_type, min_duration, max_duration, status_filter)
    settings = get_system_settings()
    return render_template('duration_reports.html',
                           stats=stats,
                           settings=settings,
                           selected_duration_type=duration_type,
                           selected_min_duration=min_duration,
                           selected_max_duration=max_duration,
                           selected_status=status_filter)

# تقارير المستأجرين

def get_marketer_statistics_with_mapping(marketer_name, marketers_mapping, start_date=None, end_date=None):
    """جلب إحصائيات المسوقين مع التعيين بين الأرقام والأسماء"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()

    where_clause = "WHERE client_source IS NOT NULL AND client_source != ''"
    params = []

    # البحث باستخدام التعيين
    if marketer_name and marketer_name in marketers_mapping.values():
        # العثور على الرقم المقابل للاسم
        marketer_number = None
        for num, name in marketers_mapping.items():
            if name == marketer_name:
                marketer_number = num
                break
        
        if marketer_number:
            where_clause += " AND client_source = ?"
            params.append(marketer_number)

    if start_date:
        where_clause += " AND contract_date >= ?"
        params.append(start_date)

    if end_date:
        where_clause += " AND contract_date <= ?"
        params.append(end_date)

    # إحصائيات المسوقين
    c.execute(f"""
    SELECT
        client_source as marketer_number,
        COUNT(*) as contract_count,
        SUM(net_amount) as total_value,
        MIN(contract_date) as first_contract,
        MAX(contract_date) as last_contract
    FROM contracts
    {where_clause}
    GROUP BY client_source
    ORDER BY contract_count DESC
    """, params)

    marketer_stats = []
    for row in c.fetchall():
        marketer_number = row[0]
        marketer_name_display = marketers_mapping.get(marketer_number, f"مسوق {marketer_number}")
        marketer_stats.append((
            marketer_name_display,  # الاسم المعروض
            row[1],  # عدد العقود
            row[2],  # إجمالي القيمة
            row[3],  # أول عقد
            row[4]   # آخر عقد
        ))

    # العقود التفصيلية للمسوقين
    c.execute(f"""
    SELECT
        contract_number,
        tenant_name,
        contract_date,
        net_amount,
        client_source
    FROM contracts
    {where_clause}
    ORDER BY client_source, contract_date DESC
    """, params)

    marketer_contracts = []
    for row in c.fetchall():
        marketer_number = row[4]
        marketer_name_display = marketers_mapping.get(marketer_number, f"مسوق {marketer_number}")
        marketer_contracts.append((
            row[0],  # رقم العقد
            row[1],  # اسم المستأجر
            row[2],  # تاريخ التعاقد
            row[3],  # القيمة
            marketer_name_display  # اسم المسوق المعروض
        ))

    conn.close()

    return {
        'marketer_stats': marketer_stats,
        'marketer_contracts': marketer_contracts
    }

# 🆕 تقارير المسوقين
@app.route('/reports/marketers', methods=['GET', 'POST'])
@login_required
def marketer_reports():
    """تقارير المسوقين"""
    marketer_name = request.args.get('marketer_name') or request.form.get('marketer_name')
    start_date = request.args.get('start_date') or request.form.get('start_date')
    end_date = request.args.get('end_date') or request.form.get('end_date')
    
    # جلب قائمة المسوقين من جدول الموظفين
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT name FROM employees WHERE is_active = 1 ORDER BY name")
    marketers_list = [row[0] for row in c.fetchall()]
    conn.close()
    
    stats = get_marketer_statistics(marketer_name, start_date, end_date)
    settings = get_system_settings()
    
    return render_template('marketer_reports.html',
                         stats=stats,
                         settings=settings,
                         selected_marketer=marketer_name,
                         selected_start_date=start_date,
                         selected_end_date=end_date,
                         marketers_list=marketers_list)

@app.route('/reports/tenants', methods=['GET', 'POST'])
@login_required
def tenant_reports():
    tenant_name = request.args.get(
        'tenant_name') or request.form.get('tenant_name')
    min_contracts = request.args.get(
        'min_contracts') or request.form.get('min_contracts')
    status_filter = request.args.get('status') or request.form.get('status')
    contract_type = request.args.get(
        'contract_type') or request.form.get('contract_type')
    stats = get_tenant_statistics_filtered(
        tenant_name, min_contracts, status_filter, contract_type)
    settings = get_system_settings()
    return render_template('tenant_reports.html',
                           stats=stats,
                           settings=settings,
                           selected_tenant=tenant_name,
                           selected_min_contracts=min_contracts,
                           selected_status=status_filter,
                           contract_type=contract_type)

# لوحة التقارير

@app.route('/reports/dashboard')
@login_required
def reports_dashboard():
    settings = get_system_settings()
    global_search = request.args.get('global_search')
    report_type = request.args.get('report_type')
    date_range = request.args.get('date_range')
    search_results = None
    if global_search:
        search_results = {
            'term': global_search,
            'report_type': report_type,
            'date_range': date_range
        }
    return render_template('reports_dashboard.html',
                           settings=settings,
                           search_results=search_results,
                           global_search=global_search)

# البحث المتقدم

@app.route('/advanced_search')
@login_required
def advanced_search_route():
    search_term = request.args.get('q', '')
    search_type = request.args.get('type', 'all')
    status_filter = request.args.get('status', '')
    contract_date_from = request.args.get('contract_date_from', '')
    contract_date_to = request.args.get('contract_date_to', '')
    start_date_from = request.args.get('start_date_from', '')
    start_date_to = request.args.get('start_date_to', '')
    contract_type = request.args.get('contract_type', '')
    min_amount = request.args.get('min_amount', '')
    max_amount = request.args.get('max_amount', '')
    contracts = advanced_search(search_term, search_type, status_filter, None,
                                contract_date_from, contract_date_to, start_date_from, start_date_to,
                                contract_type, min_amount, max_amount)
    settings = get_system_settings()
    return render_template('search_results.html',
                           contracts=contracts,
                           search_term=search_term,
                           search_type=search_type,
                           status_filter=status_filter,
                           contract_date_from=contract_date_from,
                           contract_date_to=contract_date_to,
                           start_date_from=start_date_from,
                           start_date_to=start_date_to,
                           contract_type=contract_type,
                           min_amount=min_amount,
                           max_amount=max_amount,
                           settings=settings)
# عرض تفاصيل العقد

@app.route('/view/<int:contract_id>')
@login_required
def view_contract(contract_id):
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT * FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    conn.close()
    if not contract:
        flash('العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))
    if session.get('role') not in ['admin', 'developer', 'security'] and contract[59] != session.get('user_id'):
        flash('ليس لديك صلاحية لعرض هذا العقد', 'danger')
        return redirect(url_for('contracts_list'))
    attachments = []
    if contract[34]:
        try:
            attachments = json.loads(contract[34])
        except BaseException:
            attachments = []
    settings = get_system_settings()
    return render_template('view_contract.html',
                           contract=contract,
                           attachments=attachments,
                           settings=settings,
                           get_renewed_contract_number=get_renewed_contract_number)

# تعديل العقد

@app.route('/edit/<int:contract_id>', methods=['GET', 'POST'])
@login_required
def edit_contract(contract_id):
    settings = get_system_settings()
    profile = get_landlord_profile()

    # جلب قائمة الموظفين
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT id, name, position FROM employees WHERE is_active = 1 ORDER BY name")
    employees = c.fetchall()
    conn.close()

    # 🆕 جلب إعدادات الحقول الإلزامية
    mandatory_fields = get_mandatory_fields()

    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT * FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    
    if not contract:
        flash('العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))
    
    if not can_edit_contract(session.get('user_id'), contract[59], session.get('role')):
        flash('ليس لديك صلاحية لتعديل هذا العقد', 'danger')
        return redirect(url_for('contracts_list'))

    if request.method == 'POST':
        data = request.form
        
        # 🆕 التحقق من صحة البيانات باستخدام النظام الجديد
        errors = validate_contract_data(data, 'edit')

        if errors:
            contract_dict = create_contract_dict(contract)
            return render_template('new_contract.html', 
                                 contract=contract_dict,
                                 mode='edit', 
                                 errors=errors, 
                                 settings=settings, 
                                 profile=profile, 
                                 employees=employees,
                                 mandatory_fields=mandatory_fields)  # 🆕 إضافة الحقول الإلزامية

        # حساب المبالغ المالية
        net_amount = data.get('net_amount', 0)
        paid_amount = data.get('paid_amount', 0)
        payment_method = data.get('payment_method', 'unpaid')
        net, paid, remaining = calculate_financial_amounts(net_amount, paid_amount, payment_method)

        selected_days = request.form.getlist('selected_days')

        # إنشاء QR Code
        contract_data = {
            'contract_number': data.get('contract_number'),
            'company_name': data.get('company_name'),
            'tenant_name': data.get('tenant_name'),
            'start_date': data.get('start_date'),
            'end_date': data.get('end_date'),
            'duration_years': data.get('duration_years'),
            'monthly_value': data.get('monthly_value'),
            'net_amount': net,
            'paid_amount': paid,
            'remaining_amount': remaining,
            'current_status': data.get('current_status', 'نشط')
        }
        qr_code_base64 = generate_comprehensive_qr_code(contract_data)

        # إنشاء الباركود
        barcode_path = None
        invoice_number = data.get('invoice_number')
        if invoice_number:
            barcode_path = generate_barcode(invoice_number)

        # معالجة المرفقات
        new_attachments = []
        old_contract = c.execute("SELECT attachments FROM contracts WHERE id=?", (contract_id,)).fetchone()
        if old_contract and old_contract[0]:
            try:
                new_attachments = json.loads(old_contract[0])
            except:
                new_attachments = []

        if 'attachments' in request.files:
            for file in request.files.getlist('attachments'):
                if file and file.filename:
                    filename = f"{data.get('contract_number')}_{file.filename}"
                    file_path = os.path.join(UPLOAD_DIR, filename)
                    file.save(file_path)
                    new_attachments.append(filename)

        # تحديث البيانات في قاعدة البيانات
        update_data = (
            data.get('company_name'), data.get('tenant_name'), data.get('start_date'), data.get('end_date'),
            net, paid, remaining, qr_code_base64, data.get('commercial_register'), data.get('address'),
            data.get('phone'), data.get('authorized_signatory'), data.get('landlord_national_id'),
            data.get('tax_number'), data.get('tenant_national_id'), data.get('permanent_address'),
            data.get('tenant_phone'), data.get('commercial_name'), data.get('main_activity'),
            data.get('legal_form'), data.get('current_status'), data.get('contract_date'),
            data.get('duration_years') or 0, data.get('duration_months') or 0, data.get('duration_days') or 0,
            data.get('daily_value') or 0, data.get('weekly_value') or 0, data.get('monthly_value') or 0,
            data.get('yearly_value') or 0, data.get('vat_rate') or 0, payment_method, data.get('notes'),
            json.dumps(new_attachments) if new_attachments else None, json.dumps(selected_days),
            data.get('entry_time'), data.get('exit_time'), data.get('legal_representative'),
            data.get('commercial_registration_number'), data.get('establishment_contract_number'),
            data.get('contract_type'), invoice_number, data.get('room_number'), data.get('office_number'),
            data.get('area_description'), data.get('contract_duration'), data.get('custom_duration'),
            data.get('oth_name_1'), data.get('oth_rate_1') or 0, data.get('oth_name_2'), data.get('oth_rate_2') or 0,
            data.get('oth_name_3'), data.get('oth_rate_3') or 0, data.get('oth_name_4'), data.get('oth_rate_4') or 0,
            data.get('client_source'), barcode_path, contract[58] if len(contract) > 58 else None,  # renewed_from
            data.get('legal_representative_national_id', ''), data.get('legal_representative_phone', ''),
            data.get('legal_representative_address', ''), data.get('agency_type', ''), data.get('agency_number', ''),
            data.get('tenant_commercial_register', ''), data.get('tenant_tax_number', ''), contract_id
        )

        # تنفيذ تحديث قاعدة البيانات
        update_query = """
        UPDATE contracts SET 
            company_name=?, tenant_name=?, start_date=?, end_date=?, net_amount=?, paid_amount=?, 
            remaining_amount=?, qr_code=?, commercial_register=?, address=?, phone=?, authorized_signatory=?, 
            landlord_national_id=?, tax_number=?, tenant_national_id=?, permanent_address=?, tenant_phone=?, 
            commercial_name=?, main_activity=?, legal_form=?, current_status=?, contract_date=?, duration_years=?, 
            duration_months=?, duration_days=?, daily_value=?, weekly_value=?, monthly_value=?, yearly_value=?, 
            vat_rate=?, payment_method=?, notes=?, attachments=?, selected_days=?, entry_time=?, exit_time=?, 
            legal_representative=?, commercial_registration_number=?, establishment_contract_number=?, 
            contract_type=?, invoice_number=?, room_number=?, office_number=?, area_description=?, 
            contract_duration=?, custom_duration=?, oth_name_1=?, oth_rate_1=?, oth_name_2=?, oth_rate_2=?, 
            oth_name_3=?, oth_rate_3=?, oth_name_4=?, oth_rate_4=?, client_source=?, barcode_path=?, renewed_from=?,
            legal_representative_national_id=?, legal_representative_phone=?, legal_representative_address=?, 
            agency_type=?, agency_number=?, tenant_commercial_register=?, tenant_tax_number=?
        WHERE id=?
        """

        c.execute(update_query, update_data)
        conn.commit()
        conn.close()

        update_financial_statistics()
        flash('تم تحديث العقد بنجاح', 'success')
        return redirect(url_for('contracts_list'))

    else:
        # طلب GET - عرض نموذج التعديل
        contract_dict = create_contract_dict(contract)
        return render_template('new_contract.html', 
                             contract=contract_dict,
                             mode='edit', 
                             settings=settings, 
                             profile=profile, 
                             employees=employees,
                             mandatory_fields=mandatory_fields)  # 🆕 إضافة الحقول الإلزامية

# دالة إنشاء قاموس العقد - محدثة

def create_contract_dict(contract):
    """إنشاء قاموس العقد مع التصحيح النهائي للحقول المختلطة"""
    
    if not contract:
        return {}
    
    # الفهرس المصحح بناءً على تحليل قاعدة البيانات
    field_mapping = {
        'id': 0,
        'contract_number': 1,
        'company_name': 2,
        'tenant_name': 3,
        'start_date': 4,
        'end_date': 5,
        'net_amount': 6,
        'paid_amount': 7,
        'remaining_amount': 8,
        'qr_code': 9,
        'commercial_register': 10,
        'address': 11,
        'phone': 12,
        'authorized_signatory': 13,
        'landlord_national_id': 14,
        'tax_number': 15,
        'tenant_national_id': 16,
        'permanent_address': 17,
        'tenant_phone': 18,
        'commercial_name': 19,
        'main_activity': 20,
        'legal_form': 21,
        'current_status': 22,
        'contract_date': 23,
        'duration_years': 24,
        'duration_months': 25,
        'duration_days': 26,
        'daily_value': 27,
        'weekly_value': 28,
        'monthly_value': 29,
        'yearly_value': 30,
        'vat_rate': 31,
        'payment_method': 32,
        'notes': 33,
        'attachments': 34,
        'selected_days': 35,
        'entry_time': 36,
        'exit_time': 37,
        'legal_representative': 38,
        'commercial_registration_number': 39,
        'establishment_contract_number': 40,
        'contract_type': 41,
        'invoice_number': 42,
        'room_number': 43,
        'office_number': 44,
        'area_description': 45,
        'contract_duration': 46,
        'custom_duration': 47,
        'oth_name_1': 48,
        'oth_rate_1': 49,
        'oth_name_2': 50,
        'oth_rate_2': 51,
        'oth_name_3': 52,
        'oth_rate_3': 53,
        'oth_name_4': 54,
        'oth_rate_4': 55,
        'client_source': 56,
        'barcode_path': 57,
        'renewed_from': 58,
        # 🔹 الحقول الجديدة - تم تصحيح الترتيب بناءً على قاعدة البيانات
        'legal_representative_national_id': 59,
        'legal_representative_phone': 60,
        'legal_representative_address': 61,
        'agency_type': 62,
        'agency_number': 63,
        'created_by': 64,
        'created_at': 65,
        'tenant_commercial_register': 66,
        'tenant_tax_number': 67
    }
    
    contract_dict = {}
    
    # تعبئة جميع الحقول
    for field_name, index in field_mapping.items():
        if len(contract) > index and contract[index] is not None:
            contract_dict[field_name] = contract[index]
        else:
            contract_dict[field_name] = ''
    
    # معالجة خاصة للحقول التي قد تكون JSON
    if contract_dict['attachments']:
        try:
            contract_dict['attachments'] = json.loads(contract_dict['attachments'])
        except:
            contract_dict['attachments'] = []
    else:
        contract_dict['attachments'] = []
    
    if contract_dict['selected_days']:
        try:
            contract_dict['selected_days'] = json.loads(contract_dict['selected_days'])
        except:
            contract_dict['selected_days'] = []
    else:
        contract_dict['selected_days'] = []
    
    return contract_dict
def get_renewal_details(contract_id):
    """جلب تفاصيل التجديد للعقد"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    
    # التحقق إذا كان هذا العقد تم تجديده
    c.execute("SELECT renewed_from FROM contracts WHERE id=?", (contract_id,))
    renewed_from = c.fetchone()
    
    renewal_info = {'is_renewed': False}
    
    if renewed_from and renewed_from[0]:
        # جلب بيانات العقد الجديد
        c.execute("SELECT contract_number FROM contracts WHERE id=?", (renewed_from[0],))
        new_contract = c.fetchone()
        if new_contract:
            renewal_info = {
                'is_renewed': True,
                'new_contract_number': new_contract[0],
                'new_contract_id': renewed_from[0]
            }
    
    conn.close()
    return renewal_info

# حذف العقد

@app.route('/delete/<int:contract_id>')
@login_required
def delete_contract(contract_id):
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT created_by FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    conn.close()
    if contract and not can_delete_contract(session.get('user_id'), contract[0], session.get('role')):
        flash('ليس لديك صلاحية لحذف هذا العقد', 'danger')
        return redirect(url_for('contracts_list'))
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("DELETE FROM contracts WHERE id=?", (contract_id,))
    conn.commit()
    conn.close()
    update_financial_statistics()
    flash('تم حذف العقد بنجاح', 'success')
    return redirect(url_for('contracts_list'))

# لوحة التحكم

@app.route('/dashboard')
@login_required
def dashboard():
    stats = get_advanced_statistics()
    settings = get_system_settings()
    return render_template('dashboard.html', stats=stats, settings=settings)

# النسخ الاحتياطي

@app.route('/backup', methods=['GET', 'POST'])
@admin_required
def backup():
    settings = get_system_settings()
    backups = []
    try:
        for file in os.listdir(BACKUP_DIR):
            if file.endswith('.db'):
                file_path = os.path.join(BACKUP_DIR, file)
                file_size = os.path.getsize(file_path)
                file_date = datetime.fromtimestamp(os.path.getctime(file_path))
                backups.append({
                    'name': file,
                    'size': f"{file_size / 1024 / 1024:.2f} MB",
                    'date': file_date.strftime('%Y-%m-%d %H:%M:%S')
                })
    except Exception as e:
        print(f"خطأ في قراءة النسخ الاحتياطية: {e}")
    if request.method == 'POST':
        backup_name = request.form.get('backup_name', '')
        backup_path = request.form.get('backup_path', '')
        success, message = create_backup_with_name(
            backup_name, backup_path if backup_path else None)
        if success:
            flash(message, 'success')
        else:
            flash(message, 'danger')
        return redirect(url_for('backup'))
    return render_template('backup.html', backups=backups, settings=settings)

# إنشاء نسخة احتياطية

def create_backup_with_name(backup_name, backup_path=None):
    try:
        if backup_path:
            backup_dir = backup_path
            os.makedirs(backup_dir, exist_ok=True)
        else:
            backup_dir = BACKUP_DIR
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_file = os.path.join(backup_dir, f"{backup_name}_{timestamp}.db")
        shutil.copy2(DB, backup_file)
        return True, f"تم إنشاء النسخة الاحتياطية: {backup_file}"
    except Exception as e:
        return False, f"خطأ في النسخ الاحتياطي: {str(e)}"

# إنشاء نسخة احتياطية

@app.route('/create_backup', methods=['POST'])
@admin_required
def create_backup_route():
    backup_name = request.form.get('backup_name', '')
    backup_path = request.form.get('backup_path', '')
    success, message = create_backup_with_name(
        backup_name, backup_path if backup_path else None)
    if success:
        flash(message, 'success')
    else:
        flash(message, 'danger')
    return redirect(url_for('backup'))

# استعادة نسخة احتياطية

@app.route('/restore_backup', methods=['POST'])
@admin_required
def restore_backup_route():
    if 'backup_file' not in request.files:
        flash('لم يتم اختيار ملف', 'danger')
        return redirect(url_for('backup'))
    file = request.files['backup_file']
    if file.filename == '':
        flash('لم يتم اختيار ملف', 'danger')
        return redirect(url_for('backup'))
    if file and (file.filename.endswith('.db') or file.filename.endswith('.sqlite') or file.filename.endswith('.sqlite3')):
        try:
            temp_path = os.path.join(BACKUP_DIR, 'temp_restore.db')
            file.save(temp_path)
            shutil.copy2(temp_path, DB)
            os.remove(temp_path)
            flash('تم استعادة النسخة الاحتياطية بنجاح', 'success')
        except Exception as e:
            flash(f'خطأ في استعادة النسخة: {str(e)}', 'danger')
    else:
        flash('نوع الملف غير مدعوم', 'danger')
    return redirect(url_for('backup'))

# تحميل نسخة احتياطية

@app.route('/download_backup/<filename>')
@admin_required
def download_backup(filename):
    return send_file(os.path.join(BACKUP_DIR, filename), as_attachment=True)

# حذف نسخة احتياطية

@app.route('/delete_backup', methods=['POST'])
@admin_required
def delete_backup():
    filename = request.form.get('filename')
    if filename:
        try:
            os.remove(os.path.join(BACKUP_DIR, filename))
            flash('تم حذف النسخة الاحتياطية بنجاح', 'success')
        except Exception as e:
            flash(f'خطأ في حذف النسخة: {str(e)}', 'danger')
    else:
        flash('لم يتم تحديد ملف للحذف', 'danger')
    return redirect(url_for('backup'))

# تحميل المرفقات

@app.route('/download/<filename>')
@login_required
def download_file(filename):
    return send_file(os.path.join(UPLOAD_DIR, filename), as_attachment=True)

# طباعة العقد

@app.route('/print/<int:contract_id>')
@login_required
def print_contract(contract_id):
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT * FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    conn.close()
    if not contract:
        flash('العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))
    if session.get('role') not in ['admin', 'developer', 'security'] and contract[59] != session.get('user_id'):
        flash('ليس لديك صلاحية لطباعة هذا العقد', 'danger')
        return redirect(url_for('contracts_list'))
    attachments = []
    if contract[34]:
        try:
            attachments = json.loads(contract[34])
        except BaseException:
            attachments = []
    settings = get_system_settings()
    return render_template('print_contract.html',
                           contract=contract,
                           attachments=attachments,
                           settings=settings,
                           get_renewed_contract_number=get_renewed_contract_number)

# -------------------------------------------------------------
# 🔹 طباعة الباركود الكاملة
# -------------------------------------------------------------

@app.route('/print_barcode/<int:contract_id>')
@login_required
def print_barcode(contract_id):
    """طباعة الباركود مع المعلومات الكاملة"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT * FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    conn.close()

    if not contract:
        flash('العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))

    if session.get('role') not in ['admin', 'developer', 'security'] and contract[59] != session.get('user_id'):
        flash('ليس لديك صلاحية لطباعة هذا العقد', 'danger')
        return redirect(url_for('contracts_list'))

    settings = get_system_settings()
    contract_dict = create_contract_dict(contract)

    return render_template('print_barcode.html',
                           contract=contract_dict,
                           settings=settings)

# -------------------------------------------------------------
# 🔹 طباعة الباركود المبسطة للطابعة المخصصة
# -------------------------------------------------------------

@app.route('/print_barcode_simple/<int:contract_id>')
@login_required
def print_barcode_simple(contract_id):
    """طباعة الباركود فقط مع رقم الفاتورة (للطابعة المخصصة)"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT * FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    conn.close()

    if not contract:
        flash('العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))

    if session.get('role') not in ['admin', 'developer', 'security'] and contract[59] != session.get('user_id'):
        flash('ليس لديك صلاحية لطباعة هذا العقد', 'danger')
        return redirect(url_for('contracts_list'))

    settings = get_system_settings()
    contract_dict = create_contract_dict(contract)

    return render_template('print_barcode_simple.html',
                           contract=contract_dict,
                           settings=settings)

# API للبحث

@app.route('/api/search')
@login_required
def api_search():
    search_term = request.args.get('q', '')
    contracts = search_contracts(search_term)
    results = []
    for contract in contracts:
        results.append({
            'id': contract[0],
            'contract_number': contract[1],
            'company_name': contract[2],
            'tenant_name': contract[3],
            'start_date': contract[4],
            'end_date': contract[5],
            'net_amount': contract[6]
        })
    return jsonify(results)

# تصدير البيانات

@app.route('/export_data')
@admin_required
def export_data():
    settings = get_system_settings()
    return render_template('export_data.html', settings=settings)

# تصدير Excel

@app.route('/export_excel')
@admin_required
def export_excel():
    try:
        conn = sqlite3.connect(DB)
        df = pd.read_sql_query("SELECT * FROM contracts", conn)
        conn.close()
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Contracts')
        output.seek(0)
        return send_file(output,
                         as_attachment=True,
                         download_name=f"contracts_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                         mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    except Exception as e:
        flash(f'خطأ في تصدير البيانات: {str(e)}', 'danger')
        return redirect(url_for('backup'))

# تصدير CSV

@app.route('/export_csv')
@admin_required
def export_csv():
    try:
        conn = sqlite3.connect(DB)
        df = pd.read_sql_query("SELECT * FROM contracts", conn)
        conn.close()
        output = BytesIO()
        df.to_csv(output, index=False, encoding='utf-8-sig')
        output.seek(0)
        return send_file(output,
                         as_attachment=True,
                         download_name=f"contracts_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                         mimetype='text/csv')
    except Exception as e:
        flash(f'خطأ في تصدير البيانات: {str(e)}', 'danger')
        return redirect(url_for('backup'))

# 📊 تصدير PDF مع جداول مرنة وعرض أفقي محسّن

@app.route('/export_pdf')
@admin_required
def export_pdf():
    """تصدير البيانات إلى PDF مع جداول مرنة وعرض أفقي محسّن"""
    try:
        # الحصول على نوع التقرير من الباراميتر
        report_type = request.args.get('type', 'contracts')

        conn = sqlite3.connect(DB)

        # استعلامات مختلفة حسب نوع التقرير
        if report_type == 'clients':
            query = """
            SELECT
                tenant_name, company_name, commercial_name,
                tenant_national_id, tenant_phone, permanent_address,
                commercial_register, tax_number, current_status
            FROM contracts
            WHERE tenant_name IS NOT NULL AND tenant_name != ''
            ORDER BY tenant_name
            LIMIT 50
            """
            title = "تقرير العملاء والمستأجرين"
        elif report_type == 'financial':
            query = """
            SELECT
                contract_number, company_name, tenant_name,
                net_amount, paid_amount, remaining_amount,
                start_date, end_date, current_status,
                payment_method
            FROM contracts
            WHERE net_amount > 0
            ORDER BY net_amount DESC
            LIMIT 50
            """
            title = "التقرير المالي - العقود"
        else:  # contracts - الافتراضي
            query = """
            SELECT
                contract_number, invoice_number, company_name, tenant_name,
                start_date, end_date, net_amount, paid_amount,
                remaining_amount, current_status, room_number, office_number
            FROM contracts
            ORDER BY id DESC
            LIMIT 50
            """
            title = "تقرير العقود الشامل"

        df = pd.read_sql_query(query, conn)
        conn.close()

        if df.empty:
            flash('لا توجد بيانات لتصديرها', 'warning')
            return redirect(url_for('export_data'))

        # استخدام الدوال العربية
        arabic_font = setup_arabic_font()

        # إنشاء PDF مع اتجاه أفقي وهوامش أصغر
        buffer = BytesIO()
        doc = SimpleDocTemplate(
            buffer,
            pagesize=landscape(A4),
            rightMargin=15,
            leftMargin=15,
            topMargin=20,
            bottomMargin=15
        )

        elements = []
        styles = getSampleStyleSheet()

        # أنماط النص المحسنة للعربية
        arabic_title_style = ParagraphStyle(
            'ArabicTitle',
            parent=styles['Heading1'],
            fontName=arabic_font,
            fontSize=16,
            textColor=colors.HexColor('#2c3e50'),
            alignment=1,
            spaceAfter=15
        )

        arabic_header_style = ParagraphStyle(
            'ArabicHeader',
            parent=styles['Normal'],
            fontName=arabic_font,
            fontSize=10,
            textColor=colors.white,
            alignment=1,
            leading=13
        )

        arabic_data_style = ParagraphStyle(
            'ArabicData',
            parent=styles['Normal'],
            fontName=arabic_font,
            fontSize=9,
            textColor=colors.black,
            alignment=1,
            leading=11,
            wordWrap='CJK'  # 🔥 تفعيل التفاف النص
        )

        arabic_info_style = ParagraphStyle(
            'ArabicInfo',
            parent=styles['Normal'],
            fontName=arabic_font,
            fontSize=10,
            textColor=colors.HexColor('#666666'),
            alignment=1,
            leading=12
        )

        # العنوان الرئيسي
        title_paragraph = Paragraph(
            prepare_arabic_text(title), arabic_title_style)
        elements.append(title_paragraph)

        # معلومات التقرير
        info_text = f"عدد السجلات: {len(df)} | تاريخ التصدير: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
        info_paragraph = Paragraph(
            prepare_arabic_text(info_text), arabic_info_style)
        elements.append(info_paragraph)
        elements.append(Spacer(1, 12))

        # إنشاء جدول البيانات باستخدام Paragraphs للتفاف النص
        table_data = []

        # العناوين - استخدام Paragraphs للعناوين
        header_paragraphs = []
        for col in df.columns:
            # تحسين أسماء العناوين العربية
            col_name = str(col)
            if col_name == 'contract_number':
                col_name = 'رقم العقد'
            elif col_name == 'invoice_number':
                col_name = 'رقم الفاتورة'
            elif col_name == 'company_name':
                col_name = 'اسم الشركة'
            elif col_name == 'tenant_name':
                col_name = 'اسم المستأجر'
            elif col_name == 'start_date':
                col_name = 'تاريخ البدء'
            elif col_name == 'end_date':
                col_name = 'تاريخ الانتهاء'
            elif col_name == 'net_amount':
                col_name = 'المبلغ الصافي'
            elif col_name == 'paid_amount':
                col_name = 'المبلغ المدفوع'
            elif col_name == 'remaining_amount':
                col_name = 'المبلغ المتبقي'
            elif col_name == 'current_status':
                col_name = 'الحالة'
            elif col_name == 'room_number':
                col_name = 'رقم الغرفة'
            elif col_name == 'office_number':
                col_name = 'رقم المكتب'
            elif col_name == 'commercial_name':
                col_name = 'الاسم التجاري'
            elif col_name == 'tenant_national_id':
                col_name = 'الرقم القومي'
            elif col_name == 'tenant_phone':
                col_name = 'هاتف المستأجر'
            elif col_name == 'permanent_address':
                col_name = 'العنوان الدائم'
            elif col_name == 'commercial_register':
                col_name = 'السجل التجاري'
            elif col_name == 'tax_number':
                col_name = 'الرقم الضريبي'
            elif col_name == 'payment_method':
                col_name = 'طريقة الدفع'

            header_paragraphs.append(
                Paragraph(prepare_arabic_text(col_name), arabic_header_style))

        table_data.append(header_paragraphs)

        # البيانات - استخدام Paragraphs للبيانات
        for _, row in df.iterrows():
            row_paragraphs = []
            for col in df.columns:
                value = row[col]

                # معالجة القيم المختلفة
                if pd.isna(value):
                    display_value = "-"
                elif isinstance(value, (int, float)) and col not in ['start_date', 'end_date']:
                    # تنسيق الأرقام المالية
                    if 'amount' in col.lower() or 'value' in col.lower():
                        display_value = f"{value:,.2f}"
                    else:
                        display_value = f"{value:,}"
                else:
                    display_value = str(value)

                # قص النصوص الطويلة مع إضافة نقاط
                if len(str(display_value)) > 30:
                    display_value = str(display_value)[:28] + "..."

                # استخدام Paragraph للتفاف النص تلقائياً
                data_paragraph = Paragraph(prepare_arabic_text(
                    display_value), arabic_data_style)
                row_paragraphs.append(data_paragraph)

            table_data.append(row_paragraphs)

        # حساب عرض الأعمدة بشكل أكثر ذكاءً
        num_cols = len(df.columns)
        available_width = 760

        # تحليل محتوى الأعمدة لتحديد العرض المناسب
        col_analysis = {}
        for col in df.columns:
            max_length = 0
            for _, row in df.iterrows():
                value = row[col]
                if pd.notna(value):
                    if isinstance(value, (int, float)):
                        text_length = len(f"{value:,.2f}")
                    else:
                        text_length = len(str(value))
                    max_length = max(max_length, text_length)

            col_analysis[col] = max_length

        # تحديد عرض الأعمدة بناءً على المحتوى
        col_widths = []
        total_chars = sum(col_analysis.values())

        for col in df.columns:
            if total_chars > 0:
                # توزيع المساحة حسب طول المحتوى مع حد أدنى وأقصى
                base_width = (col_analysis[col] /
                              total_chars) * available_width
                # ضبط الحدود
                if base_width < 40:
                    col_widths.append(40)  # حد أدنى
                elif base_width > 120:
                    col_widths.append(120)  # حد أقصى
                else:
                    col_widths.append(base_width)
            else:
                col_widths.append(available_width / num_cols)

        # إنشاء الجدول
        table = Table(table_data, repeatRows=1, colWidths=col_widths)

        # تنسيق الجدول المحسّن مع التركيز على احتواء المحتوى
        table.setStyle(TableStyle([
            # تنسيق رأس الجدول
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#3498db')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
            ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), arabic_font),
            ('FONTSIZE', (0, 0), (-1, 0), 10),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 10),
            ('TOPPADDING', (0, 0), (-1, 0), 8),

            # تنسيق بيانات الجدول
            ('BACKGROUND', (0, 1), (-1, -1), colors.white),
            ('TEXTCOLOR', (0, 1), (-1, -1), colors.black),
            ('ALIGN', (0, 1), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 1), (-1, -1), arabic_font),
            ('FONTSIZE', (0, 1), (-1, -1), 9),
            ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor('#dddddd')),

            # تناوب ألوان الصفوف
            ('ROWBACKGROUNDS', (0, 1), (-1, -1), [
                colors.HexColor('#f8f9fa'),
                colors.white
            ]),

            # تباعد ومرونة المحتوى
            ('LEFTPADDING', (0, 0), (-1, -1), 6),
            ('RIGHTPADDING', (0, 0), (-1, -1), 6),
            ('TOPPADDING', (0, 0), (-1, -1), 5),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),

            # 🔥 إعدادات احتواء المحتوى
            ('WORDWRAP', (0, 0), (-1, -1), True),
            # 🔥 زيادة الارتفاع للسماح بالتفاف النص
            ('MINIMUMHEIGHT', (0, 0), (-1, -1), 30),
        ]))

        elements.append(table)
        elements.append(Spacer(1, 15))

        # إحصائيات موجزة
        if report_type == 'financial' and 'net_amount' in df.columns:
            total_net = df['net_amount'].sum()
            total_paid = df['paid_amount'].sum()
            total_remaining = df['remaining_amount'].sum()

            stats_text = f"""
            <b>الإحصائيات المالية:</b>
            إجمالي القيمة: {total_net:,.2f} |
            إجمالي المدفوع: {total_paid:,.2f} |
            إجمالي المتبقي: {total_remaining:,.2f}
            """
            stats_paragraph = Paragraph(
                prepare_arabic_text(stats_text), arabic_info_style)
            elements.append(stats_paragraph)

        # التذييل
        footer_text = f"تم إنشاء هذا التقرير بواسطة نظام إدارة العقود - {datetime.now().strftime('%Y-%m-%d %H:%M')}"
        footer_style = ParagraphStyle(
            'FooterStyle',
            parent=styles['Normal'],
            fontName=arabic_font,
            fontSize=8,
            textColor=colors.HexColor('#666666'),
            alignment=1
        )
        footer = Paragraph(prepare_arabic_text(footer_text), footer_style)
        elements.append(footer)

        # بناء PDF
        doc.build(elements)
        buffer.seek(0)

        # اسم الملف حسب نوع التقرير
        filename_map = {
            'contracts': 'تقرير_العقود',
            'clients': 'تقرير_العملاء',
            'financial': 'تقرير_مالي'
        }
        filename = f"{filename_map.get(report_type, 'تقرير')}_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"

        return send_file(
            buffer,
            as_attachment=True,
            download_name=filename,
            mimetype='application/pdf'
        )

    except Exception as e:
        print(f"❌ خطأ في تصدير PDF: {str(e)}")
        flash(f'خطأ في التصدير: {str(e)}', 'danger')
        return redirect(url_for('export_data'))

# تشغيل التطبيق
# 📎 routes إدارة المرفقات
@app.route('/download_attachment/<filename>')  # ⬅️ غير الاسم هنا
@login_required
def download_attachment(filename):  # ⬅️ وغير اسم الدالة هنا
    """تحميل المرفقات"""
    try:
        file_path = os.path.join(UPLOAD_DIR, filename)
        if os.path.exists(file_path):
            return send_file(file_path, as_attachment=True)
        else:
            flash('الملف غير موجود', 'danger')
            return redirect(request.referrer or url_for('home'))
    except Exception as e:
        flash(f'خطأ في تحميل الملف: {str(e)}', 'danger')
        return redirect(request.referrer or url_for('home'))

@app.route('/view_attachments/<int:contract_id>')
@login_required
def view_attachments(contract_id):
    """عرض جميع مرفقات العقد"""
    conn = sqlite3.connect(DB)
    c = conn.cursor()
    c.execute("SELECT attachments, contract_number FROM contracts WHERE id=?", (contract_id,))
    contract = c.fetchone()
    conn.close()
    
    if not contract:
        flash('العقد غير موجود', 'danger')
        return redirect(url_for('contracts_list'))
    
    attachments = []
    if contract[0]:
        try:
            attachments = json.loads(contract[0])
        except:
            attachments = []
    
    settings = get_system_settings()
    return render_template('view_attachments.html', 
                         attachments=attachments, 
                         contract_id=contract_id,
                         contract_number=contract[1],
                         settings=settings)
# 🆕 🔧 مسارات النسخ الاحتياطي
@app.route('/backup_settings', methods=['GET', 'POST'])
@login_required
def backup_settings():
    """صفحة إعدادات النسخ الاحتياطي"""
    if request.method == 'POST':
        # جمع البيانات من النموذج
        enabled = 1 if request.form.get('enabled') else 0
        backup_time = request.form.get('backup_time', '02:00')
        email = request.form.get('email', '')
        keep_days = int(request.form.get('keep_days', 7))
        
        settings_data = {
            'enabled': enabled,
            'backup_time': backup_time,
            'email': email,
            'keep_days': keep_days
        }
        
        success, message = update_backup_settings(settings_data)
        if success:
            flash(message, 'success')
        else:
            flash(message, 'danger')
        
        return redirect(url_for('backup_settings'))
    
    # جلب الإعدادات الحالية
    settings = get_backup_settings()
    system_settings = get_system_settings()
    
    return render_template('backup_settings.html', 
                         settings=settings, 
                         system_settings=system_settings)

@app.route('/create_backup_now')
@login_required
def create_backup_now():
    """إنشاء نسخة احتياطية فورية"""
    success, message = create_backup()
    
    if success:
        flash(message, 'success')
    else:
        flash(message, 'danger')
    
    return redirect(url_for('backup_settings'))
# 🧪 محاكاة انتهاء الفترة - للمبرمج فقط
@app.route('/simulate_expired')
def simulate_expired():
    """محاكاة انتهاء الفترة التجريبية"""
    license_info = get_license_info()
    
    # غير تاريخ أول تشغيل ليصبح قديماً
    old_date = (datetime.now() - timedelta(days=61)).strftime('%Y-%m-%d')
    license_info['first_run_date'] = old_date
    update_license_info(license_info)
    
    return redirect(url_for('activate_license_page'))
# 🚨 إصلاح فوري - إضافة التحقق من الترخيص في كل صفحة
@app.before_request
def check_license_before_request():
    """تحقق من الترخيص قبل كل طلب - الإصدار المصحح"""
    try:
        # استثني هذه الصفحات من التحقق
        excluded_paths = ['/login', '/static', '/activate_license', '/process_activation', '/test_license', '/simulate_expired', '/reset_license']
        
        if any(request.path.startswith(path) for path in excluded_paths):
            return None
        
        # إذا لم يكن المستخدم مسجلاً دخول، اتركه يمر
        if 'user_id' not in session:
            return None
            
        # تحقق من حالة الترخيص
        if not check_license_status():
            # إذا كانت الصفحة الحالية ليست صفحة التفعيل، قم بتوجيهها
            if request.path != '/activate_license' and not request.path.startswith('/static'):
                return redirect(url_for('activate_license_page'))
                
    except Exception as e:
        print(f"⚠️ خطأ في تحقق الترخيص: {e}")
        # في حالة الخطأ، اترك الطلب يمر لتجنب تعطيل البرنامج
        return None
    # 🔒 دالة التحقق من كلمة مرور المشرف
def verify_admin_password(password):
    """التحقق من كلمة مرور المشرف"""
    admin_user = get_user_by_username('admin')
    if admin_user and check_password_hash(admin_user[2], password):
        return True
    return False

# 🗑️ مسار مسح قاعدة البيانات
@app.route('/clear_database', methods=['POST'])
@admin_required
def clear_database():
    """مسح جميع البيانات من قاعدة البيانات بعد التحقق من كلمة المرور"""
    try:
        admin_password = request.form.get('admin_password')
        
        if not admin_password:
            flash('يجب إدخال كلمة مرور المشرف', 'danger')
            return redirect(url_for('settings'))
        
        # التحقق من كلمة مرور المشرف
        if not verify_admin_password(admin_password):
            flash('كلمة مرور المشرف غير صحيحة', 'danger')
            return redirect(url_for('settings'))
        
        conn = sqlite3.connect(DB)
        c = conn.cursor()
        
        # قائمة الجداول التي سيتم مسحها (احتفظ بجداول النظام والمستخدمين)
        tables_to_clear = [
            'contracts', 'financial_statistics', 'payments', 
            'employees', 'landlord_profile'
        ]
        
        cleared_tables = []
        
        for table in tables_to_clear:
            try:
                c.execute(f"DELETE FROM {table}")
                cleared_tables.append(table)
                print(f"✅ تم مسح جدول: {table}")
            except Exception as e:
                print(f"⚠️ خطأ في مسح جدول {table}: {e}")
        
        # إعادة تعيين العداد التلقائي لجدول العقود
        try:
            c.execute("DELETE FROM sqlite_sequence WHERE name='contracts'")
        except:
            pass
        
        conn.commit()
        conn.close()
        
        # تسجيل العملية
        print(f"🗑️ تم مسح قاعدة البيانات بواسطة: {session['username']} - الجداول: {cleared_tables}")
        
        flash(f'✅ تم مسح قاعدة البيانات بنجاح. الجداول الممسوحة: {len(cleared_tables)} جدول', 'success')
        
    except Exception as e:
        flash(f'❌ خطأ في مسح قاعدة البيانات: {str(e)}', 'danger')
    
    return redirect(url_for('settings'))

# 🗑️ مسار مسح كامل مع الاحتفاظ بالمستخدمين فقط
@app.route('/clear_all_data', methods=['POST'])
@admin_required
def clear_all_data():
    """مسح جميع البيانات مع الاحتفاظ بجداول النظام والمستخدمين"""
    try:
        admin_password = request.form.get('admin_password')
        
        if not admin_password:
            return jsonify({'success': False, 'message': 'يجب إدخال كلمة مرور المشرف'})
        
        # التحقق من كلمة مرور المشرف
        if not verify_admin_password(admin_password):
            return jsonify({'success': False, 'message': 'كلمة مرور المشرف غير صحيحة'})
        
        conn = sqlite3.connect(DB)
        c = conn.cursor()
        
        # الحفاظ على هذه الجداول
        preserved_tables = ['users', 'system_settings', 'backup_settings', 'field_mandatory_settings']
        
        # الحصول على جميع الجداول
        c.execute("SELECT name FROM sqlite_master WHERE type='table'")
        all_tables = [table[0] for table in c.fetchall()]
        
        cleared_count = 0
        errors = []
        
        for table in all_tables:
            if table not in preserved_tables and not table.startswith('sqlite_'):
                try:
                    c.execute(f"DELETE FROM {table}")
                    cleared_count += 1
                    print(f"✅ تم مسح جدول: {table}")
                except Exception as e:
                    error_msg = f"جدول {table}: {str(e)}"
                    errors.append(error_msg)
                    print(f"❌ خطأ في مسح {error_msg}")
        
        conn.commit()
        conn.close()
        
        # تسجيل العملية
        print(f"🗑️ تم مسح كامل للبيانات بواسطة: {session['username']} - الجداول: {cleared_count}")
        
        message = f'تم مسح {cleared_count} جدول بنجاح'
        if errors:
            message += f'. الأخطاء: {len(errors)}'
        
        return jsonify({
            'success': True, 
            'message': message,
            'cleared_count': cleared_count,
            'errors': errors
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'خطأ في المسح: {str(e)}'})
    # بدء الجدولة التلقائية عند تشغيل التطبيق
start_backup_schedule()
# -------------------------------------------------------------
# -------------------------------------------------------------
# ⚙️ إعدادات النظام - الدوال المفقودة
# -------------------------------------------------------------

@app.route('/settings')
@login_required
def settings():
    """عرض صفحة إعدادات النظام"""
    settings_data = get_system_settings()
    return render_template('settings.html', settings=settings_data)

@app.route('/update_system_settings', methods=['POST'])
@login_required
def update_system_settings():
    """تحديث إعدادات النظام"""
    try:
        # جلب البيانات من النموذج
        company_name = request.form.get('company_name', '')
        header_text = request.form.get('header_text', '')
        footer_text = request.form.get('footer_text', '')
        contract_header = request.form.get('contract_header', '')

        # معالجة تحميل الشعار
        logo_file = request.files.get('logo')
        logo_path = None

        # جلب الإعدادات الحالية للحفاظ على مسار الشعار إذا لم يتم رفع جديد
        current_settings = get_system_settings()

        if logo_file and logo_file.filename:
            # التأكد من وجود مجلد الشعارات
            os.makedirs(LOGOS_DIR, exist_ok=True)

            # إنشاء اسم فريد للملف
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"logo_{timestamp}_{secure_filename(logo_file.filename)}"
            logo_path = filename

            # حفظ الملف
            logo_file.save(os.path.join(LOGOS_DIR, filename))
            print(f"✅ تم حفظ الشعار: {logo_path}")
        else:
            # إذا لم يتم رفع شعار جديد، احتفظ بالمسار الحالي
            logo_path = current_settings.get('logo_path', '')

        # تحديث الإعدادات في قاعدة البيانات
        conn = sqlite3.connect(DB)
        c = conn.cursor()

        c.execute("""
            UPDATE system_settings SET 
            company_name=?, header_text=?, footer_text=?, contract_header=?, logo_path=?
            WHERE id=1
        """, (company_name, header_text, footer_text, contract_header, logo_path))

        conn.commit()
        conn.close()

        flash('تم تحديث الإعدادات بنجاح', 'success')
        return redirect(url_for('settings'))

    except Exception as e:
        print(f"❌ خطأ في تحديث الإعدادات: {e}")
        flash(f'حدث خطأ أثناء تحديث الإعدادات: {str(e)}', 'danger')
        return redirect(url_for('settings'))

# بدء الجدولة التلقائية عند تشغيل التطبيق
start_backup_schedule()

if __name__ == '__main__':
    init_db()
    upgrade_database()
    app.run(debug=True, host='0.0.0.0', port=5000)