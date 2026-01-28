"""
Aplikasi Manajemen Stok Barang - Sistem Kumulatif
Stok bersifat kumulatif berdasarkan tanggal
"""

# ==================== IMPORTS ====================
from flask import Flask, request, jsonify, send_file, Blueprint, render_template_string
from flask_cors import CORS
from datetime import datetime, timedelta
import pandas as pd
from io import BytesIO
import os
import json
import sys
from typing import Optional, Dict, List, Any
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import seaborn as sns
from openpyxl.styles import PatternFill, Font, Border, Side, Alignment
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference, LineChart
from openpyxl.chart.label import DataLabelList
import time

# MongoDB
try:
    from pymongo import MongoClient, ASCENDING, DESCENDING
    from pymongo.errors import DuplicateKeyError, ConnectionFailure, OperationFailure, ServerSelectionTimeoutError
    MONGO_AVAILABLE = True
except ImportError:
    print("❌ Error: PyMongo tidak terinstal. Instal dengan: pip install pymongo")
    MONGO_AVAILABLE = False

# ==================== KONFIGURASI ====================
class Config:
    """Konfigurasi aplikasi"""
    MONGO_URI = os.environ.get("MONGO_URI", "mongodb+srv://Lnzmu:LnzmuFey1221$@lnzmumbg.ac0l4sc.mongodb.net/?retryWrites=true&w=majority")
    DATABASE_NAME = "mbg_stok"
    
    SECRET_KEY = os.environ.get("SECRET_KEY", "stock-management-secret-key-2024")
    DEBUG = os.environ.get("DEBUG", "True").lower() == "true"
    
    LOW_STOCK_THRESHOLD = 10
    EMPTY_STOCK_THRESHOLD = 0
    
    # Auto-refresh interval in seconds (for demo purposes)
    AUTO_REFRESH_INTERVAL = 30

# ==================== INISIALISASI APLIKASI ====================
app = Flask(__name__)
app.config.from_object(Config)
CORS(app)

# ==================== KONEKSI MONGODB ====================
class MongoDBConnection:
    def __init__(self):
        self.client = None
        self.db = None
        self.is_connected = False
        
    def connect(self):
        if not MONGO_AVAILABLE:
            print("⚠️  PyMongo tidak tersedia, running in demo mode")
            return False
            
        try:
            print(f"🔗 Mencoba koneksi ke MongoDB...")
            self.client = MongoClient(
                Config.MONGO_URI,
                serverSelectionTimeoutMS=10000,
                connectTimeoutMS=10000,
                socketTimeoutMS=10000
            )
            
            self.client.admin.command('ping')
            self.db = self.client[Config.DATABASE_NAME]
            collections = self.db.list_collection_names()
            print(f"✅ Berhasil terhubung ke MongoDB Database: {Config.DATABASE_NAME}")
            print(f"📊 Collections tersedia: {collections}")
            
            self.is_connected = True
            return True
            
        except ServerSelectionTimeoutError:
            print("❌ Timeout: MongoDB tidak dapat dijangkau")
        except OperationFailure as e:
            print(f"❌ Error autentikasi MongoDB: {e}")
        except Exception as e:
            print(f"❌ Gagal terhubung ke MongoDB: {type(e).__name__}: {e}")
            
        print("⚠️  Berjalan dalam mode demo (tanpa database)")
        return False
    
    def get_db(self):
        return self.db if self.is_connected else None
    
    def close(self):
        if self.client:
            self.client.close()

mongo_conn = MongoDBConnection()
is_connected = mongo_conn.connect()
db = mongo_conn.get_db()

# ==================== HELPER FUNCTIONS ====================
def validate_json(f):
    from functools import wraps
    
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not request.is_json:
            return jsonify({"error": "Content-Type harus application/json"}), 400
        return f(*args, **kwargs)
    return decorated_function

def validate_date_format(date_str):
    try:
        return datetime.strptime(date_str, "%Y-%m-%d").date()
    except ValueError:
        return None

def serialize_doc(doc):
    if doc is None:
        return None
    
    if '_id' in doc:
        try:
            doc['_id'] = str(doc['_id'])
        except:
            pass
    
    for key, value in doc.items():
        if isinstance(value, datetime):
            doc[key] = value.isoformat()
    
    return doc

def serialize_docs(docs):
    if docs is None:
        return []
    return [serialize_doc(doc) for doc in docs]

def parse_decimal(value):
    """Parse string dengan koma atau titik sebagai desimal"""
    if value is None:
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    
    # Ganti koma dengan titik, lalu parse ke float
    value_str = str(value).strip()
    value_str = value_str.replace(',', '.')
    
    # Hapus karakter non-numeric kecuali titik
    cleaned = ''
    has_decimal = False
    for char in value_str:
        if char.isdigit():
            cleaned += char
        elif char == '.' and not has_decimal:
            cleaned += char
            has_decimal = True
        elif char == '-' and len(cleaned) == 0:
            cleaned += char
    
    try:
        return float(cleaned) if cleaned else 0.0
    except ValueError:
        return 0.0

def format_decimal(value, decimal_places=2):
    """Format float ke string dengan koma sebagai pemisah desimal"""
    if value is None:
        return "0"
    
    try:
        value_float = float(value)
        # Format dengan koma sebagai pemisah desimal
        formatted = f"{value_float:,.{decimal_places}f}"
        # Ganti titik ribuan dengan koma, dan koma desimal dengan titik (sesuai format Indonesia)
        parts = formatted.split('.')
        if len(parts) == 2:
            integer_part = parts[0].replace(',', '.')
            return f"{integer_part},{parts[1]}"
        else:
            return formatted.replace(',', '.')
    except:
        return "0"

def validate_stock_input(data):
    errors = []
    
    if 'tanggal' not in data:
        errors.append("Tanggal wajib diisi")
    else:
        date_obj = validate_date_format(data['tanggal'])
        if not date_obj:
            errors.append("Format tanggal tidak valid. Gunakan format YYYY-MM-DD")
        else:
            if date_obj > datetime.now().date():
                errors.append("Tanggal tidak boleh di masa depan")
    
    if 'kode_barang' not in data or not data['kode_barang']:
        errors.append("Kode barang wajib diisi")
    
    for field in ['masuk', 'keluar']:
        if field not in data:
            errors.append(f"{field.capitalize()} wajib diisi")
        else:
            try:
                value = parse_decimal(data[field])
                if value < 0:
                    errors.append(f"{field.capitalize()} tidak boleh negatif")
                data[field] = value
            except (ValueError, TypeError):
                errors.append(f"{field.capitalize()} harus berupa angka (boleh dengan koma)")
    
    if 'tanda_terima' not in data:
        data['tanda_terima'] = "Tidak"
    
    return errors

# ==================== MODEL DATA DENGAN STOK KUMULATIF ====================
class Barang:
    collection_name = "barang"
    
    @staticmethod
    def get_collection():
        if db is not None:
            try:
                return db[Barang.collection_name]
            except Exception as e:
                print(f"⚠️  Error akses collection barang: {e}")
                return None
        return None
    
    @staticmethod
    def init_indexes():
        try:
            collection = Barang.get_collection()
            if collection is not None:
                existing_indexes = list(collection.index_information().keys())
                if "kode_barang_1" not in existing_indexes:
                    collection.create_index("kode_barang", unique=True, name="kode_barang_1")
                if "status_aktif_1" not in existing_indexes:
                    collection.create_index("status_aktif", name="status_aktif_1")
                print("✅ Index barang telah diinisialisasi")
        except Exception as e:
            print(f"⚠️  Gagal membuat index barang: {e}")

class Stok:
    collection_name = "stok"
    
    @staticmethod
    def get_collection():
        if db is not None:
            try:
                return db[Stok.collection_name]
            except Exception as e:
                print(f"⚠️  Error akses collection stok: {e}")
                return None
        return None
    
    @staticmethod
    def init_indexes():
        try:
            collection = Stok.get_collection()
            if collection is not None:
                existing_indexes = list(collection.index_information().keys())
                if "tanggal_1_kode_barang_1" not in existing_indexes:
                    collection.create_index([("tanggal", ASCENDING), ("kode_barang", ASCENDING)], 
                                          unique=True, 
                                          name="tanggal_1_kode_barang_1")
                if "tanggal_1" not in existing_indexes:
                    collection.create_index("tanggal", name="tanggal_1")
                if "kode_barang_1" not in existing_indexes:
                    collection.create_index("kode_barang", name="kode_barang_1")
                print("✅ Index stok telah diinisialisasi")
        except Exception as e:
            print(f"⚠️  Gagal membuat index stok: {e}")
    
    @staticmethod
    def get_stok_sebelumnya(kode_barang, tanggal):
        """Mendapatkan data stok sebelum tanggal tertentu"""
        if db is None:
            return None
        
        collection = Stok.get_collection()
        if collection is None:
            return None
        
        try:
            # Cari stok terakhir sebelum tanggal yang dimaksud
            stok_sebelumnya = collection.find_one(
                {
                    "kode_barang": kode_barang,
                    "tanggal": {"$lt": tanggal}
                },
                sort=[("tanggal", DESCENDING)]
            )
            return stok_sebelumnya
        except Exception as e:
            print(f"⚠️  Error get_stok_sebelumnya: {e}")
            return None
    
    @staticmethod
    def get_stok_saat_ini(kode_barang):
        """Mendapatkan stok saat ini (stok terakhir)"""
        if db is None:
            return 0
        
        collection = Stok.get_collection()
        if collection is None:
            return 0
        
        try:
            # Cari stok terakhir
            stok_terakhir = collection.find_one(
                {"kode_barang": kode_barang},
                sort=[("tanggal", DESCENDING)]
            )
            
            if stok_terakhir:
                return stok_terakhir.get('sisa', 0)
            return 0
        except Exception as e:
            print(f"⚠️  Error get_stok_saat_ini: {e}")
            return 0
    
    @staticmethod
    def update_stok_setelahnya(kode_barang, tanggal):
        """Update semua stok setelah tanggal tertentu"""
        if db is None:
            return
        
        collection = Stok.get_collection()
        if collection is None:
            return
        
        try:
            # Dapatkan semua stok setelah tanggal ini, diurutkan berdasarkan tanggal
            stok_setelahnya = list(collection.find(
                {
                    "kode_barang": kode_barang,
                    "tanggal": {"$gt": tanggal}
                },
                sort=[("tanggal", ASCENDING)]
            ))
            
            # Mulai dari stok pertama setelah tanggal
            stok_saat_ini = None
            for stok in stok_setelahnya:
                if stok_saat_ini is None:
                    # Cari stok tepat sebelum stok ini
                    stok_sebelumnya = collection.find_one(
                        {
                            "kode_barang": kode_barang,
                            "tanggal": {"$lt": stok['tanggal']}
                        },
                        sort=[("tanggal", DESCENDING)]
                    )
                    
                    if stok_sebelumnya:
                        stok_saat_ini = stok_sebelumnya.get('sisa', 0)
                    else:
                        stok_saat_ini = 0
                
                # Hitung stok baru
                sisa_baru = stok_saat_ini + stok.get('masuk', 0) - stok.get('keluar', 0)
                
                # Update stok sisa
                collection.update_one(
                    {"_id": stok['_id']},
                    {"$set": {"sisa": sisa_baru}}
                )
                
                # Update stok saat ini untuk iterasi berikutnya
                stok_saat_ini = sisa_baru
                
        except Exception as e:
            print(f"⚠️  Error update_stok_setelahnya: {e}")

# ==================== FUNGSI LAPORAN DENGAN STOK KUMULATIF ====================
def generate_laporan_harian(tanggal: str) -> List[Dict]:
    """Generate laporan harian dengan stok kumulatif"""
    if db is None:
        return []
    
    stok_col = Stok.get_collection()
    barang_col = Barang.get_collection()
    
    if stok_col is None or barang_col is None:
        return []
    
    try:
        if isinstance(tanggal, str):
            tanggal_obj = datetime.strptime(tanggal, "%Y-%m-%d")
        else:
            tanggal_obj = tanggal
        
        start_date = datetime.combine(tanggal_obj.date(), datetime.min.time())
        end_date = datetime.combine(tanggal_obj.date(), datetime.max.time())
        
        # Dapatkan semua barang aktif
        barang_list = list(barang_col.find({"status_aktif": True}).sort("nama_barang", ASCENDING))
        
        laporan = []
        for barang in barang_list:
            kode_barang = barang['kode_barang']
            
            # Cari semua stok untuk barang ini di tanggal tertentu
            stok_harian = list(stok_col.find({
                "kode_barang": kode_barang,
                "tanggal": {"$gte": start_date, "$lte": end_date}
            }).sort("tanggal", ASCENDING))
            
            # Jika ada multiple entries, sum them
            total_masuk = sum(stok.get('masuk', 0) for stok in stok_harian)
            total_keluar = sum(stok.get('keluar', 0) for stok in stok_harian)
            
            # Get latest tanda terima
            tanda_terima = "Tidak"
            if stok_harian:
                tanda_terima = stok_harian[-1].get('tanda_terima', 'Tidak')
            
            # Hitung stok awal (stok sisa dari hari sebelumnya)
            stok_sebelumnya = Stok.get_stok_sebelumnya(kode_barang, start_date)
            stok_awal = stok_sebelumnya.get('sisa', 0) if stok_sebelumnya else 0
            
            # Hitung stok sisa
            stok_sisa = stok_awal + total_masuk - total_keluar
            
            # Get latest stok data for this date
            latest_stok = stok_harian[-1] if stok_harian else None
            
            item = {
                "kode_barang": kode_barang,
                "nama_barang": barang['nama_barang'],
                "jenis_satuan": barang['jenis_satuan'],
                "tanggal": tanggal_obj.isoformat(),
                "stok_awal": stok_awal,
                "masuk": total_masuk,
                "keluar": total_keluar,
                "sisa": stok_sisa,
                "tanda_terima": tanda_terima,
                "jumlah_input": len(stok_harian)
            }
            
            # Format decimal untuk display
            item['stok_awal_formatted'] = format_decimal(stok_awal, 2)
            item['masuk_formatted'] = format_decimal(total_masuk, 2)
            item['keluar_formatted'] = format_decimal(total_keluar, 2)
            item['sisa_formatted'] = format_decimal(stok_sisa, 2)
            
            # Tandai status stok
            if stok_sisa <= Config.EMPTY_STOCK_THRESHOLD:
                item['status_stok'] = 'KOSONG'
                item['status_warna'] = 'danger'
                item['status_icon'] = 'fa-exclamation-triangle'
            elif stok_sisa <= Config.LOW_STOCK_THRESHOLD:
                item['status_stok'] = 'HAMPIR KOSONG'
                item['status_warna'] = 'warning'
                item['status_icon'] = 'fa-exclamation-circle'
            else:
                item['status_stok'] = 'AMAN'
                item['status_warna'] = 'success'
                item['status_icon'] = 'fa-check-circle'
            
            laporan.append(item)
        
        return laporan
    except Exception as e:
        print(f"⚠️  Error generate laporan harian: {e}")
        return []

def generate_laporan_mingguan(start_date: str, end_date: str) -> List[Dict]:
    """Generate laporan mingguan dengan stok kumulatif"""
    if db is None:
        return []
    
    stok_col = Stok.get_collection()
    barang_col = Barang.get_collection()
    
    if stok_col is None or barang_col is None:
        return []
    
    try:
        if isinstance(start_date, str):
            start_date_obj = datetime.strptime(start_date, "%Y-%m-%d")
        else:
            start_date_obj = start_date
            
        if isinstance(end_date, str):
            end_date_obj = datetime.strptime(end_date, "%Y-%m-%d")
        else:
            end_date_obj = end_date
        
        start_of_day = datetime.combine(start_date_obj.date(), datetime.min.time())
        end_of_day = datetime.combine(end_date_obj.date(), datetime.max.time())
        
        # Dapatkan semua barang aktif
        barang_list = list(barang_col.find({"status_aktif": True}).sort("nama_barang", ASCENDING))
        
        laporan = []
        for barang in barang_list:
            kode_barang = barang['kode_barang']
            
            # Dapatkan semua stok dalam rentang waktu
            stok_data = list(stok_col.find({
                "kode_barang": kode_barang,
                "tanggal": {"$gte": start_of_day, "$lte": end_of_day}
            }).sort([("tanggal", ASCENDING)]))
            
            # Hitung total
            total_masuk = sum(stok.get('masuk', 0) for stok in stok_data)
            total_keluar = sum(stok.get('keluar', 0) for stok in stok_data)
            
            # Buat detail harian
            detail_harian = []
            current_stok = Stok.get_stok_sebelumnya(kode_barang, start_of_day)
            stok_awal = current_stok.get('sisa', 0) if current_stok else 0
            
            # Group by date
            stok_by_date = {}
            for stok in stok_data:
                date_str = stok['tanggal'].strftime("%Y-%m-%d")
                if date_str not in stok_by_date:
                    stok_by_date[date_str] = {
                        'masuk': 0,
                        'keluar': 0,
                        'tanda_terima': 'Tidak'
                    }
                stok_by_date[date_str]['masuk'] += stok.get('masuk', 0)
                stok_by_date[date_str]['keluar'] += stok.get('keluar', 0)
                if stok.get('tanda_terima') == 'Ya':
                    stok_by_date[date_str]['tanda_terima'] = 'Ya'
            
            # Generate daily details
            running_stok = stok_awal
            for single_date in pd.date_range(start_date, end_date):
                date_str = single_date.strftime("%Y-%m-%d")
                day_data = stok_by_date.get(date_str, {'masuk': 0, 'keluar': 0, 'tanda_terima': 'Tidak'})
                
                masuk_hari = day_data['masuk']
                keluar_hari = day_data['keluar']
                running_stok += masuk_hari - keluar_hari
                
                detail_harian.append({
                    'tanggal': date_str,
                    'masuk': masuk_hari,
                    'keluar': keluar_hari,
                    'sisa': running_stok,
                    'tanda_terima': day_data['tanda_terima']
                })
            
            stok_akhir = running_stok
            
            item = {
                "kode_barang": kode_barang,
                "nama_barang": barang['nama_barang'],
                "jenis_satuan": barang['jenis_satuan'],
                "stok_awal": stok_awal,
                "total_masuk": total_masuk,
                "total_keluar": total_keluar,
                "stok_akhir": stok_akhir,
                "detail_harian": detail_harian,
                "jumlah_hari": len(detail_harian)
            }
            
            # Format decimal untuk display
            item['stok_awal_formatted'] = format_decimal(stok_awal, 2)
            item['total_masuk_formatted'] = format_decimal(total_masuk, 2)
            item['total_keluar_formatted'] = format_decimal(total_keluar, 2)
            item['stok_akhir_formatted'] = format_decimal(stok_akhir, 2)
            
            laporan.append(item)
        
        return laporan
    except Exception as e:
        print(f"⚠️  Error generate laporan mingguan: {e}")
        return []

# ==================== EXPORT EXCEL DENGAN DESIGN YANG BAIK ====================
def export_to_excel(laporan, report_type, tanggal=None, start_date=None, end_date=None):
    """Export laporan ke format Excel dengan design yang baik"""
    if not laporan:
        return None
    
    try:
        output = BytesIO()
        
        # Create workbook
        wb = Workbook()
        
        # Define styles
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=11)
        border = Border(left=Side(style='thin'), 
                       right=Side(style='thin'), 
                       top=Side(style='thin'), 
                       bottom=Side(style='thin'))
        center_alignment = Alignment(horizontal='center', vertical='center')
        
        if report_type == 'harian':
            # Sheet 1: Data Lengkap
            ws1 = wb.active
            ws1.title = "Laporan Harian"
            
            # Title
            ws1.merge_cells('A1:I1')
            ws1['A1'] = f"LAPORAN STOK HARIAN - {tanggal}"
            ws1['A1'].font = Font(bold=True, size=14)
            ws1['A1'].alignment = Alignment(horizontal='center')
            
            # Header
            headers = ['Kode Barang', 'Nama Barang', 'Satuan', 'Stok Awal', 'Stok Masuk', 
                      'Stok Keluar', 'Stok Sisa', 'Tanda Terima', 'Status']
            
            for col, header in enumerate(headers, 1):
                cell = ws1.cell(row=3, column=col, value=header)
                cell.fill = header_fill
                cell.font = header_font
                cell.border = border
                cell.alignment = center_alignment
            
            # Data
            row = 4
            total_masuk = 0
            total_keluar = 0
            total_sisa = 0
            barang_kosong = []
            barang_hampir_kosong = []
            
            for item in laporan:
                ws1.cell(row=row, column=1, value=item.get('kode_barang', ''))
                ws1.cell(row=row, column=2, value=item.get('nama_barang', ''))
                ws1.cell(row=row, column=3, value=item.get('jenis_satuan', ''))
                ws1.cell(row=row, column=4, value=item.get('stok_awal', 0))
                ws1.cell(row=row, column=5, value=item.get('masuk', 0))
                ws1.cell(row=row, column=6, value=item.get('keluar', 0))
                ws1.cell(row=row, column=7, value=item.get('sisa', 0))
                ws1.cell(row=row, column=8, value=item.get('tanda_terima', 'Tidak'))
                ws1.cell(row=row, column=9, value=item.get('status_stok', 'AMAN'))
                
                # Apply colors based on status
                status = item.get('status_stok', 'AMAN')
                if status == 'KOSONG':
                    fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
                    barang_kosong.append(item)
                elif status == 'HAMPIR KOSONG':
                    fill = PatternFill(start_color="FFFFCC", end_color="FFFFCC", fill_type="solid")
                    barang_hampir_kosong.append(item)
                else:
                    fill = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
                
                for col in range(1, 10):
                    ws1.cell(row=row, column=col).fill = fill
                    ws1.cell(row=row, column=col).border = border
                
                total_masuk += item.get('masuk', 0)
                total_keluar += item.get('keluar', 0)
                total_sisa += item.get('sisa', 0)
                row += 1
            
            # Totals
            ws1.cell(row=row, column=4, value="TOTAL")
            ws1.cell(row=row, column=4).font = Font(bold=True)
            ws1.cell(row=row, column=5, value=total_masuk)
            ws1.cell(row=row, column=6, value=total_keluar)
            ws1.cell(row=row, column=7, value=total_sisa)
            
            # Auto adjust column widths
            for column in ws1.columns:
                max_length = 0
                column_letter = get_column_letter(column[0].column)
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 30)
                ws1.column_dimensions[column_letter].width = adjusted_width
            
            # Sheet 2: Summary
            ws2 = wb.create_sheet(title="Summary")
            
            # Title
            ws2.merge_cells('A1:D1')
            ws2['A1'] = f"SUMMARY LAPORAN HARIAN - {tanggal}"
            ws2['A1'].font = Font(bold=True, size=14, color="366092")
            ws2['A1'].alignment = Alignment(horizontal='center')
            
            # Statistics
            ws2['A3'] = "STATISTIK"
            ws2['A3'].font = Font(bold=True, size=12)
            
            stats = [
                ("Total Barang", len(laporan)),
                ("Total Stok Masuk", total_masuk),
                ("Total Stok Keluar", total_keluar),
                ("Total Stok Sisa", total_sisa),
                ("Barang Kosong", len(barang_kosong)),
                ("Barang Hampir Kosong", len(barang_hampir_kosong)),
                ("Barang Aman", len(laporan) - len(barang_kosong) - len(barang_hampir_kosong))
            ]
            
            for i, (label, value) in enumerate(stats, start=4):
                ws2.cell(row=i, column=1, value=label)
                ws2.cell(row=i, column=2, value=value)
            
            # Barang Kosong List
            ws2['A15'] = "BARANG KOSONG"
            ws2['A15'].font = Font(bold=True, size=12, color="FF0000")
            row = 16
            for item in barang_kosong:
                ws2.cell(row=row, column=1, value=f"{item['kode_barang']} - {item['nama_barang']}")
                ws2.cell(row=row, column=2, value=item['sisa'])
                ws2.cell(row=row, column=3, value="SEGERA RESTOCK!")
                row += 1
            
            if not barang_kosong:
                ws2.cell(row=16, column=1, value="Tidak ada barang kosong")
            
            # Barang Hampir Kosong List
            ws2['D15'] = "BARANG HAMPIR KOSONG"
            ws2['D15'].font = Font(bold=True, size=12, color="FF9900")
            row = 16
            for item in barang_hampir_kosong:
                ws2.cell(row=row, column=4, value=f"{item['kode_barang']} - {item['nama_barang']}")
                ws2.cell(row=row, column=5, value=item['sisa'])
                ws2.cell(row=row, column=6, value="PERHATIAN!")
                row += 1
            
            if not barang_hampir_kosong:
                ws2.cell(row=16, column=4, value="Tidak ada barang hampir kosong")
            
            # Add Chart
            chart_data = [
                ["Status", "Jumlah"],
                ["Kosong", len(barang_kosong)],
                ["Hampir Kosong", len(barang_hampir_kosong)],
                ["Aman", len(laporan) - len(barang_kosong) - len(barang_hampir_kosong)]
            ]
            
            chart_row = 25
            for r_idx, row_data in enumerate(chart_data):
                for c_idx, cell_data in enumerate(row_data, 1):
                    ws2.cell(row=chart_row + r_idx, column=1, value=cell_data)
            
            # Create pie chart
            pie_chart = BarChart()
            labels = Reference(ws2, min_col=1, min_row=26, max_row=28)
            data = Reference(ws2, min_col=2, min_row=25, max_row=28)
            pie_chart.add_data(data, titles_from_data=True)
            pie_chart.set_categories(labels)
            pie_chart.title = "Distribusi Status Stok"
            pie_chart.style = 10
            ws2.add_chart(pie_chart, "G5")
            
            # Sheet 3: Tanda Terima
            tanda_terima_items = [item for item in laporan if item.get('tanda_terima') == 'Ya']
            if tanda_terima_items:
                ws3 = wb.create_sheet(title="Tanda Terima")
                
                ws3.merge_cells('A1:E1')
                ws3['A1'] = f"DAFTAR TANDA TERIMA - {tanggal}"
                ws3['A1'].font = Font(bold=True, size=14)
                ws3['A1'].alignment = Alignment(horizontal='center')
                
                headers = ['Kode Barang', 'Nama Barang', 'Satuan', 'Jumlah Masuk', 'Keterangan']
                for col, header in enumerate(headers, 1):
                    cell = ws3.cell(row=3, column=col, value=header)
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.border = border
                
                row = 4
                for item in tanda_terima_items:
                    ws3.cell(row=row, column=1, value=item['kode_barang'])
                    ws3.cell(row=row, column=2, value=item['nama_barang'])
                    ws3.cell(row=row, column=3, value=item['jenis_satuan'])
                    ws3.cell(row=row, column=4, value=item['masuk'])
                    ws3.cell(row=row, column=5, value="Sudah Diterima")
                    row += 1
            
        elif report_type == 'mingguan':
            # Main sheet
            ws1 = wb.active
            ws1.title = "Laporan Mingguan"
            
            # Title
            ws1.merge_cells('A1:H1')
            ws1['A1'] = f"LAPORAN MINGGUAN {start_date} s/d {end_date}"
            ws1['A1'].font = Font(bold=True, size=14, color="366092")
            ws1['A1'].alignment = Alignment(horizontal='center')
            
            # Header
            headers = ['Kode Barang', 'Nama Barang', 'Satuan', 'Stok Awal', 
                      'Total Masuk', 'Total Keluar', 'Stok Akhir', 'Status']
            
            for col, header in enumerate(headers, 1):
                cell = ws1.cell(row=3, column=col, value=header)
                cell.fill = header_fill
                cell.font = header_font
                cell.border = border
                cell.alignment = center_alignment
            
            # Data
            row = 4
            barang_kosong = []
            barang_hampir_kosong = []
            
            for item in laporan:
                ws1.cell(row=row, column=1, value=item.get('kode_barang', ''))
                ws1.cell(row=row, column=2, value=item.get('nama_barang', ''))
                ws1.cell(row=row, column=3, value=item.get('jenis_satuan', ''))
                ws1.cell(row=row, column=4, value=item.get('stok_awal', 0))
                ws1.cell(row=row, column=5, value=item.get('total_masuk', 0))
                ws1.cell(row=row, column=6, value=item.get('total_keluar', 0))
                ws1.cell(row=row, column=7, value=item.get('stok_akhir', 0))
                
                # Determine status
                stok_akhir = item.get('stok_akhir', 0)
                if stok_akhir <= Config.EMPTY_STOCK_THRESHOLD:
                    status = 'KOSONG'
                    barang_kosong.append(item)
                    fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
                elif stok_akhir <= Config.LOW_STOCK_THRESHOLD:
                    status = 'HAMPIR KOSONG'
                    barang_hampir_kosong.append(item)
                    fill = PatternFill(start_color="FFFFCC", end_color="FFFFCC", fill_type="solid")
                else:
                    status = 'AMAN'
                    fill = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
                
                ws1.cell(row=row, column=8, value=status)
                
                # Apply fill
                for col in range(1, 9):
                    ws1.cell(row=row, column=col).fill = fill
                    ws1.cell(row=row, column=col).border = border
                
                row += 1
            
            # Auto adjust column widths
            for column in ws1.columns:
                max_length = 0
                column_letter = get_column_letter(column[0].column)
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 30)
                ws1.column_dimensions[column_letter].width = adjusted_width
            
            # Detail sheet
            ws2 = wb.create_sheet(title="Detail Harian")
            
            # Title
            ws2.merge_cells('A1:G1')
            ws2['A1'] = f"DETAIL HARIAN {start_date} s/d {end_date}"
            ws2['A1'].font = Font(bold=True, size=14)
            ws2['A1'].alignment = Alignment(horizontal='center')
            
            row = 3
            for item in laporan:
                # Item header
                ws2.merge_cells(f'A{row}:G{row}')
                ws2.cell(row=row, column=1, value=f"{item['kode_barang']} - {item['nama_barang']} ({item['jenis_satuan']})")
                ws2.cell(row=row, column=1).font = Font(bold=True, size=12, color="366092")
                row += 1
                
                # Sub-header
                sub_headers = ['Tanggal', 'Masuk', 'Keluar', 'Sisa', 'Tanda Terima']
                for col, header in enumerate(sub_headers, 1):
                    cell = ws2.cell(row=row, column=col, value=header)
                    cell.fill = PatternFill(start_color="E0E0E0", end_color="E0E0E0", fill_type="solid")
                    cell.font = Font(bold=True)
                    cell.border = border
                row += 1
                
                # Daily data
                for harian in item.get('detail_harian', []):
                    ws2.cell(row=row, column=1, value=harian['tanggal'])
                    ws2.cell(row=row, column=2, value=harian['masuk'])
                    ws2.cell(row=row, column=3, value=harian['keluar'])
                    ws2.cell(row=row, column=4, value=harian['sisa'])
                    ws2.cell(row=row, column=5, value=harian.get('tanda_terima', 'Tidak'))
                    
                    for col in range(1, 6):
                        ws2.cell(row=row, column=col).border = border
                    
                    row += 1
                
                # Empty row
                row += 1
        
        # Save to BytesIO
        wb.save(output)
        output.seek(0)
        return output
    except Exception as e:
        print(f"⚠️  Error export to excel: {e}")
        return None

# ==================== BLUEPRINT API ====================
api_bp = Blueprint('api', __name__, url_prefix='/api')

# ==================== ROUTES BARANG ====================
@api_bp.route('/barang', methods=['GET'])
def get_barang():
    try:
        if db is None:
            dummy_data = [
                {
                    "_id": "1",
                    "kode_barang": "BRG001",
                    "nama_barang": "Gula Pasir",
                    "jenis_satuan": "kg",
                    "status_aktif": True,
                    "created_at": datetime.now().isoformat(),
                    "updated_at": datetime.now().isoformat()
                },
                {
                    "_id": "2", 
                    "kode_barang": "BRG002",
                    "nama_barang": "Minyak Goreng",
                    "jenis_satuan": "liter",
                    "status_aktif": True,
                    "created_at": datetime.now().isoformat(),
                    "updated_at": datetime.now().isoformat()
                }
            ]
            return jsonify({
                "barang": dummy_data,
                "total": len(dummy_data),
                "mode": "demo"
            })
        
        barang_col = Barang.get_collection()
        if barang_col is None:
            return jsonify({"error": "Koleksi barang tidak tersedia"}), 500
        
        status_filter = request.args.get('status', 'aktif')
        if status_filter == 'all':
            query = {}
        elif status_filter == 'nonaktif':
            query = {"status_aktif": False}
        else:
            query = {"status_aktif": True}
        
        barang_list = list(barang_col.find(query).sort("nama_barang", ASCENDING))
        
        # Get current stock for each item
        for barang in barang_list:
            barang['stok_saat_ini'] = Stok.get_stok_saat_ini(barang['kode_barang'])
            barang['stok_saat_ini_formatted'] = format_decimal(barang['stok_saat_ini'], 2)
        
        return jsonify({
            "barang": serialize_docs(barang_list),
            "total": len(barang_list),
            "mode": "database"
        })
    except Exception as e:
        print(f"❌ Error get_barang: {e}")
        return jsonify({"error": f"Internal server error: {str(e)}"}), 500

@api_bp.route('/barang', methods=['POST'])
@validate_json
def create_barang():
    try:
        data = request.get_json()
        
        required_fields = ['kode_barang', 'nama_barang', 'jenis_satuan']
        for field in required_fields:
            if field not in data or not data[field]:
                return jsonify({"error": f"{field.replace('_', ' ').title()} wajib diisi"}), 400
        
        if db is None:
            print("⚠️  Mode demo: Menyimpan barang ke memory")
            return jsonify({
                "message": "Barang berhasil ditambahkan (demo mode)",
                "barang": {
                    "kode_barang": data['kode_barang'].upper(),
                    "nama_barang": data['nama_barang'],
                    "jenis_satuan": data['jenis_satuan'],
                    "status_aktif": True,
                    "created_at": datetime.utcnow().isoformat(),
                    "updated_at": datetime.utcnow().isoformat()
                },
                "id": "demo_" + data['kode_barang'],
                "mode": "demo"
            }), 201
        
        barang_col = Barang.get_collection()
        if barang_col is None:
            return jsonify({"error": "Koleksi barang tidak tersedia"}), 500
        
        existing = barang_col.find_one({"kode_barang": data['kode_barang']})
        if existing:
            return jsonify({"error": "Kode barang sudah digunakan"}), 400
        
        barang_data = {
            "kode_barang": data['kode_barang'].upper(),
            "nama_barang": data['nama_barang'],
            "jenis_satuan": data['jenis_satuan'],
            "status_aktif": True,
            "created_at": datetime.utcnow(),
            "updated_at": datetime.utcnow()
        }
        
        result = barang_col.insert_one(barang_data)
        
        return jsonify({
            "message": "Barang berhasil ditambahkan",
            "barang": serialize_doc(barang_data),
            "id": str(result.inserted_id),
            "mode": "database"
        }), 201
    except DuplicateKeyError:
        return jsonify({"error": "Kode barang sudah digunakan"}), 400
    except Exception as e:
        print(f"❌ Error create_barang: {e}")
        return jsonify({"error": f"Internal server error: {str(e)}"}), 500

@api_bp.route('/barang/<kode_barang>', methods=['PUT'])
@validate_json
def update_barang(kode_barang):
    try:
        data = request.get_json()
        
        if db is None:
            print("⚠️  Mode demo: Update barang di memory")
            return jsonify({
                "message": "Barang berhasil diupdate (demo mode)",
                "barang": {
                    "kode_barang": kode_barang,
                    "nama_barang": data.get('nama_barang', 'Demo Barang'),
                    "jenis_satuan": data.get('jenis_satuan', 'pcs'),
                    "status_aktif": True,
                    "updated_at": datetime.utcnow().isoformat()
                },
                "mode": "demo"
            })
        
        barang_col = Barang.get_collection()
        if barang_col is None:
            return jsonify({"error": "Koleksi barang tidak tersedia"}), 500
        
        barang = barang_col.find_one({"kode_barang": kode_barang})
        if not barang:
            return jsonify({"error": "Barang tidak ditemukan"}), 404
        
        update_data = {"updated_at": datetime.utcnow()}
        
        if 'nama_barang' in data:
            update_data['nama_barang'] = data['nama_barang']
        
        if 'jenis_satuan' in data:
            update_data['jenis_satuan'] = data['jenis_satuan']
        
        barang_col.update_one(
            {"kode_barang": kode_barang},
            {"$set": update_data}
        )
        
        barang_updated = barang_col.find_one({"kode_barang": kode_barang})
        
        return jsonify({
            "message": "Barang berhasil diupdate",
            "barang": serialize_doc(barang_updated),
            "mode": "database"
        })
    except Exception as e:
        print(f"❌ Error update_barang: {e}")
        return jsonify({"error": f"Internal server error: {str(e)}"}), 500

@api_bp.route('/barang/<kode_barang>', methods=['DELETE'])
def delete_barang(kode_barang):
    try:
        if db is None:
            print("⚠️  Mode demo: Nonaktifkan barang di memory")
            return jsonify({
                "message": "Barang berhasil dinonaktifkan (demo mode)",
                "mode": "demo"
            })
        
        barang_col = Barang.get_collection()
        if barang_col is None:
            return jsonify({"error": "Koleksi barang tidak tersedia"}), 500
        
        barang = barang_col.find_one({"kode_barang": kode_barang})
        if not barang:
            return jsonify({"error": "Barang tidak ditemukan"}), 404
        
        update_data = {
            "status_aktif": False,
            "tanggal_nonaktif": datetime.utcnow(),
            "updated_at": datetime.utcnow()
        }
        
        barang_col.update_one(
            {"kode_barang": kode_barang},
            {"$set": update_data}
        )
        
        return jsonify({
            "message": "Barang berhasil dinonaktifkan",
            "mode": "database"
        })
    except Exception as e:
        print(f"❌ Error delete_barang: {e}")
        return jsonify({"error": f"Internal server error: {str(e)}"}), 500

# ==================== ROUTES STOK KUMULATIF ====================
@api_bp.route('/stok', methods=['POST'])
@validate_json
def input_stok():
    """Input stok dengan sistem kumulatif"""
    try:
        data = request.get_json()
        
        # Validasi input
        errors = validate_stock_input(data)
        if errors:
            return jsonify({"errors": errors}), 400
        
        if db is None:
            print("⚠️  Mode demo: Menyimpan stok ke memory")
            stok_data = {
                "kode_barang": data['kode_barang'],
                "tanggal": data['tanggal'],
                "masuk": data['masuk'],
                "keluar": data['keluar'],
                "sisa": data.get('masuk', 0) - data.get('keluar', 0),
                "tanda_terima": data.get('tanda_terima', 'Tidak'),
                "created_at": datetime.utcnow().isoformat()
            }
            
            return jsonify({
                "message": "Stok berhasil disimpan (demo mode)",
                "stok": stok_data,
                "mode": "demo"
            }), 201
        
        stok_col = Stok.get_collection()
        if stok_col is None:
            return jsonify({"error": "Koleksi stok tidak tersedia"}), 500
        
        # Konversi tanggal
        tanggal = datetime.strptime(data['tanggal'], "%Y-%m-%d")
        
        # Cek apakah barang aktif
        barang_col = Barang.get_collection()
        barang = barang_col.find_one({"kode_barang": data['kode_barang']})
        if not barang or barang.get('status_aktif', True) == False:
            return jsonify({"error": "Barang tidak aktif atau tidak ditemukan"}), 400
        
        # Cek apakah sudah ada data untuk tanggal dan barang ini
        existing = stok_col.find_one({
            "tanggal": tanggal,
            "kode_barang": data['kode_barang']
        })
        
        if existing:
            # Update data yang sudah ada (akumulasi)
            masuk_baru = existing.get('masuk', 0) + data['masuk']
            keluar_baru = existing.get('keluar', 0) + data['keluar']
            
            # Dapatkan stok sebelumnya
            stok_sebelumnya = Stok.get_stok_sebelumnya(data['kode_barang'], tanggal)
            stok_awal = stok_sebelumnya.get('sisa', 0) if stok_sebelumnya else 0
            
            # Hitung stok sisa baru
            sisa_baru = stok_awal + masuk_baru - keluar_baru
            
            # Update data
            update_data = {
                "masuk": masuk_baru,
                "keluar": keluar_baru,
                "sisa": sisa_baru,
                "tanda_terima": data.get('tanda_terima', existing.get('tanda_terima', 'Tidak')),
                "updated_at": datetime.utcnow()
            }
            
            stok_col.update_one(
                {"_id": existing['_id']},
                {"$set": update_data}
            )
            
            # Update stok setelahnya
            Stok.update_stok_setelahnya(data['kode_barang'], tanggal)
            
            message = "Stok berhasil diupdate (akumulasi)"
            
        else:
            # Data baru
            # Dapatkan stok sebelumnya
            stok_sebelumnya = Stok.get_stok_sebelumnya(data['kode_barang'], tanggal)
            stok_awal = stok_sebelumnya.get('sisa', 0) if stok_sebelumnya else 0
            
            # Hitung stok sisa
            sisa = stok_awal + data['masuk'] - data['keluar']
            
            stok_data = {
                "kode_barang": data['kode_barang'],
                "tanggal": tanggal,
                "masuk": data['masuk'],
                "keluar": data['keluar'],
                "sisa": sisa,
                "tanda_terima": data.get('tanda_terima', 'Tidak'),
                "created_at": datetime.utcnow(),
                "updated_at": datetime.utcnow()
            }
            
            # Insert data baru
            stok_col.insert_one(stok_data)
            message = "Stok berhasil disimpan"
        
        # Ambil data terbaru
        stok_terbaru = stok_col.find_one({
            "tanggal": tanggal,
            "kode_barang": data['kode_barang']
        })
        
        return jsonify({
            "message": message,
            "stok": serialize_doc(stok_terbaru),
            "mode": "database"
        }), 201
    except DuplicateKeyError:
        return jsonify({"error": "Data stok untuk tanggal dan barang ini sudah ada"}), 400
    except Exception as e:
        print(f"❌ Error input_stok: {e}")
        return jsonify({"error": f"Internal server error: {str(e)}"}), 500

@api_bp.route('/stok/current/<kode_barang>', methods=['GET'])
def get_current_stok(kode_barang):
    """Get stok saat ini untuk barang tertentu"""
    try:
        if db is None:
            return jsonify({
                "kode_barang": kode_barang,
                "stok_saat_ini": 100,
                "stok_saat_ini_formatted": "100,00",
                "mode": "demo"
            })
        
        stok_saat_ini = Stok.get_stok_saat_ini(kode_barang)
        
        # Get barang info
        barang_col = Barang.get_collection()
        barang = barang_col.find_one({"kode_barang": kode_barang})
        
        response = {
            "kode_barang": kode_barang,
            "stok_saat_ini": stok_saat_ini,
            "stok_saat_ini_formatted": format_decimal(stok_saat_ini, 2),
            "mode": "database"
        }
        
        if barang:
            response["nama_barang"] = barang.get('nama_barang')
            response["satuan"] = barang.get('jenis_satuan')
            response["status"] = "KOSONG" if stok_saat_ini <= Config.EMPTY_STOCK_THRESHOLD else "HAMPIR KOSONG" if stok_saat_ini <= Config.LOW_STOCK_THRESHOLD else "AMAN"
        
        return jsonify(response)
    except Exception as e:
        print(f"❌ Error get_current_stok: {e}")
        return jsonify({"error": f"Internal server error: {str(e)}"}), 500

# ==================== ROUTES LAPORAN ====================
@api_bp.route('/laporan/harian', methods=['GET'])
def laporan_harian():
    try:
        tanggal = request.args.get('tanggal')
        if not tanggal:
            tanggal = datetime.now().strftime("%Y-%m-%d")
        
        if not validate_date_format(tanggal):
            return jsonify({"error": "Format tanggal tidak valid. Gunakan YYYY-MM-DD"}), 400
        
        laporan = generate_laporan_harian(tanggal)
        
        if db is None and not laporan:
            laporan = [
                {
                    "_id": "1",
                    "kode_barang": "BRG001",
                    "nama_barang": "Gula Pasir",
                    "jenis_satuan": "kg",
                    "tanggal": f"{tanggal}T00:00:00",
                    "stok_awal": 50,
                    "masuk": 100,
                    "keluar": 30,
                    "sisa": 120,
                    "tanda_terima": "Ya",
                    "status_stok": "AMAN",
                    "status_warna": "success",
                    "status_icon": "fa-check-circle",
                    "stok_awal_formatted": "50,00",
                    "masuk_formatted": "100,00",
                    "keluar_formatted": "30,00",
                    "sisa_formatted": "120,00"
                },
                {
                    "_id": "2",
                    "kode_barang": "BRG002",
                    "nama_barang": "Minyak Goreng",
                    "jenis_satuan": "liter",
                    "tanggal": f"{tanggal}T00:00:00",
                    "stok_awal": 20,
                    "masuk": 50,
                    "keluar": 45,
                    "sisa": 25,
                    "tanda_terima": "Tidak",
                    "status_stok": "AMAN",
                    "status_warna": "success",
                    "status_icon": "fa-check-circle",
                    "stok_awal_formatted": "20,00",
                    "masuk_formatted": "50,00",
                    "keluar_formatted": "45,00",
                    "sisa_formatted": "25,00"
                }
            ]
        
        total_barang = len(laporan)
        barang_kosong = sum(1 for item in laporan if item.get('status_stok') == 'KOSONG')
        barang_hampir_kosong = sum(1 for item in laporan if item.get('status_stok') == 'HAMPIR KOSONG')
        barang_aman = total_barang - barang_kosong - barang_hampir_kosong
        
        # Data untuk chart
        chart_data = {
            "labels": ["KOSONG", "HAMPIR KOSONG", "AMAN"],
            "datasets": [{
                "data": [barang_kosong, barang_hampir_kosong, barang_aman],
                "backgroundColor": ["#FF6384", "#FFCE56", "#4BC0C0"]
            }]
        }
        
        # List barang kosong dan hampir kosong
        barang_kosong_list = [{
            "kode_barang": item.get('kode_barang'),
            "nama_barang": item.get('nama_barang'),
            "sisa": item.get('sisa', 0),
            "sisa_formatted": item.get('sisa_formatted', '0'),
            "satuan": item.get('jenis_satuan'),
            "status_stok": item.get('status_stok')
        } for item in laporan if item.get('status_stok') == 'KOSONG']
        
        barang_hampir_kosong_list = [{
            "kode_barang": item.get('kode_barang'),
            "nama_barang": item.get('nama_barang'),
            "sisa": item.get('sisa', 0),
            "sisa_formatted": item.get('sisa_formatted', '0'),
            "satuan": item.get('jenis_satuan'),
            "status_stok": item.get('status_stok')
        } for item in laporan if item.get('status_stok') == 'HAMPIR KOSONG']
        
        # List semua barang untuk summary
        semua_barang = [{
            "kode_barang": item.get('kode_barang'),
            "nama_barang": item.get('nama_barang'),
            "sisa": item.get('sisa', 0),
            "sisa_formatted": item.get('sisa_formatted', '0'),
            "satuan": item.get('jenis_satuan'),
            "status_stok": item.get('status_stok'),
            "status_warna": item.get('status_warna'),
            "status_icon": item.get('status_icon')
        } for item in laporan]
        
        return jsonify({
            "tanggal": tanggal,
            "laporan": laporan,
            "semua_barang": semua_barang,
            "total_barang": total_barang,
            "barang_kosong": barang_kosong,
            "barang_hampir_kosong": barang_hampir_kosong,
            "barang_aman": barang_aman,
            "statistik": {
                "total_masuk": sum(item.get('masuk', 0) for item in laporan),
                "total_keluar": sum(item.get('keluar', 0) for item in laporan),
                "total_sisa": sum(item.get('sisa', 0) for item in laporan),
                "total_masuk_formatted": format_decimal(sum(item.get('masuk', 0) for item in laporan), 2),
                "total_keluar_formatted": format_decimal(sum(item.get('keluar', 0) for item in laporan), 2),
                "total_sisa_formatted": format_decimal(sum(item.get('sisa', 0) for item in laporan), 2)
            },
            "chart_data": chart_data,
            "barang_kosong_list": barang_kosong_list,
            "barang_hampir_kosong_list": barang_hampir_kosong_list,
            "mode": "demo" if db is None else "database"
        })
    except Exception as e:
        print(f"❌ Error laporan_harian: {e}")
        return jsonify({"error": f"Internal server error: {str(e)}"}), 500

@api_bp.route('/laporan/mingguan', methods=['GET'])
def laporan_mingguan():
    try:
        start_date = request.args.get('start_date')
        end_date = request.args.get('end_date')
        
        if not start_date or not end_date:
            today = datetime.now()
            start_date = (today - timedelta(days=7)).strftime("%Y-%m-%d")
            end_date = today.strftime("%Y-%m-%d")
        
        if not validate_date_format(start_date) or not validate_date_format(end_date):
            return jsonify({"error": "Format tanggal tidak valid. Gunakan YYYY-MM-DD"}), 400
        
        if datetime.strptime(start_date, "%Y-%m-%d") > datetime.strptime(end_date, "%Y-%m-%d"):
            return jsonify({"error": "Tanggal mulai tidak boleh lebih besar dari tanggal akhir"}), 400
        
        date_diff = (datetime.strptime(end_date, "%Y-%m-%d") - datetime.strptime(start_date, "%Y-%m-%d")).days
        if date_diff > 365:
            return jsonify({"error": "Maksimal range tanggal adalah 365 hari"}), 400
        
        laporan = generate_laporan_mingguan(start_date, end_date)
        
        if db is None and not laporan:
            laporan = [
                {
                    "kode_barang": "BRG001",
                    "nama_barang": "Gula Pasir",
                    "jenis_satuan": "kg",
                    "stok_awal": 100,
                    "total_masuk": 500,
                    "total_keluar": 300,
                    "stok_akhir": 300,
                    "stok_awal_formatted": "100,00",
                    "total_masuk_formatted": "500,00",
                    "total_keluar_formatted": "300,00",
                    "stok_akhir_formatted": "300,00",
                    "jumlah_hari": 7,
                    "detail_harian": [
                        {"tanggal": start_date, "masuk": 100, "keluar": 50, "sisa": 150, "tanda_terima": "Ya"},
                        {"tanggal": (datetime.strptime(start_date, "%Y-%m-%d") + timedelta(days=1)).strftime("%Y-%m-%d"), 
                         "masuk": 0, "keluar": 30, "sisa": 120, "tanda_terima": "Tidak"}
                    ]
                }
            ]
        
        total_barang = len(laporan)
        
        # Hitung barang kosong dan hampir kosong berdasarkan stok_akhir
        barang_kosong = 0
        barang_hampir_kosong = 0
        barang_kosong_list = []
        barang_hampir_kosong_list = []
        
        for item in laporan:
            stok_akhir = item.get('stok_akhir', 0)
            if stok_akhir <= Config.EMPTY_STOCK_THRESHOLD:
                barang_kosong += 1
                barang_kosong_list.append({
                    "kode_barang": item.get('kode_barang'),
                    "nama_barang": item.get('nama_barang'),
                    "stok_akhir": stok_akhir,
                    "stok_akhir_formatted": item.get('stok_akhir_formatted', '0'),
                    "satuan": item.get('jenis_satuan'),
                    "status_stok": "KOSONG"
                })
            elif stok_akhir <= Config.LOW_STOCK_THRESHOLD:
                barang_hampir_kosong += 1
                barang_hampir_kosong_list.append({
                    "kode_barang": item.get('kode_barang'),
                    "nama_barang": item.get('nama_barang'),
                    "stok_akhir": stok_akhir,
                    "stok_akhir_formatted": item.get('stok_akhir_formatted', '0'),
                    "satuan": item.get('jenis_satuan'),
                    "status_stok": "HAMPIR KOSONG"
                })
        
        # List semua barang untuk summary
        semua_barang = [{
            "kode_barang": item.get('kode_barang'),
            "nama_barang": item.get('nama_barang'),
            "stok_akhir": item.get('stok_akhir', 0),
            "stok_akhir_formatted": item.get('stok_akhir_formatted', '0'),
            "satuan": item.get('jenis_satuan'),
            "status_stok": "KOSONG" if item.get('stok_akhir', 0) <= Config.EMPTY_STOCK_THRESHOLD 
                         else "HAMPIR KOSONG" if item.get('stok_akhir', 0) <= Config.LOW_STOCK_THRESHOLD 
                         else "AMAN",
            "status_warna": "danger" if item.get('stok_akhir', 0) <= Config.EMPTY_STOCK_THRESHOLD 
                         else "warning" if item.get('stok_akhir', 0) <= Config.LOW_STOCK_THRESHOLD 
                         else "success",
            "status_icon": "fa-exclamation-triangle" if item.get('stok_akhir', 0) <= Config.EMPTY_STOCK_THRESHOLD 
                         else "fa-exclamation-circle" if item.get('stok_akhir', 0) <= Config.LOW_STOCK_THRESHOLD 
                         else "fa-check-circle"
        } for item in laporan]
        
        total_masuk = sum(item.get('total_masuk', 0) for item in laporan)
        total_keluar = sum(item.get('total_keluar', 0) for item in laporan)
        total_stok_akhir = sum(item.get('stok_akhir', 0) for item in laporan)
        
        return jsonify({
            "periode": {
                "start_date": start_date,
                "end_date": end_date,
                "jumlah_hari": date_diff + 1
            },
            "laporan": laporan,
            "semua_barang": semua_barang,
            "total_barang": total_barang,
            "barang_kosong": barang_kosong,
            "barang_hampir_kosong": barang_hampir_kosong,
            "barang_kosong_list": barang_kosong_list,
            "barang_hampir_kosong_list": barang_hampir_kosong_list,
            "statistik": {
                "total_masuk": total_masuk,
                "total_keluar": total_keluar,
                "total_stok_akhir": total_stok_akhir,
                "total_masuk_formatted": format_decimal(total_masuk, 2),
                "total_keluar_formatted": format_decimal(total_keluar, 2),
                "total_stok_akhir_formatted": format_decimal(total_stok_akhir, 2)
            },
            "mode": "demo" if db is None else "database"
        })
    except Exception as e:
        print(f"❌ Error laporan_mingguan: {e}")
        return jsonify({"error": f"Internal server error: {str(e)}"}), 500

@api_bp.route('/laporan/export', methods=['GET'])
def export_laporan():
    try:
        report_type = request.args.get('type', 'harian')
        
        if report_type == 'harian':
            tanggal = request.args.get('tanggal', datetime.now().strftime("%Y-%m-%d"))
            
            if not validate_date_format(tanggal):
                return jsonify({"error": "Format tanggal tidak valid"}), 400
            
            laporan = generate_laporan_harian(tanggal)
            
            if db is None and not laporan:
                laporan = [
                    {
                        "kode_barang": "BRG001",
                        "nama_barang": "Gula Pasir",
                        "jenis_satuan": "kg",
                        "stok_awal": 50,
                        "masuk": 100,
                        "keluar": 30,
                        "sisa": 120,
                        "tanda_terima": "Ya",
                        "status_stok": "AMAN"
                    }
                ]
            
            if not laporan:
                return jsonify({"error": "Tidak ada data untuk diexport"}), 404
            
            excel_file = export_to_excel(laporan, 'harian', tanggal=tanggal)
            
            if not excel_file:
                return jsonify({"error": "Gagal membuat file Excel"}), 500
            
            filename = f"Laporan_Harian_{tanggal.replace('-', '_')}.xlsx"
            return send_file(
                excel_file,
                mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                as_attachment=True,
                download_name=filename
            )
            
        elif report_type == 'mingguan':
            start_date = request.args.get('start_date')
            end_date = request.args.get('end_date')
            
            if not start_date or not end_date:
                today = datetime.now()
                start_date = (today - timedelta(days=7)).strftime("%Y-%m-%d")
                end_date = today.strftime("%Y-%m-%d")
            
            if not validate_date_format(start_date) or not validate_date_format(end_date):
                return jsonify({"error": "Format tanggal tidak valid"}), 400
            
            laporan = generate_laporan_mingguan(start_date, end_date)
            
            if db is None and not laporan:
                laporan = [
                    {
                        "kode_barang": "BRG001",
                        "nama_barang": "Gula Pasir",
                        "jenis_satuan": "kg",
                        "stok_awal": 100,
                        "total_masuk": 500,
                        "total_keluar": 300,
                        "stok_akhir": 300,
                        "detail_harian": []
                    }
                ]
            
            if not laporan:
                return jsonify({"error": "Tidak ada data untuk diexport"}), 404
            
            excel_file = export_to_excel(laporan, 'mingguan', start_date=start_date, end_date=end_date)
            
            if not excel_file:
                return jsonify({"error": "Gagal membuat file Excel"}), 500
            
            filename = f"Laporan_Mingguan_{start_date.replace('-', '_')}_to_{end_date.replace('-', '_')}.xlsx"
            return send_file(
                excel_file,
                mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                as_attachment=True,
                download_name=filename
            )
        else:
            return jsonify({"error": "Tipe laporan tidak valid. Pilih 'harian' atau 'mingguan'"}), 400
            
    except Exception as e:
        print(f"❌ Error export_laporan: {e}")
        return jsonify({"error": f"Internal server error: {str(e)}"}), 500

# ==================== FRONTEND MODERN ====================
HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="id" class="dark">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>📦 StockMaster MBG | Manajemen Stok Digital</title>
    <script src="https://cdn.tailwindcss.com"></script>
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
    <style>
        * {
            font-family: 'Inter', sans-serif;
        }
        body {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
        }
        .glass-card {
            background: rgba(255, 255, 255, 0.1);
            backdrop-filter: blur(10px);
            border: 1px solid rgba(255, 255, 255, 0.2);
        }
        .stat-card {
            transition: all 0.3s ease;
            border-left: 4px solid;
        }
        .stat-card:hover {
            transform: translateY(-5px);
            box-shadow: 0 10px 25px rgba(0, 0, 0, 0.1);
        }
        .alert-card {
            animation: pulse 2s infinite;
        }
        @keyframes pulse {
            0% { box-shadow: 0 0 0 0 rgba(239, 68, 68, 0.7); }
            70% { box-shadow: 0 0 0 10px rgba(239, 68, 68, 0); }
            100% { box-shadow: 0 0 0 0 rgba(239, 68, 68, 0); }
        }
        .slide-up {
            animation: slideUp 0.3s ease-out;
        }
        @keyframes slideUp {
            from { transform: translateY(20px); opacity: 0; }
            to { transform: translateY(0); opacity: 1; }
        }
        .status-badge {
            padding: 4px 12px;
            border-radius: 20px;
            font-size: 0.75rem;
            font-weight: 600;
            display: inline-flex;
            align-items: center;
            gap: 4px;
        }
        .table-row-hover:hover {
            background-color: rgba(59, 130, 246, 0.05);
        }
        .nav-link {
            position: relative;
            padding: 10px 16px;
            border-radius: 8px;
            transition: all 0.3s ease;
        }
        .nav-link:hover {
            background: rgba(255, 255, 255, 0.1);
        }
        .nav-link.active {
            background: rgba(255, 255, 255, 0.2);
        }
        .nav-link.active::after {
            content: '';
            position: absolute;
            bottom: 0;
            left: 16px;
            right: 16px;
            height: 2px;
            background: white;
            border-radius: 2px;
        }
        .refresh-indicator {
            animation: spin 1s linear infinite;
        }
        @keyframes spin {
            from { transform: rotate(0deg); }
            to { transform: rotate(360deg); }
        }
        .input-with-comma::-webkit-inner-spin-button,
        .input-with-comma::-webkit-outer-spin-button {
            -webkit-appearance: none;
            margin: 0;
        }
        .input-with-comma {
            -moz-appearance: textfield;
        }
    </style>
</head>
<body class="text-gray-800">
    <!-- Navigation -->
    <nav class="bg-white/90 backdrop-blur-sm shadow-lg sticky top-0 z-50">
        <div class="container mx-auto px-4">
            <div class="flex flex-col md:flex-row justify-between items-center py-3">
                <div class="flex items-center space-x-3 mb-4 md:mb-0">
                    <div class="bg-gradient-to-r from-blue-600 to-purple-600 p-2 rounded-xl">
                        <i class="fas fa-boxes text-2xl text-white"></i>
                    </div>
                    <div>
                        <h1 class="text-2xl font-bold bg-gradient-to-r from-blue-600 to-purple-600 bg-clip-text text-transparent">
                            StockMaster MBG
                        </h1>
                        <p class="text-xs text-gray-500">Sistem Manajemen Stok Digital</p>
                    </div>
                </div>
                <div class="flex flex-wrap justify-center gap-2">
                    <a href="#dashboard" class="nav-link" onclick="setActive(this)">
                        <i class="fas fa-dashboard mr-2"></i>Dashboard
                    </a>
                    <a href="#barang" class="nav-link" onclick="setActive(this)">
                        <i class="fas fa-box mr-2"></i>Barang
                    </a>
                    <a href="#stok" class="nav-link" onclick="setActive(this)">
                        <i class="fas fa-exchange-alt mr-2"></i>Transaksi
                    </a>
                    <a href="#laporan" class="nav-link" onclick="setActive(this)">
                        <i class="fas fa-chart-bar mr-2"></i>Laporan
                    </a>
                </div>
                <div class="mt-4 md:mt-0">
                    <div class="flex items-center space-x-4">
                        <div class="text-sm">
                            <span class="px-3 py-1 rounded-full ${'bg-green-100 text-green-800' if db_status == 'connected' else 'bg-yellow-100 text-yellow-800'}">
                                <i class="fas fa-database mr-1"></i>
                            <span class="ml-2 px-3 py-1 rounded-full bg-blue-100 text-blue-800">
                                <i class="fas fa-sync-alt mr-1"></i>
                                <span id="refresh-timer">Auto-refresh: 30s</span>
                            </span>
                        </div>
                        <div class="relative group">
                            <button class="w-10 h-10 rounded-full bg-gradient-to-r from-blue-500 to-purple-500 flex items-center justify-center text-white">
                                <i class="fas fa-user"></i>
                            </button>
                            <div class="absolute right-0 mt-2 w-48 bg-white rounded-lg shadow-xl py-2 z-50 hidden group-hover:block">
                                <a href="#" class="block px-4 py-2 text-gray-700 hover:bg-gray-100">
                                    <i class="fas fa-user-circle mr-2"></i>Profil
                                </a>
                                <a href="#" class="block px-4 py-2 text-gray-700 hover:bg-gray-100">
                                    <i class="fas fa-cog mr-2"></i>Pengaturan
                                </a>
                                <a href="#" class="block px-4 py-2 text-gray-700 hover:bg-gray-100">
                                    <i class="fas fa-sign-out-alt mr-2"></i>Keluar
                                </a>
                            </div>
                        </div>
                    </div>
                </div>
            </div>
        </div>
    </nav>

    <!-- Main Content -->
    <main class="container mx-auto px-4 py-8">
        <!-- Dashboard Section -->
        <section id="dashboard" class="mb-12 slide-up">
            <div class="mb-8">
                <div class="flex justify-between items-center">
                    <div>
                        <h2 class="text-3xl font-bold text-white mb-2">📊 Dashboard StockMaster</h2>
                        <p class="text-white/80">Monitor dan kelola stok barang dengan sistem kumulatif yang akurat</p>
                    </div>
                    <div class="flex items-center space-x-2">
                        <button onclick="manualRefresh()" class="px-4 py-2 bg-white/20 text-white rounded-lg hover:bg-white/30 transition">
                            <i class="fas fa-sync-alt mr-2"></i>Refresh
                        </button>
                        <button onclick="toggleAutoRefresh()" id="auto-refresh-btn" class="px-4 py-2 bg-green-600 text-white rounded-lg hover:bg-green-700 transition">
                            <i class="fas fa-play mr-2"></i>Auto: ON
                        </button>
                    </div>
                </div>
            </div>
            
            <!-- Stats Cards -->
            <div class="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-6 mb-8">
                <div class="stat-card bg-white rounded-xl p-6 border-l-4 border-blue-500">
                    <div class="flex items-center justify-between">
                        <div>
                            <p class="text-gray-500 text-sm mb-1">Total Barang</p>
                            <h3 class="text-3xl font-bold text-gray-800" id="total-barang">0</h3>
                        </div>
                        <div class="bg-blue-50 p-3 rounded-lg">
                            <i class="fas fa-boxes text-2xl text-blue-600"></i>
                        </div>
                    </div>
                    <p class="text-xs text-gray-500 mt-2"><i class="fas fa-arrow-up text-green-500 mr-1"></i> Semua barang aktif</p>
                </div>
                
                <div class="stat-card bg-white rounded-xl p-6 border-l-4 border-red-500" id="kosong-card">
                    <div class="flex items-center justify-between">
                        <div>
                            <p class="text-gray-500 text-sm mb-1">Stok Habis</p>
                            <h3 class="text-3xl font-bold text-red-600" id="stok-kosong">0</h3>
                        </div>
                        <div class="bg-red-50 p-3 rounded-lg">
                            <i class="fas fa-exclamation-triangle text-2xl text-red-600"></i>
                        </div>
                    </div>
                    <p class="text-xs text-gray-500 mt-2"><i class="fas fa-exclamation-circle text-red-500 mr-1"></i> Perlu restock segera!</p>
                </div>
                
                <div class="stat-card bg-white rounded-xl p-6 border-l-4 border-yellow-500">
                    <div class="flex items-center justify-between">
                        <div>
                            <p class="text-gray-500 text-sm mb-1">Hampir Habis</p>
                            <h3 class="text-3xl font-bold text-yellow-600" id="hampir-kosong">0</h3>
                        </div>
                        <div class="bg-yellow-50 p-3 rounded-lg">
                            <i class="fas fa-exclamation-circle text-2xl text-yellow-600"></i>
                        </div>
                    </div>
                    <p class="text-xs text-gray-500 mt-2"><i class="fas fa-info-circle text-yellow-500 mr-1"></i> Perlu diperhatikan</p>
                </div>
                
                <div class="stat-card bg-white rounded-xl p-6 border-l-4 border-green-500">
                    <div class="flex items-center justify-between">
                        <div>
                            <p class="text-gray-500 text-sm mb-1">Stok Aman</p>
                            <h3 class="text-3xl font-bold text-green-600" id="stok-aman">0</h3>
                        </div>
                        <div class="bg-green-50 p-3 rounded-lg">
                            <i class="fas fa-check-circle text-2xl text-green-600"></i>
                        </div>
                    </div>
                    <p class="text-xs text-gray-500 mt-2"><i class="fas fa-check text-green-500 mr-1"></i> Dalam batas aman</p>
                </div>
            </div>
            
            <!-- Quick Actions -->
            <div class="grid grid-cols-1 md:grid-cols-3 gap-6 mb-8">
                <button onclick="showTambahBarang()" class="bg-gradient-to-r from-blue-500 to-blue-600 text-white rounded-xl p-6 flex items-center justify-between hover:shadow-lg transition-all duration-300">
                    <div class="text-left">
                        <h3 class="font-bold text-lg">Tambah Barang</h3>
                        <p class="text-sm opacity-90">Tambah item baru ke sistem</p>
                    </div>
                    <div class="bg-white/20 p-3 rounded-lg">
                        <i class="fas fa-plus text-xl"></i>
                    </div>
                </button>
                
                <button onclick="showInputStok()" class="bg-gradient-to-r from-green-500 to-green-600 text-white rounded-xl p-6 flex items-center justify-between hover:shadow-lg transition-all duration-300">
                    <div class="text-left">
                        <h3 class="font-bold text-lg">Input Transaksi</h3>
                        <p class="text-sm opacity-90">Catat stok masuk/keluar</p>
                    </div>
                    <div class="bg-white/20 p-3 rounded-lg">
                        <i class="fas fa-exchange-alt text-xl"></i>
                    </div>
                </button>
                
                <button onclick="exportLaporanHarian()" class="bg-gradient-to-r from-purple-500 to-purple-600 text-white rounded-xl p-6 flex items-center justify-between hover:shadow-lg transition-all duration-300">
                    <div class="text-left">
                        <h3 class="font-bold text-lg">Export Excel</h3>
                        <p class="text-sm opacity-90">Download laporan lengkap</p>
                    </div>
                    <div class="bg-white/20 p-3 rounded-lg">
                        <i class="fas fa-file-excel text-xl"></i>
                    </div>
                </button>
            </div>
            
            <!-- Alert Section -->
            <div id="alert-section" class="mb-8">
                <!-- Alerts will be dynamically inserted here -->
            </div>
            
            <!-- Stock Chart -->
            <div class="bg-white rounded-xl p-6 shadow-lg mb-8">
                <div class="flex justify-between items-center mb-6">
                    <h3 class="text-xl font-bold">📈 Grafik Status Stok</h3>
                    <div class="flex space-x-2">
                        <button onclick="updateChart('harian')" class="px-3 py-1 bg-blue-100 text-blue-600 rounded-lg text-sm">Harian</button>
                        <button onclick="updateChart('mingguan')" class="px-3 py-1 bg-gray-100 text-gray-600 rounded-lg text-sm">Mingguan</button>
                    </div>
                </div>
                <div class="h-64">
                    <canvas id="stockChart"></canvas>
                </div>
            </div>
        </section>
        
        <!-- Barang Section -->
        <section id="barang" class="mb-12 slide-up" style="display: none;">
            <div class="flex flex-col md:flex-row justify-between items-start md:items-center mb-6">
                <div>
                    <h2 class="text-2xl font-bold text-white">📦 Manajemen Barang</h2>
                    <p class="text-white/80">Kelola daftar barang dan stok yang tersedia</p>
                </div>
                <button onclick="showTambahBarang()" class="mt-4 md:mt-0 bg-gradient-to-r from-blue-500 to-blue-600 text-white px-6 py-3 rounded-xl hover:shadow-lg transition-all duration-300 flex items-center">
                    <i class="fas fa-plus mr-2"></i> Tambah Barang Baru
                </button>
            </div>
            
            <div class="bg-white rounded-xl shadow-lg overflow-hidden">
                <div class="p-6 border-b">
                    <div class="flex flex-col md:flex-row justify-between items-start md:items-center gap-4">
                        <div class="flex space-x-2">
                            <button onclick="loadBarang('aktif')" class="px-4 py-2 bg-blue-600 text-white rounded-lg">Aktif</button>
                            <button onclick="loadBarang('nonaktif')" class="px-4 py-2 bg-gray-200 text-gray-700 rounded-lg hover:bg-gray-300">Nonaktif</button>
                            <button onclick="loadBarang('all')" class="px-4 py-2 bg-gray-200 text-gray-700 rounded-lg hover:bg-gray-300">Semua</button>
                        </div>
                        <div class="relative">
                            <input type="text" id="search-barang" placeholder="Cari barang..." 
                                   class="pl-10 pr-4 py-2 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent"
                                   onkeyup="searchBarang()">
                            <i class="fas fa-search absolute left-3 top-3 text-gray-400"></i>
                        </div>
                    </div>
                </div>
                
                <div class="overflow-x-auto">
                    <table class="w-full">
                        <thead class="bg-gray-50">
                            <tr>
                                <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Kode</th>
                                <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Nama Barang</th>
                                <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Satuan</th>
                                <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Stok Saat Ini</th>
                                <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Status</th>
                                <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Aksi</th>
                            </tr>
                        </thead>
                        <tbody id="barang-list" class="divide-y divide-gray-200">
                            <!-- Data will be loaded here -->
                        </tbody>
                    </table>
                </div>
                
                <div class="p-4 border-t">
                    <div class="flex justify-between items-center">
                        <div class="text-sm text-gray-500">
                            Menampilkan <span id="barang-count">0</span> barang
                        </div>
                        <div class="flex space-x-2">
                            <button onclick="prevPage()" class="px-3 py-1 border border-gray-300 rounded-lg">
                                <i class="fas fa-chevron-left"></i>
                            </button>
                            <span class="px-3 py-1">Halaman <span id="current-page">1</span></span>
                            <button onclick="nextPage()" class="px-3 py-1 border border-gray-300 rounded-lg">
                                <i class="fas fa-chevron-right"></i>
                            </button>
                        </div>
                    </div>
                </div>
            </div>
        </section>
        
        <!-- Stok Section -->
        <section id="stok" class="mb-12 slide-up" style="display: none;">
            <div class="mb-6">
                <h2 class="text-2xl font-bold text-white">💼 Input Transaksi Stok</h2>
                <p class="text-white/80">Catat semua transaksi stok masuk dan keluar</p>
            </div>
            
            <div class="grid grid-cols-1 lg:grid-cols-3 gap-6">
                <!-- Input Form -->
                <div class="lg:col-span-2">
                    <div class="bg-white rounded-xl shadow-lg p-6">
                        <h3 class="text-xl font-bold mb-4">Form Input Transaksi</h3>
                        <form id="form-stok" onsubmit="inputStok(event)">
                            <div class="grid grid-cols-1 md:grid-cols-2 gap-4 mb-4">
                                <div>
                                    <label class="block text-gray-700 mb-2">Tanggal *</label>
                                    <input type="date" id="stok-tanggal" value="${today}" 
                                           class="w-full px-4 py-3 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent"
                                           max="${today}" required>
                                </div>
                                <div>
                                    <label class="block text-gray-700 mb-2">Barang *</label>
                                    <select id="stok-barang" 
                                           class="w-full px-4 py-3 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent"
                                           required onchange="updateStokInfo()">
                                        <option value="">Pilih Barang</option>
                                    </select>
                                </div>
                                <div>
                                    <label class="block text-gray-700 mb-2">Stok Masuk *</label>
                                    <div class="relative">
                                        <input type="text" id="stok-masuk" 
                                               class="w-full px-4 py-3 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent input-with-comma"
                                               placeholder="0,00"
                                               pattern="[0-9]+([,][0-9]+)?"
                                               title="Gunakan koma untuk desimal (contoh: 1,5)"
                                               required oninput="updateStokInfo()">
                                        <div class="absolute right-3 top-3 text-gray-400">
                                            <i class="fas fa-info-circle" title="Gunakan koma untuk desimal, contoh: 1,5 untuk satu setengah"></i>
                                        </div>
                                    </div>
                                    <p class="text-xs text-gray-500 mt-1">Gunakan koma untuk desimal, contoh: 1,5</p>
                                </div>
                                <div>
                                    <label class="block text-gray-700 mb-2">Stok Keluar *</label>
                                    <div class="relative">
                                        <input type="text" id="stok-keluar" 
                                               class="w-full px-4 py-3 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-transparent input-with-comma"
                                               placeholder="0,00"
                                               pattern="[0-9]+([,][0-9]+)?"
                                               title="Gunakan koma untuk desimal (contoh: 1,5)"
                                               required oninput="updateStokInfo()">
                                        <div class="absolute right-3 top-3 text-gray-400">
                                            <i class="fas fa-info-circle" title="Gunakan koma untuk desimal, contoh: 1,5 untuk satu setengah"></i>
                                        </div>
                                    </div>
                                    <p class="text-xs text-gray-500 mt-1">Gunakan koma untuk desimal, contoh: 1,5</p>
                                </div>
                            </div>
                            
                            <div class="mb-6">
                                <label class="block text-gray-700 mb-2">Tanda Terima</label>
                                <div class="flex space-x-4">
                                    <label class="flex items-center">
                                        <input type="radio" name="tanda-terima" value="Ya" class="mr-2">
                                        <span>Ya</span>
                                    </label>
                                    <label class="flex items-center">
                                        <input type="radio" name="tanda-terima" value="Tidak" class="mr-2" checked>
                                        <span>Tidak</span>
                                    </label>
                                </div>
                            </div>
                            
                            <div class="bg-blue-50 p-4 rounded-lg mb-6">
                                <h4 class="font-bold text-blue-800 mb-2">Informasi Stok:</h4>
                                <div class="grid grid-cols-2 gap-4">
                                    <div>
                                        <p class="text-sm text-blue-600">Stok Sebelumnya:</p>
                                        <p id="stok-sebelumnya" class="text-xl font-bold text-blue-800">0,00</p>
                                    </div>
                                    <div>
                                        <p class="text-sm text-green-600">Stok Setelah Input:</p>
                                        <p id="stok-setelah" class="text-xl font-bold text-green-800">0,00</p>
                                    </div>
                                </div>
                            </div>
                            
                            <button type="submit" class="w-full bg-gradient-to-r from-green-500 to-green-600 text-white py-3 rounded-lg hover:shadow-lg transition-all duration-300">
                                <i class="fas fa-save mr-2"></i> Simpan Transaksi
                            </button>
                            <p class="text-xs text-gray-500 mt-2 text-center">
                                <i class="fas fa-info-circle mr-1"></i>
                                Input ganda di tanggal yang sama akan diakumulasi secara otomatis
                            </p>
                        </form>
                    </div>
                </div>
                
                <!-- Stock Info -->
                <div class="bg-white rounded-xl shadow-lg p-6">
                    <h3 class="text-xl font-bold mb-4">Info Stok Barang</h3>
                    <div id="stok-info">
                        <div class="text-center py-8">
                            <i class="fas fa-box-open text-4xl text-gray-300 mb-2"></i>
                            <p class="text-gray-500">Pilih barang untuk melihat info stok</p>
                        </div>
                    </div>
                </div>
            </div>
        </section>
        
        <!-- Laporan Section -->
        <section id="laporan" class="mb-12 slide-up" style="display: none;">
            <div class="mb-6">
                <div class="flex justify-between items-center">
                    <div>
                        <h2 class="text-2xl font-bold text-white">📋 Laporan & Analisis</h2>
                        <p class="text-white/80">Generate laporan harian dan mingguan</p>
                    </div>
                    <div class="flex items-center space-x-2">
                        <button onclick="manualRefresh()" class="px-4 py-2 bg-white/20 text-white rounded-lg hover:bg-white/30 transition">
                            <i class="fas fa-sync-alt mr-2"></i>Refresh Data
                        </button>
                    </div>
                </div>
            </div>
            
            <div class="grid grid-cols-1 lg:grid-cols-3 gap-6 mb-8">
                <!-- Harian -->
                <div class="bg-white rounded-xl shadow-lg p-6">
                    <div class="flex items-center mb-4">
                        <div class="bg-blue-100 p-3 rounded-lg mr-4">
                            <i class="fas fa-calendar-day text-blue-600"></i>
                        </div>
                        <div>
                            <h3 class="font-bold">Laporan Harian</h3>
                            <p class="text-sm text-gray-500">Stok per hari</p>
                        </div>
                    </div>
                    <input type="date" id="laporan-tanggal" value="${today}" 
                           class="w-full px-4 py-2 border border-gray-300 rounded-lg mb-4"
                           max="${today}">
                    <div class="flex space-x-2">
                        <button onclick="loadLaporanHarian()" class="flex-1 bg-blue-600 text-white py-2 rounded-lg hover:bg-blue-700">
                            Tampilkan
                        </button>
                        <button onclick="exportLaporanHarian()" class="bg-green-600 text-white px-4 py-2 rounded-lg hover:bg-green-700">
                            <i class="fas fa-file-excel"></i>
                        </button>
                    </div>
                </div>
                
                <!-- Mingguan -->
                <div class="bg-white rounded-xl shadow-lg p-6">
                    <div class="flex items-center mb-4">
                        <div class="bg-purple-100 p-3 rounded-lg mr-4">
                            <i class="fas fa-calendar-week text-purple-600"></i>
                        </div>
                        <div>
                            <h3 class="font-bold">Laporan Mingguan</h3>
                            <p class="text-sm text-gray-500">Analisis 7 hari</p>
                        </div>
                    </div>
                    <div class="grid grid-cols-2 gap-2 mb-4">
                        <input type="date" id="start-date" value="${start_week}" 
                               class="px-3 py-2 border border-gray-300 rounded-lg">
                        <input type="date" id="end-date" value="${end_week}" 
                               class="px-3 py-2 border border-gray-300 rounded-lg">
                    </div>
                    <div class="flex space-x-2">
                        <button onclick="loadLaporanMingguan()" class="flex-1 bg-purple-600 text-white py-2 rounded-lg hover:bg-purple-700">
                            Tampilkan
                        </button>
                        <button onclick="exportLaporanMingguan()" class="bg-green-600 text-white px-4 py-2 rounded-lg hover:bg-green-700">
                            <i class="fas fa-file-excel"></i>
                        </button>
                    </div>
                </div>
                
                <!-- Statistik -->
                <div class="bg-white rounded-xl shadow-lg p-6">
                    <div class="flex items-center mb-4">
                        <div class="bg-green-100 p-3 rounded-lg mr-4">
                            <i class="fas fa-chart-pie text-green-600"></i>
                        </div>
                        <div>
                            <h3 class="font-bold">Statistik Hari Ini</h3>
                            <p class="text-sm text-gray-500">${today}</p>
                        </div>
                    </div>
                    <div id="today-stats">
                        <!-- Will be populated by JavaScript -->
                    </div>
                </div>
            </div>
            
            <!-- Laporan Table -->
            <div class="bg-white rounded-xl shadow-lg overflow-hidden mb-8">
                <div class="p-6 border-b">
                    <div class="flex justify-between items-center">
                        <div>
                            <h3 class="text-xl font-bold" id="laporan-title">Laporan Harian - ${today}</h3>
                            <p class="text-sm text-gray-500" id="laporan-info">Memuat data...</p>
                        </div>
                        <div class="flex items-center space-x-2">
                            <button onclick="printLaporan()" class="px-4 py-2 border border-gray-300 rounded-lg hover:bg-gray-50">
                                <i class="fas fa-print mr-2"></i>Print
                            </button>
                            <button onclick="exportCurrentLaporan()" class="px-4 py-2 bg-green-600 text-white rounded-lg hover:bg-green-700">
                                <i class="fas fa-file-excel mr-2"></i>Export
                            </button>
                        </div>
                    </div>
                </div>
                
                <div class="overflow-x-auto">
                    <table class="w-full">
                        <thead class="bg-gray-50">
                            <tr>
                                <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Kode</th>
                                <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Nama Barang</th>
                                <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Stok Awal</th>
                                <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Masuk</th>
                                <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Keluar</th>
                                <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Sisa</th>
                                <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Status</th>
                                <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Tanda Terima</th>
                            </tr>
                        </thead>
                        <tbody id="laporan-list" class="divide-y divide-gray-200">
                            <!-- Data will be loaded here -->
                        </tbody>
                    </table>
                </div>
            </div>
            
            <!-- Barang Habis Section -->
            <div id="barang-habis-section">
                <!-- Will be populated by JavaScript -->
            </div>
        </section>
    </main>
    
    <!-- Modals -->
    <!-- Modal Tambah Barang -->
    <div id="modal-tambah-barang" class="fixed inset-0 bg-black bg-opacity-50 hidden items-center justify-center z-50 p-4">
        <div class="bg-white rounded-xl p-6 max-w-md w-full">
            <div class="flex justify-between items-center mb-6">
                <h3 class="text-xl font-bold">Tambah Barang Baru</h3>
                <button onclick="hideModal()" class="text-gray-400 hover:text-gray-600">
                    <i class="fas fa-times"></i>
                </button>
            </div>
            <form onsubmit="tambahBarang(event)">
                <div class="space-y-4">
                    <div>
                        <label class="block text-gray-700 mb-2">Kode Barang *</label>
                        <input type="text" id="modal-kode" 
                               class="w-full px-4 py-3 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500"
                               placeholder="BRG001" required>
                    </div>
                    <div>
                        <label class="block text-gray-700 mb-2">Nama Barang *</label>
                        <input type="text" id="modal-nama" 
                               class="w-full px-4 py-3 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500"
                               placeholder="Nama barang" required>
                    </div>
                    <div>
                        <label class="block text-gray-700 mb-2">Satuan *</label>
                        <select id="modal-satuan" 
                                class="w-full px-4 py-3 border border-gray-300 rounded-lg focus:ring-2 focus:ring-blue-500"
                                required>
                            <option value="">Pilih Satuan</option>
                            <option value="kg">Kilogram (kg)</option>
                            <option value="pcs">Pieces (pcs)</option>
                            <option value="liter">Liter</option>
                            <option value="meter">Meter</option>
                            <option value="unit">Unit</option>
                            <option value="pack">Pack</option>
                            <option value="box">Box</option>
                            <option value="roll">Roll</option>
                        </select>
                    </div>
                </div>
                <div class="flex justify-end space-x-4 mt-6">
                    <button type="button" onclick="hideModal()" 
                            class="px-6 py-2 border border-gray-300 rounded-lg hover:bg-gray-50">
                        Batal
                    </button>
                    <button type="submit" 
                            class="px-6 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700">
                        Simpan
                    </button>
                </div>
            </form>
        </div>
    </div>
    
    <!-- Toast Notification -->
    <div id="toast" class="fixed bottom-4 right-4 transform translate-y-full transition-transform duration-300 z-50">
        <div class="bg-gray-800 text-white px-6 py-3 rounded-lg shadow-xl flex items-center space-x-3">
            <i id="toast-icon" class="fas fa-info-circle"></i>
            <span id="toast-message" class="text-sm">Pesan notifikasi</span>
        </div>
    </div>
    
    <!-- Loading Overlay -->
    <div id="loading" class="fixed inset-0 bg-black bg-opacity-50 hidden items-center justify-center z-50">
        <div class="bg-white p-6 rounded-xl flex items-center space-x-4">
            <div class="animate-spin rounded-full h-8 w-8 border-b-2 border-blue-600"></div>
            <span>Memuat...</span>
        </div>
    </div>
    
    <script>
        // Global Variables
        const today = '${today}';
        const startWeek = '${start_week}';
        const endWeek = '${end_week}';
        let currentStockChart = null;
        let currentReportType = 'harian';
        let currentBarangPage = 1;
        const barangPerPage = 10;
        let allBarang = [];
        let autoRefreshInterval = null;
        let autoRefreshEnabled = true;
        let refreshTimer = ${Config.AUTO_REFRESH_INTERVAL};
        let currentLaporanData = null;
        
        // Initialize
        document.addEventListener('DOMContentLoaded', () => {
            loadBarang('aktif');
            loadLaporanHarian();
            updateTodayStats();
            showAlerts();
            startAutoRefresh();
            
            // Set navigation
            document.querySelectorAll('.nav-link')[0].classList.add('active');
            
            // Auto set today's date
            const todayInputs = document.querySelectorAll('input[type="date"]');
            todayInputs.forEach(input => {
                if (!input.value) input.value = today;
                input.max = today;
            });
            
            // Start refresh timer
            updateRefreshTimer();
        });
        
        // Auto Refresh System
        function startAutoRefresh() {
            if (autoRefreshInterval) {
                clearInterval(autoRefreshInterval);
            }
            
            if (!autoRefreshEnabled) return;
            
            autoRefreshInterval = setInterval(() => {
                refreshTimer--;
                updateRefreshTimer();
                
                if (refreshTimer <= 0) {
                    manualRefresh();
                    refreshTimer = ${Config.AUTO_REFRESH_INTERVAL};
                }
            }, 1000);
        }
        
        function updateRefreshTimer() {
            const timerElement = document.getElementById('refresh-timer');
            if (timerElement) {
                timerElement.textContent = `Auto-refresh: ${refreshTimer}s`;
            }
        }
        
        function toggleAutoRefresh() {
            autoRefreshEnabled = !autoRefreshEnabled;
            const button = document.getElementById('auto-refresh-btn');
            
            if (autoRefreshEnabled) {
                button.innerHTML = '<i class="fas fa-play mr-2"></i>Auto: ON';
                button.className = 'px-4 py-2 bg-green-600 text-white rounded-lg hover:bg-green-700 transition';
                startAutoRefresh();
                showToast('Auto-refresh diaktifkan', 'success');
            } else {
                button.innerHTML = '<i class="fas fa-pause mr-2"></i>Auto: OFF';
                button.className = 'px-4 py-2 bg-red-600 text-white rounded-lg hover:bg-red-700 transition';
                if (autoRefreshInterval) {
                    clearInterval(autoRefreshInterval);
                    autoRefreshInterval = null;
                }
                showToast('Auto-refresh dinonaktifkan', 'warning');
            }
            
            refreshTimer = ${Config.AUTO_REFRESH_INTERVAL};
            updateRefreshTimer();
        }
        
        function manualRefresh() {
            showToast('Memuat ulang data...', 'info');
            
            // Reset timer
            refreshTimer = ${Config.AUTO_REFRESH_INTERVAL};
            updateRefreshTimer();
            
            // Refresh based on current view
            const activeSection = document.querySelector('.nav-link.active').getAttribute('href').substring(1);
            
            switch(activeSection) {
                case 'dashboard':
                    loadBarang('aktif');
                    showAlerts();
                    updateTodayStats();
                    break;
                case 'barang':
                    loadBarang('aktif');
                    break;
                case 'stok':
                    // Just update stok info if a barang is selected
                    const selectedBarang = document.getElementById('stok-barang').value;
                    if (selectedBarang) {
                        updateStokInfo();
                    }
                    break;
                case 'laporan':
                    if (currentReportType === 'harian') {
                        loadLaporanHarian();
                    } else {
                        loadLaporanMingguan();
                    }
                    break;
            }
        }
        
        // Navigation
        function setActive(element) {
            document.querySelectorAll('.nav-link').forEach(link => {
                link.classList.remove('active');
            });
            element.classList.add('active');
            
            // Show corresponding section
            const target = element.getAttribute('href').substring(1);
            document.querySelectorAll('main > section').forEach(section => {
                section.style.display = 'none';
            });
            document.getElementById(target).style.display = 'block';
        }
        
        // Show alerts
        async function showAlerts() {
            try {
                const response = await fetch('/api/laporan/harian?tanggal=' + today);
                const data = await response.json();
                
                const alertSection = document.getElementById('alert-section');
                alertSection.innerHTML = '';
                
                if (data.barang_kosong > 0) {
                    const alert = document.createElement('div');
                    alert.className = 'alert-card bg-red-50 border-l-4 border-red-500 p-4 mb-4';
                    alert.innerHTML = `
                        <div class="flex items-start">
                            <div class="flex-shrink-0">
                                <i class="fas fa-exclamation-triangle text-red-400 text-xl"></i>
                            </div>
                            <div class="ml-3">
                                <h3 class="text-sm font-medium text-red-800">
                                    🚨 PERINGATAN: ${data.barang_kosong} BARANG HABIS!
                                </h3>
                                <div class="mt-2 text-sm text-red-700">
                                    <p>Barang berikut habis dan perlu segera direstock:</p>
                                    <ul class="list-disc pl-5 mt-1">
                                        ${data.barang_kosong_list.slice(0, 3).map(item => 
                                            `<li>${item.kode_barang} - ${item.nama_barang}</li>`
                                        ).join('')}
                                    </ul>
                                    ${data.barang_kosong > 3 ? `<p class="mt-1">...dan ${data.barang_kosong - 3} barang lainnya</p>` : ''}
                                </div>
                            </div>
                        </div>
                    `;
                    alertSection.appendChild(alert);
                }
                
                if (data.barang_hampir_kosong > 0) {
                    const alert = document.createElement('div');
                    alert.className = 'bg-yellow-50 border-l-4 border-yellow-500 p-4 mb-4';
                    alert.innerHTML = `
                        <div class="flex items-start">
                            <div class="flex-shrink-0">
                                <i class="fas fa-exclamation-circle text-yellow-400 text-xl"></i>
                            </div>
                            <div class="ml-3">
                                <h3 class="text-sm font-medium text-yellow-800">
                                    ⚠️ PERHATIAN: ${data.barang_hampir_kosong} BARANG HAMPIR HABIS!
                                </h3>
                                <div class="mt-2 text-sm text-yellow-700">
                                    <p>Barang berikut hampir habis (kurang dari 10 stok):</p>
                                    <ul class="list-disc pl-5 mt-1">
                                        ${data.barang_hampir_kosong_list.slice(0, 3).map(item => 
                                            `<li>${item.kode_barang} - ${item.nama_barang} (${item.sisa_formatted} ${item.satuan})</li>`
                                        ).join('')}
                                    </ul>
                                </div>
                            </div>
                        </div>
                    `;
                    alertSection.appendChild(alert);
                }
                
                // Update dashboard stats
                document.getElementById('total-barang').textContent = data.total_barang;
                document.getElementById('stok-kosong').textContent = data.barang_kosong;
                document.getElementById('hampir-kosong').textContent = data.barang_hampir_kosong;
                document.getElementById('stok-aman').textContent = data.barang_aman;
                
                // Update chart
                updateStockChart(data.chart_data);
                
            } catch (error) {
                console.error('Error loading alerts:', error);
            }
        }
        
        // Update stock chart
        function updateStockChart(chartData) {
            const ctx = document.getElementById('stockChart').getContext('2d');
            
            if (currentStockChart) {
                currentStockChart.destroy();
            }
            
            currentStockChart = new Chart(ctx, {
                type: 'doughnut',
                data: {
                    labels: chartData.labels,
                    datasets: [{
                        data: chartData.datasets[0].data,
                        backgroundColor: chartData.datasets[0].backgroundColor,
                        borderWidth: 1
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    plugins: {
                        legend: {
                            position: 'bottom',
                        },
                        tooltip: {
                            callbacks: {
                                label: function(context) {
                                    const label = context.label || '';
                                    const value = context.raw || 0;
                                    const total = context.dataset.data.reduce((a, b) => a + b, 0);
                                    const percentage = total > 0 ? Math.round((value / total) * 100) : 0;
                                    return `${label}: ${value} (${percentage}%)`;
                                }
                            }
                        }
                    }
                }
            });
        }
        
        // Show/Hide Modal
        function showTambahBarang() {
            document.getElementById('modal-tambah-barang').classList.remove('hidden');
            document.getElementById('modal-tambah-barang').classList.add('flex');
        }
        
        function hideModal() {
            document.getElementById('modal-tambah-barang').classList.add('hidden');
            document.getElementById('modal-tambah-barang').classList.remove('flex');
        }
        
        // Toast Notification
        function showToast(message, type = 'info') {
            const toast = document.getElementById('toast');
            const icon = document.getElementById('toast-icon');
            const toastMessage = document.getElementById('toast-message');
            
            toastMessage.textContent = message;
            
            // Set icon and color based on type
            const types = {
                success: { icon: 'fa-check-circle', color: 'bg-green-600' },
                error: { icon: 'fa-exclamation-circle', color: 'bg-red-600' },
                warning: { icon: 'fa-exclamation-triangle', color: 'bg-yellow-600' },
                info: { icon: 'fa-info-circle', color: 'bg-blue-600' }
            };
            
            const config = types[type] || types.info;
            icon.className = `fas ${config.icon}`;
            toast.children[0].className = `${config.color} text-white px-6 py-3 rounded-lg shadow-xl flex items-center space-x-3`;
            
            // Show toast
            toast.classList.remove('translate-y-full');
            setTimeout(() => {
                toast.classList.add('translate-y-full');
            }, 3000);
        }
        
        // Loading state
        function showLoading() {
            document.getElementById('loading').classList.remove('hidden');
            document.getElementById('loading').classList.add('flex');
        }
        
        function hideLoading() {
            document.getElementById('loading').classList.add('hidden');
            document.getElementById('loading').classList.remove('flex');
        }
        
        // Barang Management
        async function loadBarang(status = 'aktif') {
            showLoading();
            try {
                const response = await fetch(`/api/barang?status=${status}`);
                const data = await response.json();
                
                allBarang = data.barang || [];
                currentBarangPage = 1;
                displayBarangPage();
                
                // Update barang dropdown for stok input
                const stokSelect = document.getElementById('stok-barang');
                stokSelect.innerHTML = '<option value="">Pilih Barang</option>';
                
                allBarang
                    .filter(barang => barang.status_aktif)
                    .forEach(barang => {
                        const option = document.createElement('option');
                        option.value = barang.kode_barang;
                        option.textContent = `${barang.kode_barang} - ${barang.nama_barang} (${barang.jenis_satuan})`;
                        stokSelect.appendChild(option);
                    });
                
                showToast(`Memuat ${allBarang.length} barang`, 'success');
            } catch (error) {
                console.error('Error loading barang:', error);
                showToast('Gagal memuat data barang', 'error');
            } finally {
                hideLoading();
            }
        }
        
        function displayBarangPage() {
            const start = (currentBarangPage - 1) * barangPerPage;
            const end = start + barangPerPage;
            const pageBarang = allBarang.slice(start, end);
            
            const tbody = document.getElementById('barang-list');
            tbody.innerHTML = '';
            
            pageBarang.forEach(barang => {
                const stokSaatIni = barang.stok_saat_ini || 0;
                const stokFormatted = barang.stok_saat_ini_formatted || '0,00';
                let statusBadge = '';
                
                if (stokSaatIni <= 0) {
                    statusBadge = '<span class="status-badge bg-red-100 text-red-800"><i class="fas fa-exclamation-triangle"></i> HABIS</span>';
                } else if (stokSaatIni <= 10) {
                    statusBadge = '<span class="status-badge bg-yellow-100 text-yellow-800"><i class="fas fa-exclamation-circle"></i> HAMPIR HABIS</span>';
                } else {
                    statusBadge = '<span class="status-badge bg-green-100 text-green-800"><i class="fas fa-check-circle"></i> AMAN</span>';
                }
                
                const row = document.createElement('tr');
                row.className = 'table-row-hover';
                row.innerHTML = `
                    <td class="px-6 py-4 font-bold">${barang.kode_barang}</td>
                    <td class="px-6 py-4">${barang.nama_barang}</td>
                    <td class="px-6 py-4">${barang.jenis_satuan}</td>
                    <td class="px-6 py-4">
                        <div class="inline-flex items-center px-3 py-1 rounded-full ${stokSaatIni <= 0 ? 'bg-red-100 text-red-800' : stokSaatIni <= 10 ? 'bg-yellow-100 text-yellow-800' : 'bg-green-100 text-green-800'}">
                            <span class="font-bold">${stokFormatted}</span>
                            <span class="ml-1 text-xs">${barang.jenis_satuan}</span>
                        </div>
                    </td>
                    <td class="px-6 py-4">${statusBadge}</td>
                    <td class="px-6 py-4">
                        <div class="flex space-x-2">
                            <button onclick="editBarang('${barang.kode_barang}')" class="text-blue-600 hover:text-blue-800">
                                <i class="fas fa-edit"></i>
                            </button>
                            <button onclick="toggleBarangStatus('${barang.kode_barang}', ${barang.status_aktif})" 
                                    class="${barang.status_aktif ? 'text-red-600 hover:text-red-800' : 'text-green-600 hover:text-green-800'}">
                                <i class="fas ${barang.status_aktif ? 'fa-ban' : 'fa-check'}"></i>
                            </button>
                        </div>
                    </td>
                `;
                tbody.appendChild(row);
            });
            
            // Update pagination info
            document.getElementById('barang-count').textContent = allBarang.length;
            document.getElementById('current-page').textContent = currentBarangPage;
        }
        
        function nextPage() {
            const totalPages = Math.ceil(allBarang.length / barangPerPage);
            if (currentBarangPage < totalPages) {
                currentBarangPage++;
                displayBarangPage();
            }
        }
        
        function prevPage() {
            if (currentBarangPage > 1) {
                currentBarangPage--;
                displayBarangPage();
            }
        }
        
        async function tambahBarang(event) {
            event.preventDefault();
            const kode = document.getElementById('modal-kode').value.trim().toUpperCase();
            const nama = document.getElementById('modal-nama').value.trim();
            const satuan = document.getElementById('modal-satuan').value;
            
            if (!kode || !nama || !satuan) {
                showToast('Harap isi semua field yang wajib', 'error');
                return;
            }
            
            showLoading();
            try {
                const response = await fetch('/api/barang', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ kode_barang: kode, nama_barang: nama, jenis_satuan: satuan })
                });
                
                const result = await response.json();
                
                if (response.ok) {
                    showToast(result.message || 'Barang berhasil ditambahkan', 'success');
                    hideModal();
                    loadBarang('aktif');
                    
                    // Clear form
                    document.getElementById('modal-kode').value = '';
                    document.getElementById('modal-nama').value = '';
                    document.getElementById('modal-satuan').value = '';
                    
                    // Reset refresh timer
                    refreshTimer = ${Config.AUTO_REFRESH_INTERVAL};
                    updateRefreshTimer();
                } else {
                    showToast(result.error || 'Gagal menambah barang', 'error');
                }
            } catch (error) {
                showToast('Gagal menambah barang', 'error');
                console.error('Error tambahBarang:', error);
            } finally {
                hideLoading();
            }
        }
        
        async function editBarang(kode) {
            const namaBaru = prompt('Masukkan nama baru untuk barang ' + kode + ':');
            const satuanBaru = prompt('Masukkan satuan baru (kg/pcs/liter/meter/unit/pack/box/roll):');
            
            if (namaBaru && satuanBaru) {
                showLoading();
                try {
                    const response = await fetch(`/api/barang/${kode}`, {
                        method: 'PUT',
                        headers: { 'Content-Type': 'application/json' },
                        body: JSON.stringify({ nama_barang: namaBaru, jenis_satuan: satuanBaru })
                    });
                    
                    const result = await response.json();
                    
                    if (response.ok) {
                        showToast('Barang berhasil diupdate', 'success');
                        loadBarang('aktif');
                        
                        // Reset refresh timer
                        refreshTimer = ${Config.AUTO_REFRESH_INTERVAL};
                        updateRefreshTimer();
                    } else {
                        showToast(result.error || 'Gagal mengupdate barang', 'error');
                    }
                } catch (error) {
                    showToast('Gagal mengupdate barang', 'error');
                    console.error('Error editBarang:', error);
                } finally {
                    hideLoading();
                }
            }
        }
        
        async function toggleBarangStatus(kode, isActive) {
            const konfirmasi = confirm(`Apakah Anda yakin ingin ${isActive ? 'menonaktifkan' : 'mengaktifkan'} barang ${kode}?`);
            if (!konfirmasi) return;
            
            showLoading();
            try {
                const response = await fetch(`/api/barang/${kode}`, {
                    method: isActive ? 'DELETE' : 'PUT',
                    headers: { 'Content-Type': 'application/json' },
                    body: isActive ? '' : JSON.stringify({ status_aktif: true })
                });
                
                const result = await response.json();
                
                if (response.ok) {
                    showToast(`Barang berhasil ${isActive ? 'dinonaktifkan' : 'diaktifkan'}`, 'success');
                    loadBarang('aktif');
                    
                    // Reset refresh timer
                    refreshTimer = ${Config.AUTO_REFRESH_INTERVAL};
                    updateRefreshTimer();
                } else {
                    showToast(result.error || 'Gagal mengubah status barang', 'error');
                }
            } catch (error) {
                showToast('Gagal mengubah status barang', 'error');
                console.error('Error toggleBarangStatus:', error);
            } finally {
                hideLoading();
            }
        }
        
        // Stok Management
        async function updateStokInfo() {
            const kodeBarang = document.getElementById('stok-barang').value;
            const tanggal = document.getElementById('stok-tanggal').value;
            const masuk = document.getElementById('stok-masuk').value;
            const keluar = document.getElementById('stok-keluar').value;
            
            if (!kodeBarang || !tanggal) return;
            
            try {
                const response = await fetch(`/api/stok/current/${kodeBarang}`);
                const data = await response.json();
                
                const stokSebelumnya = data.stok_saat_ini || 0;
                const stokSebelumnyaFormatted = data.stok_saat_ini_formatted || '0,00';
                
                // Parse input values (handle comma as decimal separator)
                let masukFloat = 0;
                let keluarFloat = 0;
                
                if (masuk) {
                    masukFloat = parseFloat(masuk.replace(',', '.'));
                }
                if (keluar) {
                    keluarFloat = parseFloat(keluar.replace(',', '.'));
                }
                
                const stokSetelah = stokSebelumnya + masukFloat - keluarFloat;
                const stokSetelahFormatted = formatDecimal(stokSetelah);
                
                document.getElementById('stok-sebelumnya').textContent = stokSebelumnyaFormatted;
                document.getElementById('stok-setelah').textContent = stokSetelahFormatted;
                
                // Update stok info panel
                const stokInfo = document.getElementById('stok-info');
                const status = stokSetelah <= 0 ? 'HABIS' : stokSetelah <= 10 ? 'HAMPIR HABIS' : 'AMAN';
                const statusColor = stokSetelah <= 0 ? 'red' : stokSetelah <= 10 ? 'yellow' : 'green';
                
                stokInfo.innerHTML = `
                    <div class="space-y-4">
                        <div class="p-4 bg-gray-50 rounded-lg">
                            <h4 class="font-bold text-gray-800 mb-2">${data.nama_barang || 'Barang'}</h4>
                            <div class="grid grid-cols-2 gap-2 text-sm">
                                <div class="text-gray-600">Kode:</div>
                                <div class="font-bold">${kodeBarang}</div>
                                <div class="text-gray-600">Satuan:</div>
                                <div>${data.satuan || '-'}</div>
                            </div>
                        </div>
                        
                        <div class="p-4 border rounded-lg">
                            <div class="flex justify-between items-center mb-2">
                                <span class="text-gray-600">Status Saat Ini:</span>
                                <span class="px-3 py-1 rounded-full bg-${statusColor}-100 text-${statusColor}-800 text-sm font-bold">
                                    <i class="fas fa-${status === 'HABIS' ? 'exclamation-triangle' : status === 'HAMPIR HABIS' ? 'exclamation-circle' : 'check-circle'} mr-1"></i>
                                    ${status}
                                </span>
                            </div>
                            <div class="text-center py-3">
                                <div class="text-3xl font-bold text-${statusColor}-600">${stokSebelumnyaFormatted}</div>
                                <div class="text-sm text-gray-500">Stok Tersedia</div>
                            </div>
                        </div>
                    </div>
                `;
            } catch (error) {
                console.error('Error updateStokInfo:', error);
            }
        }
        
        function formatDecimal(value) {
            if (value === null || value === undefined) return '0,00';
            
            // Format dengan 2 desimal, koma sebagai pemisah
            const parts = value.toFixed(2).split('.');
            return parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.') + ',' + parts[1];
        }
        
        async function inputStok(event) {
            event.preventDefault();
            
            const tanggal = document.getElementById('stok-tanggal').value;
            const kodeBarang = document.getElementById('stok-barang').value;
            const masuk = document.getElementById('stok-masuk').value;
            const keluar = document.getElementById('stok-keluar').value;
            const tandaTerima = document.querySelector('input[name="tanda-terima"]:checked').value;
            
            if (!tanggal || !kodeBarang || !masuk || !keluar) {
                showToast('Harap isi semua field', 'error');
                return;
            }
            
            // Validasi format angka (boleh dengan koma)
            const decimalRegex = /^\d+(,\d+)?$/;
            if (!decimalRegex.test(masuk) || !decimalRegex.test(keluar)) {
                showToast('Format angka salah. Gunakan koma untuk desimal (contoh: 1,5)', 'error');
                return;
            }
            
            // Parse values
            const masukFloat = parseFloat(masuk.replace(',', '.'));
            const keluarFloat = parseFloat(keluar.replace(',', '.'));
            
            if (masukFloat < 0 || keluarFloat < 0) {
                showToast('Nilai stok tidak boleh negatif', 'error');
                return;
            }
            
            if (masukFloat === 0 && keluarFloat === 0) {
                showToast('Minimal ada stok masuk atau keluar', 'warning');
                return;
            }
            
            showLoading();
            try {
                const response = await fetch('/api/stok', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({
                        tanggal: tanggal,
                        kode_barang: kodeBarang,
                        masuk: masukFloat,
                        keluar: keluarFloat,
                        tanda_terima: tandaTerima
                    })
                });
                
                const result = await response.json();
                
                if (response.ok) {
                    showToast('Transaksi stok berhasil disimpan', 'success');
                    
                    // Reset form
                    document.getElementById('stok-masuk').value = '';
                    document.getElementById('stok-keluar').value = '';
                    document.getElementById('stok-barang').value = '';
                    document.querySelector('input[name="tanda-terima"][value="Tidak"]').checked = true;
                    
                    // Reset refresh timer
                    refreshTimer = ${Config.AUTO_REFRESH_INTERVAL};
                    updateRefreshTimer();
                    
                    // Auto-refresh all data
                    if (autoRefreshEnabled) {
                        // Reload data
                        if (currentReportType === 'harian') {
                            loadLaporanHarian();
                        } else {
                            loadLaporanMingguan();
                        }
                        showAlerts();
                        loadBarang('aktif');
                        updateTodayStats();
                    }
                    
                } else {
                    if (result.errors) {
                        showToast(result.errors.join(', '), 'error');
                    } else {
                        showToast(result.error || 'Gagal menyimpan transaksi', 'error');
                    }
                }
            } catch (error) {
                showToast('Gagal menyimpan transaksi', 'error');
                console.error('Error inputStok:', error);
            } finally {
                hideLoading();
            }
        }
        
        // Laporan
        async function loadLaporanHarian() {
            const tanggal = document.getElementById('laporan-tanggal').value;
            currentReportType = 'harian';
            
            showLoading();
            try {
                const response = await fetch(`/api/laporan/harian?tanggal=${tanggal}`);
                const data = await response.json();
                
                currentLaporanData = data;
                displayLaporan(data, 'Harian');
                displayBarangHabis(data);
                updateTodayStats();
                showToast(`Laporan harian ${tanggal} dimuat`, 'success');
                
                // Reset refresh timer
                refreshTimer = ${Config.AUTO_REFRESH_INTERVAL};
                updateRefreshTimer();
            } catch (error) {
                console.error('Error loading laporan harian:', error);
                showToast('Gagal memuat laporan', 'error');
            } finally {
                hideLoading();
            }
        }
        
        async function loadLaporanMingguan() {
            const startDate = document.getElementById('start-date').value;
            const endDate = document.getElementById('end-date').value;
            currentReportType = 'mingguan';
            
            showLoading();
            try {
                const response = await fetch(`/api/laporan/mingguan?start_date=${startDate}&end_date=${endDate}`);
                const data = await response.json();
                
                currentLaporanData = data;
                displayLaporan(data, 'Mingguan');
                displayBarangHabis(data);
                showToast(`Laporan mingguan ${startDate} - ${endDate} dimuat`, 'success');
                
                // Reset refresh timer
                refreshTimer = ${Config.AUTO_REFRESH_INTERVAL};
                updateRefreshTimer();
            } catch (error) {
                console.error('Error loading laporan mingguan:', error);
                showToast('Gagal memuat laporan', 'error');
            } finally {
                hideLoading();
            }
        }
        
        function displayLaporan(data, type) {
            const laporanTitle = document.getElementById('laporan-title');
            const laporanInfo = document.getElementById('laporan-info');
            const tbody = document.getElementById('laporan-list');
            
            tbody.innerHTML = '';
            
            if (type === 'Harian') {
                laporanTitle.textContent = `Laporan Harian - ${data.tanggal}`;
                laporanInfo.textContent = `Total: ${data.total_barang} barang | Habis: ${data.barang_kosong} | Hampir Habis: ${data.barang_hampir_kosong} | Aman: ${data.barang_aman}`;
                
                if (data.laporan && data.laporan.length > 0) {
                    data.laporan.forEach(item => {
                        const statusColor = item.status_stok === 'KOSONG' ? 'red' : 
                                           item.status_stok === 'HAMPIR KOSONG' ? 'yellow' : 'green';
                        const tandaTerimaClass = item.tanda_terima === 'Ya' ? 'bg-green-100 text-green-800' : 'bg-gray-100 text-gray-800';
                        
                        const row = document.createElement('tr');
                        row.className = 'table-row-hover';
                        row.innerHTML = `
                            <td class="px-6 py-4 font-bold">${item.kode_barang}</td>
                            <td class="px-6 py-4">${item.nama_barang}</td>
                            <td class="px-6 py-4 text-blue-600 font-bold">${item.stok_awal_formatted || '0,00'}</td>
                            <td class="px-6 py-4 text-green-600 font-bold">+${item.masuk_formatted || '0,00'}</td>
                            <td class="px-6 py-4 text-red-600 font-bold">-${item.keluar_formatted || '0,00'}</td>
                            <td class="px-6 py-4">
                                <div class="inline-flex items-center px-3 py-1 rounded-full bg-${statusColor}-100 text-${statusColor}-800">
                                    <span class="font-bold">${item.sisa_formatted || '0,00'}</span>
                                    <span class="ml-1 text-xs">${item.jenis_satuan}</span>
                                </div>
                            </td>
                            <td class="px-6 py-4">
                                <span class="px-3 py-1 rounded-full bg-${statusColor}-100 text-${statusColor}-800 text-xs font-bold">
                                    <i class="fas ${item.status_icon} mr-1"></i>
                                    ${item.status_stok}
                                </span>
                            </td>
                            <td class="px-6 py-4">
                                <span class="px-3 py-1 rounded-full ${tandaTerimaClass} text-xs font-bold">
                                    ${item.tanda_terima}
                                </span>
                            </td>
                        `;
                        tbody.appendChild(row);
                    });
                } else {
                    const row = document.createElement('tr');
                    row.innerHTML = `
                        <td colspan="8" class="px-6 py-8 text-center text-gray-500">
                            <i class="fas fa-inbox text-3xl mb-2 opacity-50"></i>
                            <p>Tidak ada data laporan untuk tanggal ini</p>
                        </td>
                    `;
                    tbody.appendChild(row);
                }
            } else if (type === 'Mingguan') {
                laporanTitle.textContent = `Laporan Mingguan ${data.periode.start_date} s/d ${data.periode.end_date}`;
                laporanInfo.textContent = `Total: ${data.total_barang} barang | Periode: ${data.periode.jumlah_hari} hari`;
                
                if (data.laporan && data.laporan.length > 0) {
                    data.laporan.forEach(item => {
                        const stokAkhir = item.stok_akhir || 0;
                        const statusColor = stokAkhir <= 0 ? 'red' : stokAkhir <= 10 ? 'yellow' : 'green';
                        const statusText = stokAkhir <= 0 ? 'HABIS' : stokAkhir <= 10 ? 'HAMPIR HABIS' : 'AMAN';
                        const statusIcon = stokAkhir <= 0 ? 'fa-exclamation-triangle' : stokAkhir <= 10 ? 'fa-exclamation-circle' : 'fa-check-circle';
                        
                        const row = document.createElement('tr');
                        row.className = 'table-row-hover';
                        row.innerHTML = `
                            <td class="px-6 py-4 font-bold">${item.kode_barang}</td>
                            <td class="px-6 py-4">${item.nama_barang}</td>
                            <td class="px-6 py-4 text-blue-600 font-bold">${item.stok_awal_formatted || '0,00'}</td>
                            <td class="px-6 py-4 text-green-600 font-bold">+${item.total_masuk_formatted || '0,00'}</td>
                            <td class="px-6 py-4 text-red-600 font-bold">-${item.total_keluar_formatted || '0,00'}</td>
                            <td class="px-6 py-4">
                                <div class="inline-flex items-center px-3 py-1 rounded-full bg-${statusColor}-100 text-${statusColor}-800">
                                    <span class="font-bold">${item.stok_akhir_formatted || '0,00'}</span>
                                    <span class="ml-1 text-xs">${item.jenis_satuan}</span>
                                </div>
                            </td>
                            <td class="px-6 py-4">
                                <span class="px-3 py-1 rounded-full bg-${statusColor}-100 text-${statusColor}-800 text-xs font-bold">
                                    <i class="fas ${statusIcon} mr-1"></i>
                                    ${statusText}
                                </span>
                            </td>
                            <td class="px-6 py-4 text-gray-400">-</td>
                        `;
                        tbody.appendChild(row);
                    });
                } else {
                    const row = document.createElement('tr');
                    row.innerHTML = `
                        <td colspan="8" class="px-6 py-8 text-center text-gray-500">
                            <i class="fas fa-inbox text-3xl mb-2 opacity-50"></i>
                            <p>Tidak ada data laporan untuk periode ini</p>
                        </td>
                    `;
                    tbody.appendChild(row);
                }
            }
        }
        
        function displayBarangHabis(data) {
            const container = document.getElementById('barang-habis-section');
            container.innerHTML = '';
            
            // Cek jika ada barang kosong atau hampir kosong
            const hasKosong = data.barang_kosong_list && data.barang_kosong_list.length > 0;
            const hasHampirKosong = data.barang_hampir_kosong_list && data.barang_hampir_kosong_list.length > 0;
            
            if (!hasKosong && !hasHampirKosong) {
                return;
            }
            
            // Create main container
            const mainDiv = document.createElement('div');
            mainDiv.className = 'bg-white rounded-xl shadow-lg overflow-hidden mb-8';
            
            // Create header
            const headerDiv = document.createElement('div');
            headerDiv.className = 'p-6 border-b';
            headerDiv.innerHTML = `
                <h3 class="text-xl font-bold text-red-700">
                    <i class="fas fa-exclamation-triangle mr-2"></i>
                    MONITORING BARANG HABIS & HAMPIR HABIS
                </h3>
                <p class="text-sm text-gray-500 mt-1">Barang yang memerlukan perhatian khusus</p>
            `;
            mainDiv.appendChild(headerDiv);
            
            // Create content
            const contentDiv = document.createElement('div');
            contentDiv.className = 'p-6';
            
            let contentHTML = '<div class="grid grid-cols-1 lg:grid-cols-2 gap-6">';
            
            // Barang Kosong Section
            if (hasKosong) {
                contentHTML += `
                    <div class="bg-red-50 rounded-lg p-6 border-l-4 border-red-500">
                        <h4 class="font-bold text-red-800 text-lg mb-4">
                            <i class="fas fa-times-circle mr-2"></i>
                            BARANG HABIS (${data.barang_kosong_list.length})
                        </h4>
                        <div class="space-y-3">
                            ${data.barang_kosong_list.map(item => `
                                <div class="flex justify-between items-center p-3 bg-white rounded-lg border border-red-200">
                                    <div>
                                        <div class="font-bold text-red-700">${item.kode_barang}</div>
                                        <div class="text-sm text-gray-600">${item.nama_barang}</div>
                                    </div>
                                    <div class="text-right">
                                        <div class="text-lg font-bold text-red-700">${item.sisa_formatted || item.stok_akhir_formatted || '0,00'}</div>
                                        <div class="text-xs text-gray-500">${item.satuan}</div>
                                    </div>
                                </div>
                            `).join('')}
                        </div>
                        <div class="mt-4 p-3 bg-red-100 rounded-lg">
                            <p class="text-sm text-red-800 font-bold">
                                <i class="fas fa-exclamation-circle mr-1"></i>
                                SEGERA LAKUKAN RESTOCK!
                            </p>
                        </div>
                    </div>
                `;
            } else {
                contentHTML += `
                    <div class="bg-green-50 rounded-lg p-6 border-l-4 border-green-500">
                        <h4 class="font-bold text-green-800 text-lg mb-4">
                            <i class="fas fa-check-circle mr-2"></i>
                            BARANG HABIS (0)
                        </h4>
                        <div class="text-center py-8">
                            <i class="fas fa-check text-4xl text-green-400 mb-3"></i>
                            <p class="text-green-700 font-bold">Tidak ada barang yang habis</p>
                            <p class="text-sm text-green-600 mt-1">Semua stok dalam kondisi baik</p>
                        </div>
                    </div>
                `;
            }
            
            // Barang Hampir Kosong Section
            if (hasHampirKosong) {
                contentHTML += `
                    <div class="bg-yellow-50 rounded-lg p-6 border-l-4 border-yellow-500">
                        <h4 class="font-bold text-yellow-800 text-lg mb-4">
                            <i class="fas fa-exclamation-circle mr-2"></i>
                            BARANG HAMPIR HABIS (${data.barang_hampir_kosong_list.length})
                        </h4>
                        <div class="space-y-3">
                            ${data.barang_hampir_kosong_list.map(item => `
                                <div class="flex justify-between items-center p-3 bg-white rounded-lg border border-yellow-200">
                                    <div>
                                        <div class="font-bold text-yellow-700">${item.kode_barang}</div>
                                        <div class="text-sm text-gray-600">${item.nama_barang}</div>
                                    </div>
                                    <div class="text-right">
                                        <div class="text-lg font-bold text-yellow-700">${item.sisa_formatted || item.stok_akhir_formatted || '0,00'}</div>
                                        <div class="text-xs text-gray-500">${item.satuan}</div>
                                    </div>
                                </div>
                            `).join('')}
                        </div>
                        <div class="mt-4 p-3 bg-yellow-100 rounded-lg">
                            <p class="text-sm text-yellow-800 font-bold">
                                <i class="fas fa-info-circle mr-1"></i>
                                STOK KURANG DARI 10 - SEGERA PERIKSA!
                            </p>
                        </div>
                    </div>
                `;
            } else {
                contentHTML += `
                    <div class="bg-green-50 rounded-lg p-6 border-l-4 border-green-500">
                        <h4 class="font-bold text-green-800 text-lg mb-4">
                            <i class="fas fa-check-circle mr-2"></i>
                            BARANG HAMPIR HABIS (0)
                        </h4>
                        <div class="text-center py-8">
                            <i class="fas fa-check text-4xl text-green-400 mb-3"></i>
                            <p class="text-green-700 font-bold">Tidak ada barang hampir habis</p>
                            <p class="text-sm text-green-600 mt-1">Semua stok dalam kondisi aman</p>
                        </div>
                    </div>
                `;
            }
            
            contentHTML += '</div>';
            contentDiv.innerHTML = contentHTML;
            mainDiv.appendChild(contentDiv);
            
            container.appendChild(mainDiv);
        }
        
        async function updateTodayStats() {
            try {
                const response = await fetch(`/api/laporan/harian?tanggal=${today}`);
                const data = await response.json();
                
                const statsDiv = document.getElementById('today-stats');
                statsDiv.innerHTML = `
                    <div class="space-y-3">
                        <div class="flex justify-between items-center">
                            <span class="text-gray-600">Total Transaksi:</span>
                            <span class="font-bold">${data.laporan ? data.laporan.length : 0}</span>
                        </div>
                        <div class="flex justify-between items-center">
                            <span class="text-gray-600">Total Masuk:</span>
                            <span class="font-bold text-green-600">+${data.statistik ? data.statistik.total_masuk_formatted : '0,00'}</span>
                        </div>
                        <div class="flex justify-between items-center">
                            <span class="text-gray-600">Total Keluar:</span>
                            <span class="font-bold text-red-600">-${data.statistik ? data.statistik.total_keluar_formatted : '0,00'}</span>
                        </div>
                        <div class="flex justify-between items-center">
                            <span class="text-gray-600">Total Sisa:</span>
                            <span class="font-bold text-blue-600">${data.statistik ? data.statistik.total_sisa_formatted : '0,00'}</span>
                        </div>
                    </div>
                `;
            } catch (error) {
                console.error('Error updating today stats:', error);
            }
        }
        
        // Export Functions
        function exportLaporanHarian() {
            const tanggal = document.getElementById('laporan-tanggal').value;
            window.open(`/api/laporan/export?type=harian&tanggal=${tanggal}`, '_blank');
            showToast('Membuat file Excel...', 'info');
        }
        
        function exportLaporanMingguan() {
            const startDate = document.getElementById('start-date').value;
            const endDate = document.getElementById('end-date').value;
            window.open(`/api/laporan/export?type=mingguan&start_date=${startDate}&end_date=${endDate}`, '_blank');
            showToast('Membuat file Excel...', 'info');
        }
        
        function exportCurrentLaporan() {
            if (currentReportType === 'harian') {
                exportLaporanHarian();
            } else {
                exportLaporanMingguan();
            }
        }
        
        function printLaporan() {
            window.print();
        }
        
        // Utility Functions
        function searchBarang() {
            const searchTerm = document.getElementById('search-barang').value.toLowerCase();
            const filtered = allBarang.filter(barang => 
                barang.kode_barang.toLowerCase().includes(searchTerm) ||
                barang.nama_barang.toLowerCase().includes(searchTerm)
            );
            
            allBarang = filtered;
            currentBarangPage = 1;
            displayBarangPage();
        }
        
        function showInputStok() {
            setActive(document.querySelector('a[href="#stok"]'));
            document.getElementById('stok-tanggal').focus();
        }
        
        // Format input on blur (add comma if needed)
        document.addEventListener('DOMContentLoaded', function() {
            const inputs = document.querySelectorAll('.input-with-comma');
            inputs.forEach(input => {
                input.addEventListener('blur', function() {
                    const value = this.value.replace(',', '.');
                    const num = parseFloat(value);
                    if (!isNaN(num)) {
                        this.value = formatDecimal(num);
                    }
                });
            });
        });
    </script>
</body>
</html>
"""

@app.route('/')
def index():
    today = datetime.now().strftime("%Y-%m-%d")
    today_date = datetime.now()
    start_week = (today_date - timedelta(days=7)).strftime("%Y-%m-%d")
    end_week = today_date.strftime("%Y-%m-%d")
    
    html_template = HTML_TEMPLATE.replace('${today}', today)\
                                 .replace('${start_week}', start_week)\
                                 .replace('${end_week}', end_week)\
                                 .replace('${db_status}', 'connected' if db is not None else 'disconnected')\
                                 .replace('${Config.AUTO_REFRESH_INTERVAL}', str(Config.AUTO_REFRESH_INTERVAL))
    
    return html_template

# ==================== ERROR HANDLERS ====================
@app.errorhandler(404)
def not_found(error):
    return jsonify({"error": "Endpoint tidak ditemukan"}), 404

@app.errorhandler(405)
def method_not_allowed(error):
    return jsonify({"error": "Method tidak diizinkan"}), 405

@app.errorhandler(500)
def internal_error(error):
    return jsonify({"error": "Terjadi kesalahan internal server"}), 500

# ==================== INISIALISASI ====================
def init_database():
    if db is not None:
        try:
            Barang.init_indexes()
            Stok.init_indexes()
            print("✅ Database dan index telah diinisialisasi")
            
            collections = db.list_collection_names()
            if 'barang' not in collections:
                db.create_collection('barang')
                print("✅ Collection 'barang' dibuat")
            if 'stok' not in collections:
                db.create_collection('stok')
                print("✅ Collection 'stok' dibuat")
                
        except Exception as e:
            print(f"⚠️  Gagal menginisialisasi database: {e}")
    else:
        print("⚠️  Database tidak tersedia, berjalan dalam mode demo")

# ==================== JALANKAN APLIKASI ====================
if __name__ == '__main__':
    app.register_blueprint(api_bp)
    init_database()
    
    print("=" * 80)
    print("🚀 STOCKMASTER MBG - SISTEM MANAJEMEN STOK KUMULATIF")
    print("=" * 80)
    print(f"📊 Mode: {'Development' if app.config['DEBUG'] else 'Production'}")
    print(f"🗄️  Database: {'Terhubung ✓' if db is not None else 'Tidak terhubung (Demo Mode)'}")
    print(f"📈 Threshold: Kosong={Config.EMPTY_STOCK_THRESHOLD}, Hampir Kosong={Config.LOW_STOCK_THRESHOLD}")
    print(f"🔄 Auto-refresh: {Config.AUTO_REFRESH_INTERVAL} detik")
    print(f"🌐 Frontend: http://localhost:5000")
    print("=" * 80)
    print("✨ PERBAIKAN YANG DILAKUKAN:")
    print("  1. ✅ Input desimal dengan koma (1,5 kg dll)")
    print("  2. ✅ Tabel khusus barang habis/hampir habis")
    print("  3. ✅ Auto-refresh real-time setiap 30 detik")
    print("  4. ✅ Format angka dengan pemisah ribuan")
    print("  5. ✅ Validasi input dengan koma desimal")
    print("  6. ✅ UI dengan notifikasi auto-refresh")
    print("=" * 80)
    
    try:
        app.run(host='0.0.0.0', port=5000, debug=app.config['DEBUG'])
    except KeyboardInterrupt:
        print("\n👋 Aplikasi dihentikan")
        if mongo_conn:
            mongo_conn.close()
        sys.exit(0)