Trong app.py:
from flask import Flask, render_template, request, jsonify, redirect, url_for, session, flash, send_file, current_app, abort, Response, stream_with_context, make_response, send_from_directory
from flask_login import LoginManager, UserMixin, login_user, logout_user, login_required, current_user
from flask_bcrypt import Bcrypt
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import or_, text, func, distinct, extract, and_, cast, String, event
from sqlalchemy.orm import joinedload, contains_eager
from sqlalchemy.exc import SQLAlchemyError
from sqlalchemy.dialects import mysql
from sqlalchemy.orm.attributes import flag_modified
from extensions import db, bcrypt, login_manager
from urllib.parse import urlparse
from datetime import datetime, timedelta, date, timezone
from dateutil.relativedelta import relativedelta
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from io import BytesIO
from functools import wraps
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import PatternFill, Alignment, Font, Border, Side
from openpyxl.comments import Comment
from flask_session import Session
from textwrap import dedent
import threading 
import openpyxl
import pytz
import platform
import re
import os
from pathlib import Path
import traceback
import calendar
import pandas as pd
import numpy as np
import math
import subprocess
import zipfile
import socket
import random
from docx import Document
from docxtpl import DocxTemplate
import io, csv
# --- IMPORT THÊM ĐỂ PDF FONT TIẾNG VIỆT ---
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from collections import defaultdict
from weasyprint import HTML
from lunar_vn import LunarDate
import hashlib
import base64
import json
from cryptography import x509
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.asymmetric import padding
from cryptography.hazmat.backends import default_backend
from cryptography.x509 import load_pem_x509_certificate

# Nạp biến môi trường từ .env ngay sớm để các bước kiểm tra / module khởi động sau đó có thể sử dụng ngay
BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env") #load_dotenv()

PASSWORD_EXPIRY_DAYS = 60 # Định nghĩa số ngày bắt buộc phải đổi mật khẩu định kỳ (ví dụ: 60 ngày)

# ----------------------------------------------------------------------
# KHỞI TẠO FLASK APP VÀ CẤU HÌNH
# ----------------------------------------------------------------------
app = Flask(__name__)

# Cấu hình môi trường và SECRET_KEY từ biến môi trường (.env)
env_name = os.environ.get("FLASK_ENV", "development").strip().lower()
is_prod = env_name == "production"

secret_key = (os.environ.get("SECRET_KEY") or "").strip()
if not secret_key:
    if is_prod:
        raise RuntimeError("Thiếu biến môi trường SECRET_KEY khi chạy production!")
    secret_key = "5EyqhWlrSUEScH20Pd3XVWsnCuKp2SUK0s2avCd4eWph8cvAFtLUuQSs3Ta9tXclFtvrUJwU7APFkvGzAaT39nPOqOi5MgkgXCn97J76MsDBefySBQ5FeyjV87KxMq2X8kulhevUEu2NXCcBZrXL82n1NmENUL8W8uNwBDlE2vRl9W6sGqaeww8ye23odyWVOrH8Gl"
    
app.config['SECRET_KEY'] = secret_key

app.config['SQLALCHEMY_DATABASE_URI'] = os.environ.get('DATABASE_URL')
app.config['SQLALCHEMY_BINDS'] = {
    'db_bc48': os.getenv("SQLALCHEMY_BINDS_BC48"),
    'db_forum': os.getenv("SQLALCHEMY_BINDS_FORUM")
}

# Quan trọng: Thêm option này để SQLAlchemy cho phép nạp file local
app.config['SQLALCHEMY_ENGINE_OPTIONS'] = {
    "connect_args": {
        "local_infile": True
    },
    "pool_recycle": 280, # Dọn dẹp kết nối Sleep như đã thấy trên Navicat
    "pool_pre_ping": True
}
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['PERMANENT_SESSION_LIFETIME'] = timedelta(minutes=30)

app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["SESSION_COOKIE_SECURE"] = os.environ.get("SESSION_COOKIE_SECURE", "true").lower() in ("1", "true", "yes", "on")

# Cấu hình thư mục tạm và thư mục lưu trữ file upload
app.config['CUSTOM_TEMP_DIR'] = 'static/temp_uploads'
if not os.path.exists(app.config['CUSTOM_TEMP_DIR']):
    os.makedirs(app.config['CUSTOM_TEMP_DIR'], exist_ok=True)

app.config['UPLOAD_FOLDER'] = 'static/uploads'
app.config['UPLOAD_FOLDER_MAU'] = os.path.join('static', 'uploads', 'mau_bieu')
app.config['BASE_DIR'] = os.path.abspath(os.path.dirname(__file__))
UPLOAD_FOLDER_FILE_MAU = 'static/uploads/file_mau'

ALLOWED_EXTENSIONS = {'doc', 'docx', 'pdf', 'xls', 'xlsx', 'png', 'jpg', 'jpeg'}

app.config['UPLOAD_FOLDER_FILE_MAU'] = UPLOAD_FOLDER_FILE_MAU
app.config['MAX_CONTENT_LENGTH'] = 500 * 1024 * 1024
if not os.path.exists(app.config['UPLOAD_FOLDER_FILE_MAU']):
    os.makedirs(app.config['UPLOAD_FOLDER_FILE_MAU'], exist_ok=True)

# Thư mục gốc cho hồ sơ các đơn vị gửi lên
UPLOAD_FOLDER_HO_SO = 'static/uploads/ho_so_khen_thuong'
app.config['UPLOAD_FOLDER_HO_SO'] = UPLOAD_FOLDER_HO_SO
if not os.path.exists(app.config['UPLOAD_FOLDER_HO_SO']):
    os.makedirs(app.config['UPLOAD_FOLDER_HO_SO'], exist_ok=True)

# Cấu hình thư mục lưu tệp Quyết định đính kèm
UPLOAD_V1_FOLDER = os.path.join(app.root_path, 'static', 'uploads', 'quyet_dinh_v1')
os.makedirs(UPLOAD_V1_FOLDER, exist_ok=True)

# Cấu hình thư mục chứa dữ liệu ChromaDB; Mô hình Embedding mặc định: ChromaDB sử dụng mô hình all-MiniLM-L6-v2. Mô hình này chạy nhẹ và xử lý tốt trên CPU mà không cần card đồ họa rời (GPU).
app.config['CHROMA_DB_DIR'] = os.path.join(app.root_path, 'chroma_db_data')
if not os.path.exists(app.config['CHROMA_DB_DIR']):
    os.makedirs(app.config['CHROMA_DB_DIR'], exist_ok=True)

db.init_app(app)
bcrypt.init_app(app)
login_manager.init_app(app)

################################################################################################
# logic giữa app.py (điều hướng) và bc48.py (xử lý dữ liệu/engine) app.py đóng vai trò Controller/Router (nhận request, kiểm tra quyền bằng Decorator, điều hướng và render giao diện HTML)
# bc48.py đóng vai trò Service/Engine Layer (nằm trong thư mục modules, chuyên trách xử lý logic nghiệp vụ, xử lý dữ liệu nặng và tương tác trực tiếp với Database) --- Rà soát, báo cáo dữ liệu điện tử (CTR; DWT; EFT; PTR) ---
################################################################################################
from modules import (
    bc48, forum, phan_cong_cong_tac, trogiup, danh_muc_du_lieu,
    website_management, khai_bao_cts, cong_viec, thong_ke_dmst, thu_thap_tt, 
    thong_tin_may_tram,
    mysql_events
    )
# Module Thu thập & Thống kê kết quả thực hiện Đổi mới sáng tạo & Chuyển đổi số (ĐMST & CĐS)
from models import (
    DonVi, DonXinNghi, PhongBan, ThongTinNguoiLaoDong, User, 
    UserMenuPermission, UserUnitPermission, LinhVuc, DanhMucDuLieu, 
    DinhDangTapTin, WebsiteCanThiet, LoaiNghiepVuCTS, YeuCauChungThuSo,
    CongViecDMST, ChiTieuDMSTQuy, 
    ThuThapThongTin, HeThongThongTin,
    ClientSystemReport
)

# --- 7. Các khởi tạo khác ---
login_manager.login_view = 'login' # Trang đăng nhập của bạn
login_manager.login_message = "Vui lòng đăng nhập để tiếp tục."
# Múi giờ Hà Nội
HANOI_TZ = pytz.timezone('Asia/Ho_Chi_Minh')

# Định nghĩa thư mục lưu trữ session
session_dir = os.path.join(BASE_DIR, 'flask_session_data')
os.makedirs(session_dir, exist_ok=True)
# Cấu hình Session dùng FileSystem
app.config['SESSION_TYPE'] = 'filesystem'
app.config['SESSION_FILE_DIR'] = session_dir
app.config['SESSION_PERMANENT'] = True
app.config['SESSION_USE_SIGNER'] = True
app.config['SESSION_KEY_PREFIX'] = 'session:'
# Kiểm tra lại SECRET_KEY ngay trước khi khởi tạo Flask-Session để bắt sớm nếu bị ghi đè rỗng
if not app.config.get("SECRET_KEY"):
    raise RuntimeError("app.config['SECRET_KEY'] đang rỗng trước khi khởi tạo Flask-Session!")
Session(app) # Khởi tạo Session

app.config['SMTP_CONFIG'] = {
    'server': os.environ.get('MAIL_SERVER'),
    'port': os.environ.get('MAIL_PORT'),
    'email': os.environ.get('MAIL_USERNAME'),
    'password': os.environ.get('MAIL_PASSWORD'),
    'use_tls': os.environ.get('MAIL_USE_TLS') == 'True'
}

################################################################################################
# Đăng ký Blueprint vào Flask App
################################################################################################
app.register_blueprint(forum.forum_bp)
app.register_blueprint(phan_cong_cong_tac.phan_cong_bp)
app.register_blueprint(trogiup.trogiup_bp)
app.register_blueprint(danh_muc_du_lieu.danh_muc_bp)
app.register_blueprint(website_management.website_bp)
app.register_blueprint(khai_bao_cts.cts_bp)  # <--- ĐĂNG KÝ BLUEPRINT KHAI BÁO CTS 
app.register_blueprint(cong_viec.cong_viec_bp)  # <--- BỔ SUNG BLUEPRINT CÔNG VIỆC 
app.register_blueprint(thong_ke_dmst.dmst_bp)  # <--- ĐĂNG KÝ BLUEPRINT THỐNG KÊ ĐMST
app.register_blueprint(thu_thap_tt.thu_thap_bp) # <--- Đăng ký Blueprint cho modules Thu thập thông tin
app.register_blueprint(thong_tin_may_tram.may_tram_bp) # <--- THÔNG TIN MÁY TRẠM WINDOWS
app.register_blueprint(mysql_events.mysql_events_bp)  # <--- XEM EVENTS SẼ CHẠY TRONG 6h, SẮP XẾP THỨ TỰ THỰC THI; Quyền truy cập INFORMATION_SCHEMA.EVENTS


@app.errorhandler(404)
def page_not_found(e):
    # Trả về giao diện 404.html kèm HTTP status code là 404
    return render_template('404.html'), 404

################################################################################################################################################
# Thực hiện nạp file TXT (do CoreBanking) trả ra hàng ngày
################################################################################################################################################
@app.route('/bc48_import', methods=['POST'])
@login_required
@admin_or_user_sd_bc48 # Chỉ Admin và nhân viên trong danh sách allowed_users mới sử dụng bc48
def import_bc48_files():
    if 'files[]' not in request.files:
        return jsonify({"error": "Không tìm thấy file"}), 400

    # 1. Lấy tên người dùng đang đăng nhập để ghi log vào bảng log_import_errors khi TXT có sai khác giữa số dòng thực tế và số dòng khai báo tại dòng 1
    # Nếu hệ thống của bạn dùng trường khác (như fullname), hãy thay đổi tương ứng
    # Lấy trực tiếp từ cột ma_nhan_vien của model User
    user_performing_upload = f"{current_user.ma_nhan_vien} - {current_user.fullname}"
    
    # Lấy danh sách file từ form
    files = request.files.getlist('files[]')
    files_data = []

    for f in files:
        # Chuyển tên file về chữ thường trước khi kiểm tra đuôi
        if f.filename.lower().endswith('.txt'):
            # Đọc nội dung file
            content = f.read() 
            if content:
                # Quan trọng: Truyền filename và content (dưới dạng bytes hoặc string)
                # để bc48.py có thể xử lý nhiều lần (check Bước 0 và nạp data)
                files_data.append((f.filename, content))

    if not files_data:
        return jsonify({"error": "Vui lòng chọn ít nhất một file .TXT hợp lệ"}), 400

    # Ép Flask trả về response ngay, sử dụng stream_with_context, không đợi đệm
    def generate():
        # Gọi hàm xử lý từ bc48.py. 
        # Đảm bảo hàm này trong bc48.py đã có logic yield json.dumps({"status": "check", ...})
        # 2. Truyền thêm tham số current_user_name vào hàm xử lý ở bc48.py
        # Tham số này sẽ được hàm bên bc48.py dùng để ghi vào bảng log_import_errors
        for chunk in bc48.process_import_files(db, files_data, current_user_name=user_performing_upload):
            yield chunk

    response = Response(stream_with_context(generate()), mimetype='text/event-stream')
    response.headers['X-Accel-Buffering'] = 'no'
    response.headers['Cache-Control'] = 'no-cache'
    return response

############################################################################################################################################################
# 
############################################################################################################################################################
Trong bc48.py:
from extensions import db

from flask import Blueprint, current_app, Response, send_file, flash, redirect, url_for, request, make_response, stream_with_context, jsonify, render_template
from flask_login import current_user, login_required

from pathlib import Path
from datetime import datetime
from sqlalchemy import text
from dateutil.relativedelta import relativedelta
from textwrap import dedent
import os, io, csv, time, shutil, traceback
import re
import pandas as pd
import numpy as np
import tempfile
import json
import pymysql
import uuid
import gc
import zipfile
import string
import secrets 
import pyzipper
import math
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
import smtplib
from email.message import EmailMessage
from decimal import Decimal
from io import BytesIO

# --- CẤU TRÚC CỘT file TXT ---
FILE_STRUCTURES = {
    "CTR": [("macn", "TEXT"), ("thoidiem", "TEXT"), ("loaigd", "TEXT"), ("magd", "TEXT"), ("loaitien", "TEXT"), ("sotien", "TEXT"), ("quydoi", "TEXT"), ("lydomucdich", "TEXT"), ("kieukh", "TEXT"), ("tenkh", "TEXT"), ("ten_eng", "TEXT"), ("quoctich", "TEXT"), ("diachitt", "TEXT"), ("noioht", "TEXT"), ("ngaysinh", "TEXT"), ("loaigto", "TEXT"), ("sogt", "TEXT"), ("sothithuc", "TEXT"), ("so_dt", "TEXT"), ("lq_kieukh", "TEXT"), ("lq_tenkh", "TEXT"), ("lq_tenta", "TEXT"), ("lq_quoctich", "TEXT"), ("lq_diachitt", "TEXT"), ("lq_noioht", "TEXT"), ("lq_ngaysinh", "TEXT"), ("lq_loaigto", "TEXT"), ("lq_sogto", "TEXT"), ("lq_sothithuc", "TEXT"), ("lq_so_dt", "TEXT"), ("bd_manh", "TEXT"), ("bd_sotk", "TEXT"), ("bd_tentk", "TEXT"), ("bd_loaitientk", "TEXT"), ("bd_ngaymotk", "TEXT"), ("bq_loaitk", "TEXT"), ("bd_status_tk", "TEXT")],
    "DWT": [("macn", "TEXT"), ("thoidiem", "TEXT"), ("loaigd", "TEXT"), ("kenhct", "TEXT"), ("magd", "TEXT"), ("thamchieu", "TEXT"), ("loaitien", "TEXT"), ("sotien", "TEXT"), ("quydoi", "TEXT"), ("lydomucdich", "TEXT"), ("kieukh", "TEXT"), ("tenkh", "TEXT"), ("ten_ta", "TEXT"), ("quoctich", "TEXT"), ("diachitt", "TEXT"), ("noioht", "TEXT"), ("ngaysinh", "TEXT"), ("loaigt", "TEXT"), ("sogt", "TEXT"), ("so_thithuc", "TEXT"), ("sodt", "TEXT"), ("ma_nh", "TEXT"), ("sotk", "TEXT"), ("tentk", "TEXT"), ("loaitientk", "TEXT"), ("ngaymotk", "TEXT"), ("loaitk", "TEXT"), ("status_tk", "TEXT"), ("lq_manh", "TEXT"), ("lq_macn", "TEXT"), ("lq_sotk", "TEXT"), ("lq_tentk", "TEXT"), ("lq_loaigt", "TEXT"), ("lq_sogt", "TEXT"), ("lq_tenkh", "TEXT")],
    "EFT": [("macn", "TEXT"), ("loaigd", "TEXT"), ("kenhct", "TEXT"), ("thoidiem", "TEXT"), ("magd", "TEXT"), ("thamchieu", "TEXT"), ("loaitien", "TEXT"), ("sotien", "TEXT"), ("quydoi", "TEXT"), ("lydomucdich", "TEXT"), ("kieukh", "TEXT"), ("tenkh", "TEXT"), ("ten_ta", "TEXT"), ("quoctich", "TEXT"), ("diachitt", "TEXT"), ("noiott", "TEXT"), ("ngaysinh", "TEXT"), ("loaigt", "TEXT"), ("sogt", "TEXT"), ("so_thithuc", "TEXT"), ("sodt", "TEXT"), ("ma_nh", "TEXT"), ("sotk", "TEXT"), ("tentk", "TEXT"), ("loaitientk", "TEXT"), ("ngaymotk", "TEXT"), ("loaitk", "TEXT"), ("status_tk", "TEXT"), ("td_manh", "TEXT"), ("td_ma_sw", "TEXT"), ("td_ten", "TEXT"), ("td_diachi", "TEXT"), ("td_tinh", "TEXT"), ("td_quocgia", "TEXT"), ("doiung_matc", "TEXT"), ("doiung_tentc", "TEXT"), ("doiung_diachi", "TEXT"), ("doiung_tinh", "TEXT"), ("doiung_quocgia", "TEXT"), ("khdu_tenkh", "TEXT"), ("khdu_ngaysinh", "TEXT"), ("khdu_sogiayto", "TEXT"), ("khdu_diachi", "TEXT"), ("khdu_quocgia", "TEXT"), ("khdu_sotk", "TEXT"), ("khdu_tentk", "TEXT")],
    "PTR": [("macn", "TEXT"), ("magd", "TEXT"), ("thoidiem", "TEXT"), ("kyhieumb", "TEXT"), ("loaihanghoa", "TEXT"), ("soluong_donvi", "TEXT"), ("loaitien", "TEXT"), ("sotien", "TEXT"), ("quydoi", "TEXT"), ("lydomucdich", "TEXT"), ("diadiem", "TEXT"), ("kieukh", "TEXT"), ("tenkh", "TEXT"), ("ten_ta", "TEXT"), ("quoctich", "TEXT"), ("diachitt", "TEXT"), ("noioht", "TEXT"), ("ngaysinh", "TEXT"), ("loaigt", "TEXT"), ("sogt", "TEXT"), ("so_thithuc", "TEXT"), ("sodt", "TEXT"), ("bc_macn", "TEXT"), ("bc_tentc", "TEXT"), ("bc_tenta", "TEXT"), ("bc_quocgia", "TEXT"), ("bc_diachi", "TEXT"), ("bc_loaigiayto", "TEXT"), ("bc_sogt", "TEXT"), ("bc_sodt", "TEXT")]
}

# --- HÀM LẤY ENGINE CHO BC48 --- # hàm get_bc48_engine(db) trả về một đối tượng SQLAlchemy Engine được cấu hình đa CSDL (Multiple Binds) trong Flask-SQLAlchemy
def get_bc48_engine(target_db=None):
    """
    Trả về SQLAlchemy Engine cho bind 'db_bc48'.
    Mặc định lấy từ instance `db` đã được init_app.
    """
    active_db = target_db or db
    try:
        # Thử cú pháp cho Flask-SQLAlchemy 3.x
        return active_db.get_engine(bind_key='db_bc48')
    except TypeError:
        # Fallback cho Flask-SQLAlchemy 2.x trở xuống
        return active_db.get_engine(bind='db_bc48')

################################################################################################################################################
# Thực hiện nạp file TXT (do CoreBanking) trả ra hàng ngày
################################################################################################################################################
def validate_filename(filename):
    # Hàm kiểm tra định dạng tên file trước khi nạp dữ liệu vào db bc48
    # Định dạng tên file: 12345678_yyyymmdd_CTR/DWT/EFT/PTR_GLD/GLA/GBS_001.TXT
    # Regex: mã_ngân_hàng(8) _ ngày(8) _ loại(CTR/DWT/EFT/PTR) _ hình_thức(GLD/GLA/GBS) _ stt(3) .TXT
    """Trả về (True, None) nếu hợp lệ, (False, error_detail) nếu lỗi."""
    fn_upper = filename.upper()
    if not fn_upper.endswith('.TXT'):
        return False, "RE2_loi_chi_tiet_6: File phải có đuôi .TXT"

    # Tách tên file (loại bỏ đuôi .TXT trước khi split)
    parts = fn_upper.replace('.TXT', '').split('_')
    if len(parts) != 5:
        return False, f"RE2_loi_chi_tiet_0: Cấu trúc tên file sai (yêu cầu 5 phần (ko tính TXT), nhận được {len(parts)})."
    
    ma_nh, ngay_bc, loai_bc, hinh_thuc, stt = parts
    
    if ma_nh != "12345678":
        return False, f"RE2_loi_chi_tiet_1: Mã ngân hàng {ma_nh} không hợp lệ."
    if not re.match(r'^\d{8}$', ngay_bc):
        return False, "RE2_loi_chi_tiet_2: Ngày báo cáo sai định dạng yyyymmdd."
    try:
        # datetime.strptime sẽ ném ra ValueError nếu ngày không tồn tại (ví dụ: 20260230)
        datetime.strptime(ngay_bc, "%Y%m%d")
    except ValueError:
        return False, f"RE2_loi_chi_tiet_2: Ngày báo cáo '{ngay_bc}' không tồn tại trên lịch."
    
    if loai_bc not in ["CTR", "DWT", "EFT", "PTR"]:
        return False, f"RE2_loi_chi_tiet_3: Loại báo cáo {loai_bc} không hợp lệ."
    if hinh_thuc not in ["GLD", "GLA", "GBS"]:
        return False, f"RE2_loi_chi_tiet_4: Hình thức gửi {hinh_thuc} không hợp lệ."
    if not re.match(r'^\d{3}$', stt):
        return False, f"RE2_loi_chi_tiet_5: STT {stt} phải là 3 chữ số."
        
    return True, None

def run_post_import_logic_check(engine, table_name, target_month, filename):
    """
    Kiểm tra logic ngày tháng sau khi import TXT:
    - thoidiem phải khớp với tháng của bảng (LEFT(thoidiem, 6) == target_month)
    - thoidiem phải khớp với tên file
    Khi có sai logic thì đơn vị xử lý: QLDL
    """
    # Trích xuất ngày từ cột ten_file_goc để đối chiếu (ví dụ: 20260520)
    file_date = filename.split('_')[1] 
    
    query = text(f"""
        INSERT IGNORE INTO log_loi_logic_ngay_thang 
        (table_name, thoidiem_loi, ten_file_loi, error_message)
        SELECT :tbl, thoidiem, ten_file_goc, 
               CASE 
                   WHEN LEFT(thoidiem, 6) <> :m THEN 'thoidiem khong thuoc thang bao cao (TXT dung ky bao cao)'
                   WHEN LEFT(thoidiem, 8) <> :f_date THEN 'thoidiem khong khop voi ngay trong ten file (TXT khop ngay phat sinh)'
                   WHEN LEFT(ten_file_goc, 15) NOT LIKE CONCAT('%', :m, '%') THEN 'File khong thuoc thang bao cao'
                   ELSE 'Loi logic ngay thang khong xac dinh'
               END
        FROM `{table_name}`
        WHERE LEFT(thoidiem, 6) <> :m 
           OR LEFT(thoidiem, 8) <> :f_date
           OR ten_file_goc NOT LIKE CONCAT('%', :m, '%')
    """)
    
    with engine.begin() as conn:
        conn.execute(query, {
            "tbl": table_name, 
            "m": target_month,
            "f_date": file_date
        })

def process_import_files(db, files_data, current_user_name="Hệ thống"):
    print(f"\n>>> [DEBUG] BẮT ĐẦU TIẾN TRÌNH: {len(files_data)} file", flush=True)
    engine = get_bc48_engine(db)
    
    for filename, raw_content in files_data:
        # --- BƯỚC 1: Kiểm tra tên file (Lỗi RE2) ---
        is_valid, error_detail = validate_filename(filename)
        if not is_valid:
            # Ghi lỗi RE2 vào log_import_errors
            try:
                with engine.begin() as log_conn:
                    log_conn.execute(text("""
                        INSERT INTO `log_import_errors` 
                        (file_name, ma_loi_bc48, header_content, user_import, status) 
                        VALUES (:fn, 'RE2', :err, :user, 'Chờ xử lý')
                    """), {"fn": filename, "err": error_detail, "user": current_user_name})
            except Exception as le:
                print(f"Lỗi ghi log RE2: {le}")
            
            yield f"data: {json.dumps({'status': 'error', 'msg': error_detail})}\n\n"
            continue

        # --- NẾU TÊN FILE TXT HỢP LỆ, BÓC TÁCH THÔNG TIN TỪ TÊN FILE ---
        parts = filename.upper().replace('.TXT', '').split('_')
        file_ma_nh = parts[0]     # Mã ngân hàng 8 số từ tên file
        file_date_full = parts[1] # yyyymmdd từ tên file
        prefix = parts[2]         # CTR/DWT/EFT/PTR Loại file TXT
        file_hinh_thuc = parts[3] # GLD/GLA/GBS từ tên file
        file_stt = parts[4]       # STT từ tên file
        
        table_name = f"{prefix.lower()}_{file_date_full[:6]}"

        current_structure = FILE_STRUCTURES.get(prefix)
        if not current_structure: 
            yield f"data: {json.dumps({'status': 'error', 'msg': f'Không tìm thấy cấu trúc cho tiền tố {prefix}'})}\n\n"
            continue

        # Xác định vị trí cột 'macn' trong body để phục vụ dọn dẹp dữ liệu trùng
        try:
            macn_col_idx = [idx for idx, col in enumerate(current_structure) if col[0].lower() == 'macn'][0]
        except IndexError:
            yield f"data: {json.dumps({'status': 'error', 'msg': f'Cấu trúc file {prefix} thiếu cột macn'})}\n\n"
            continue
        
        try:
            # 2. Giải mã nội dung file bằng cơ chế thử sai encoding
            content = None
            for encoding in ['utf-8-sig', 'utf-16', 'utf-8', 'latin-1']:
                try:
                    content = raw_content.decode(encoding)
                    break
                except: 
                    continue
            
            if content is None:
                yield f"data: {json.dumps({'status': 'error', 'msg': f'Không thể đọc file {filename}'})}\n\n"
                continue

            # Thu thập các dòng thực tế
            all_lines_raw = [l for l in content.splitlines() if l.strip()]
            if not all_lines_raw: 
                yield f"data: {json.dumps({'status': 'error', 'msg': f'File {filename} trống rỗng không có dữ liệu'})}\n\n"
                continue

            # --- BƯỚC 2: KIỂM TRA DÒNG TIÊU ĐỀ (Lỗi RE3) ---
            header_line_raw = all_lines_raw[0]
            re3_error = None

            # Kiểm tra khoảng trắng ở rìa dòng tiêu đề
            if header_line_raw.startswith(' ') or header_line_raw.endswith(' '):
                re3_error = "Dòng tiêu đề không được bắt đầu hoặc kết thúc bằng khoảng trắng."
            
            # Kiểm tra số lượng phần tử phân tách bởi dấu #
            header_parts = header_line_raw.split('#')
            if re3_error is None and len(header_parts) != 6:
                re3_error = f"Dòng tiêu đề phải có đúng 6 phần phân tách bằng dấu # (nhận được {len(header_parts)})."
            
            if re3_error:
                try:
                    with engine.begin() as log_conn:
                        log_conn.execute(text("""
                            INSERT INTO `log_import_errors` 
                            (file_name, ma_loi_bc48, header_content, user_import, status) 
                            VALUES (:fn, 'RE3', :head, :user, 'Chờ xử lý')
                        """), {"fn": filename, "head": header_line_raw, "user": current_user_name})
                except Exception as le: 
                    print(f"Lỗi ghi log RE3: {le}")
                yield f"data: {json.dumps({'status': 'error', 'msg': f'Lỗi RE3 tại file {filename}: {re3_error}'})}\n\n"
                continue

            # --- BƯỚC 2B: KIỂM TRA ĐỐI CHIẾU TIÊU ĐỀ VỚI TÊN FILE (Lỗi RE6) ---
            header_line = header_line_raw.strip()
            header_macn = header_parts[0].strip().upper() 
            header_date = header_parts[1].strip()         
            header_loai_bc = header_parts[2].strip().upper()
            header_hinh_thuc = header_parts[3].strip().upper()
            header_stt = header_parts[4].strip()

            re6_details = []
            if header_macn != file_ma_nh:
                re6_details.append(f"Mã NH lệch ({file_ma_nh} vs {header_macn})")
            if header_loai_bc != prefix:
                re6_details.append(f"Loại BC lệch ({prefix} vs {header_loai_bc})")
            if header_hinh_thuc != file_hinh_thuc:
                re6_details.append(f"Hình thức lệch ({file_hinh_thuc} vs {header_hinh_thuc})")
            if header_stt != file_stt:
                re6_details.append(f"STT lệch ({file_stt} vs {header_stt})")
                
            if re6_details:
                re6_msg = "Tên file và dòng tiêu đề không trùng khớp: " + ", ".join(re6_details)
                try:
                    with engine.begin() as log_conn:
                        log_conn.execute(text("""
                            INSERT INTO `log_import_errors` 
                            (file_name, ma_loi_bc48, header_content, user_import, status) 
                            VALUES (:fn, 'RE6', :head, :user, 'Chờ xử lý')
                        """), {"fn": filename, "head": f"LỖI RE6: {re6_msg} | Header gốc: {header_line}", "user": current_user_name})
                except Exception as le: 
                    print(f"Lỗi ghi log RE6: {le}")
                yield f"data: {json.dumps({'status': 'error', 'msg': f'Lỗi RE6 tại file {filename}: {re6_msg}'})}\n\n"
                continue 
            
            # Đọc số lượng dòng được khai báo từ cột thứ 6 của dòng tiêu đề
            raw_qty = "".join(filter(str.isdigit, header_parts[5].strip()))
            declared_rows = int(raw_qty) if raw_qty else 0

            data_lines = all_lines_raw[1:]
            actual_rows = len(data_lines)

            # Kiểm tra lỗi RE4 (Sai lệch số dòng) và RF3 (Sai lệch ngày báo cáo)
            error_code = None
            if declared_rows != actual_rows:
                error_code = "RE4" 
            elif header_date != file_date_full:
                error_code = "RF3" 
            
            if error_code:
                try:
                    with engine.begin() as log_conn:
                        log_conn.execute(text("""
                            INSERT INTO `log_import_errors` 
                            (file_name, ma_loi_bc48, header_content, declared_rows, actual_rows, user_import)
                            VALUES (:fn, :code, :head, :decl, :act, :user)
                        """), {
                            "fn": filename, "code": error_code, "head": header_line, 
                            "decl": declared_rows, "act": actual_rows, "user": current_user_name
                        })
                except Exception as le: 
                    print(f"Lỗi ghi log RE4/RF3: {le}")

            # --- BƯỚC 3: XỬ LÝ CHỐNG LẶP THEO MÃ CHI NHÁNH (Diện rộng) VÀ RÀ SOÁT LỖI NGHIỆP VỤ ---
            unique_macns = set()
            cleaned_data_lines = []
            dwt_business_errors = [] # Mảng chứa chi tiết các dòng vi phạm lỗi nghiệp vụ L01 của DWT (L01 trong bảng dm_ma_loi_bc48)

            # 🟢 [BỔ SUNG RÀ SOÁT]: Định vị chỉ số cột phục vụ kiểm tra điều kiện nghiệp vụ L01 đối với file DWT
            idx_loaigd = idx_lq_sotk = idx_lq_tentk = idx_lq_sogt = idx_lq_tenkh = None
            if prefix == "DWT":
                try:
                    idx_loaigd = [idx for idx, col in enumerate(current_structure) if col[0].lower() == 'loaigd'][0]
                    idx_lq_sotk = [idx for idx, col in enumerate(current_structure) if col[0].lower() == 'lq_sotk'][0]
                    idx_lq_tentk = [idx for idx, col in enumerate(current_structure) if col[0].lower() == 'lq_tentk'][0]
                    idx_lq_sogt = [idx for idx, col in enumerate(current_structure) if col[0].lower() == 'lq_sogt'][0]
                    idx_lq_tenkh = [idx for idx, col in enumerate(current_structure) if col[0].lower() == 'lq_tenkh'][0]
                except IndexError:
                    print(f">>> [WARNING] File {filename}: Không tìm thấy đầy đủ các cột nghiệp vụ liên quan DWT.", flush=True)

            # Đọc, phân tách nội dung chi tiết bằng dấu # và làm sạch khoảng trắng
            for line_idx, line in enumerate(data_lines, start=2): # Dòng 2 trở đi (sau header)
                f = line.strip().split('#')
                f_cleaned = [item.strip() for item in f] 
                cleaned_data_lines.append(f_cleaned)

                if len(f_cleaned) > macn_col_idx:
                    val = f_cleaned[macn_col_idx]
                    if val: 
                        unique_macns.add(val)

                # 🟢 [BỔ SUNG RÀ SOÁT LỖI L01]: Kiểm tra quy định nghiệp vụ DWT mã C305, C306
                if prefix == "DWT" and all(v is not None for v in [idx_loaigd, idx_lq_sotk, idx_lq_tentk, idx_lq_sogt, idx_lq_tenkh]):
                    ma_nv = f_cleaned[idx_loaigd] if len(f_cleaned) > idx_loaigd else ""
                    if ma_nv in ["C305", "C306"]:
                        val_lq_sotk = f_cleaned[idx_lq_sotk] if len(f_cleaned) > idx_lq_sotk else ""
                        val_lq_tentk = f_cleaned[idx_lq_tentk] if len(f_cleaned) > idx_lq_tentk else ""
                        val_lq_sogt = f_cleaned[idx_lq_sogt] if len(f_cleaned) > idx_lq_sogt else ""
                        val_lq_tenkh = f_cleaned[idx_lq_tenkh] if len(f_cleaned) > idx_lq_tenkh else ""

                        row_errs = []
                        # Cặp 1: F4.3 (lq_sotk) và F4.4 (lq_tentk) đồng thời phải có giá trị
                        if not val_lq_sotk or not val_lq_tentk:
                            row_errs.append("Cặp F4.3 (lq_sotk) và F4.4 (lq_tentk) bắt buộc phải đồng thời có giá trị")
                        
                        # Cặp 2: F4.6 (lq_sogt) và F4.7 (lq_tenkh) đồng thời phải có giá trị
                        if not val_lq_sogt or not val_lq_tenkh:
                            row_errs.append("Cặp F4.6 (lq_sogt) và F4.7 (lq_tenkh) bắt buộc phải đồng thời có giá trị")

                        if row_errs:
                            err_msg = f"Dòng {line_idx} (Mã nghiệp vụ {ma_nv}): " + "; ".join(row_errs)
                            dwt_business_errors.append(err_msg)

            # Truy vấn quét danh mục các chi nhánh liên đới từ bảng don_vi
            if header_macn:
                unique_macns.add(header_macn)
                try:
                    with engine.begin() as conn_dv:
                        query_dv = text("""
                            SELECT DISTINCT TRIM(`MaNH8so_moi`) as macn_con
                            FROM `don_vi`
                            WHERE `ma_hieu_1` = (
                                SELECT `ma_hieu_1` 
                                FROM `don_vi` 
                                WHERE TRIM(`MaNH8so_moi`) = :hm 
                                LIMIT 1
                            ) 
                            AND `MaNH8so_moi` IS NOT NULL 
                            AND `MaNH8so_moi` != '';
                        """)
                        res_dv = conn_dv.execute(query_dv, {"hm": header_macn})
                        for r in res_dv:
                            if r.macn_con:
                                unique_macns.add(r.macn_con)
                    print(f">>> [DEBUG DB] File {filename}: Quét được {len(unique_macns)} chi nhánh liên quan (Mẹ + Con).", flush=True)
                except Exception as edv:
                    print(f">>> [WARNING DB] Lỗi tra cứu liên đới chi nhánh: {edv}.", flush=True)
                    print(f">>> [WARNING DB] Lỗi tra cứu liên đới chi nhánh: {edv}.", flush=True)

            if not unique_macns and header_macn:
                unique_macns.add(header_macn)

            # Phát tín hiệu kiểm tra ban đầu lên giao diện UI
            yield f"data: {json.dumps({'status': 'check', 'filename': filename, 'declared': declared_rows, 'actual': actual_rows, 'error_code': error_code})}\n\n"
            yield f"data: {json.dumps({'status': 'start', 'filename': filename, 'total': actual_rows})}\n\n"
            
            # --- BƯỚC 4: TIẾN TRÌNH THAO TÁC CƠ SỞ DỮ LIỆU ---
            
            # 4A: Đảm bảo bảng tháng tồn tại và tích hợp cả 2 cột ẩn hệ thống ở cuối bảng
            with engine.begin() as conn:
                cols_sql = ", ".join([f"`{c[0]}` TEXT" for c in current_structure])
                create_sql = f"""
                    CREATE TABLE IF NOT EXISTS `{table_name}` (
                        {cols_sql},
                        `ten_file_goc` VARCHAR(150) DEFAULT NULL,
                        `hinh_thuc_file` VARCHAR(10) DEFAULT NULL, 
                        INDEX idx_macn (`macn`(20)),
                        INDEX idx_td (`thoidiem`(10)),
                        INDEX idx_file (`ten_file_goc`(50)),
                        INDEX idx_ht (`hinh_thuc_file`(10)) 
                    ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci
                """
                conn.execute(text(create_sql))

                # Cơ chế Auto-Migration: Kiểm tra và tự động đồng bộ hóa các cột ẩn nếu chạy trên các bảng tháng cũ
                db_cols_res = conn.execute(text(f"SHOW COLUMNS FROM `{table_name}`"))
                existing_cols = {row[0].lower() for row in db_cols_res}
                
                # Kiểm tra & tự động thêm cột `ten_file_goc` nếu bảng cũ chưa có
                if "ten_file_goc" not in existing_cols:
                    conn.execute(text(f"ALTER TABLE `{table_name}` ADD COLUMN `ten_file_goc` VARCHAR(150) DEFAULT NULL"))
                    conn.execute(text(f"ALTER TABLE `{table_name}` ADD INDEX idx_file (`ten_file_goc`(50))"))
                    print(f">>> [Migration] Đã bổ sung cột hệ thống `ten_file_goc` và Index vào bảng {table_name}", flush=True)

                # Kiểm tra & tự động thêm cột `hinh_thuc_file` nếu bảng cũ chưa có
                if "hinh_thuc_file" not in existing_cols:
                    conn.execute(text(f"ALTER TABLE `{table_name}` ADD COLUMN `hinh_thuc_file` VARCHAR(10) DEFAULT NULL"))
                    conn.execute(text(f"ALTER TABLE `{table_name}` ADD INDEX idx_ht (`hinh_thuc_file`(10))"))
                    print(f">>> [Migration] Đã bổ sung cột hệ thống `hinh_thuc_file` và Index vào bảng {table_name}", flush=True)

                # Kiểm tra thêm các cột nghiệp vụ mới nếu cấu trúc FILE_STRUCTURES được thay đổi trong tương lai
                for col_name, col_type in current_structure:
                    if col_name.lower() not in existing_cols:
                        alter_sql = f"ALTER TABLE `{table_name}` ADD COLUMN `{col_name}` TEXT"
                        conn.execute(text(alter_sql))
                        print(f">>> [Migration] Đã bổ sung cột nghiệp vụ mới `{col_name}` vào bảng {table_name}", flush=True)

            with engine.begin() as conn:
                clear_old_archive_sql = """
                    DELETE FROM `bc48_deleted_records_archive` 
                    WHERE `deleted_by_file` = :new_file
                """
                conn.execute(text(clear_old_archive_sql), {"new_file": filename})
                
                json_fields = ", ".join([f"'{c[0].lower()}', `{c[0]}`" for c in current_structure])
                json_object_sql = f"JSON_OBJECT({json_fields})"
                
                has_magd = any(c[0].lower() == 'magd' for c in current_structure)
                magd_select = "`magd`" if has_magd else "NULL"

                # Lệnh SQL tổng quát để backup dữ liệu
                archive_base_sql = f"""
                    INSERT INTO `bc48_deleted_records_archive` (
                        `loai_bc`, `ten_table_goc`, `ten_file_goc_cu`, `hinh_thuc_file_cu`,
                        `macn`, `thoidiem`, `magd`, `raw_record_json`,
                        `deleted_by_file`, `deleted_by_user`, `deleted_at`
                    )
                    SELECT 
                        :prefix, :table_name, `ten_file_goc`, `hinh_thuc_file`,
                        `macn`, `thoidiem`, {magd_select}, {json_object_sql},
                        :new_file, :user_import, NOW()
                    FROM `{table_name}`
                """

                # 🟢 LOGIC CHO GBS (Bổ sung): Chỉ dọn dẹp file trùng tên nếu nạp lại
                if file_hinh_thuc == "GBS":
                    # 1. Sao lưu dữ liệu của chính file này trước khi xóa
                    archive_query = text(archive_base_sql + " WHERE `ten_file_goc` = :fn")
                    conn.execute(archive_query, {
                        "prefix": prefix, "table_name": table_name, 
                        "new_file": filename, "user_import": current_user_name, "fn": filename
                    })
                    
                    # 2. Xóa dữ liệu cũ
                    # 🟢 LOGIC CHO GBS (Bổ sung): Giữ nguyên dữ liệu cũ, chỉ dọn dẹp file trùng tên nếu nạp lại
                    delete_sql = f"DELETE FROM `{table_name}` WHERE `ten_file_goc` = :fn"
                    result = conn.execute(text(delete_sql), {"fn": filename})
                    print(f">>> [DEBUG GBS] File {filename}: Đã dọn sạch {result.rowcount} dòng cũ của chính tệp này.", flush=True)

                elif file_hinh_thuc == "GLA":
                    # 🟡 LOGIC CHO GLA (Gửi lại giao dịch sửa lỗi): Bóc tách chính xác mảng các chuỗi magd từ cleaned_data_lines
                    
                    # 1. Tự động xác định vị trí cột 'magd' dựa theo cấu trúc file đang nạp
                    try:
                        magd_col_idx = [idx for idx, col in enumerate(current_structure) if col[0].lower() == 'magd'][0]
                        # Trích xuất danh sách magd thô từ các dòng dữ liệu, loại bỏ khoảng trắng và dòng trống
                        list_ma_gd = [
                            fields[magd_col_idx].strip()
                            for fields in cleaned_data_lines 
                            if len(fields) > magd_col_idx and fields[magd_col_idx] and fields[magd_col_idx].strip()
                        ]
                    except IndexError:
                        list_ma_gd = []
                        print(f">>> [WARNING] Cấu trúc {prefix} không tìm thấy cấu trúc hoặc vị trí cột 'magd' để đối chiếu.", flush=True)

                    if list_ma_gd:
                        # Sử dụng cơ chế chia nhỏ magd_list nếu số lượng giao dịch sửa đổi quá lớn (tránh nghẽn lock)
                        list_ma_gd_unique = list(set(list_ma_gd))
                        t_clean = file_date_full.strip()
                        # SQL Lưu trữ cho GLA
                        archive_sql = archive_base_sql + """
                            WHERE `thoidiem` LIKE :t_like
                              AND `macn` IN :m_list
                              AND `magd` IN :magd_list
                        """
                        
                        delete_sql = f"""
                            DELETE FROM `{table_name}` 
                            WHERE `thoidiem` LIKE :t_like
                              AND `macn` IN :m_list
                              AND `magd` IN :magd_list
                        """
                        t_clean = file_date_full.strip()

                        # Xử lý theo từng Chunk để giảm tải cho bộ nhớ và tránh Lock bảng dài hạn
                        chunk_size = 1000
                        total_archived = 0
                        total_deleted = 0
                        
                        for chunk_idx in range(0, len(list_ma_gd_unique), chunk_size):
                            sub_magd_list = list_ma_gd_unique[chunk_idx:chunk_idx + chunk_size]
                            params = {
                                "prefix": prefix, "table_name": table_name,
                                "new_file": filename, "user_import": current_user_name,
                                "t_like": f"{t_clean}%", "m_list": list(unique_macns),
                                "magd_list": sub_magd_list
                            }
                            # Chạy lệnh Sao lưu cho chunk hiện tại
                            arc_res = conn.execute(text(archive_sql), params)
                            total_archived += arc_res.rowcount
                            
                            # Chạy lệnh Xóa cho chunk hiện tại
                            del_res = conn.execute(text(delete_sql), params)
                            total_deleted += del_res.rowcount
                        print(f">>> [DEBUG GLA] File {filename}: Đã sao lưu {total_archived} dòng và dọn sạch {total_deleted} dòng lỗi cũ.", flush=True)
                    else:
                        # Fallback nếu file GLA trống mã giao dịch: Xóa theo tên file
                        archive_query = text(archive_base_sql + " WHERE `ten_file_goc` = :fn")
                        conn.execute(archive_query, {
                            "prefix": prefix, "table_name": table_name, 
                            "new_file": filename, "user_import": current_user_name, "fn": filename
                        })
                        conn.execute(text(f"DELETE FROM `{table_name}` WHERE `ten_file_goc` = :fn"), {"fn": filename})

                elif file_hinh_thuc == "GLD":
                    # 🔴 LOGIC CHO GLD (Lần đầu) - TỐI ƯU ĐỒNG BỘ
                    t_clean = file_date_full.strip()
                    
                    # 1. Sao lưu diện rộng trước khi xóa
                    archive_sql = archive_base_sql + """
                        WHERE `thoidiem` LIKE :t_like
                          AND `macn` IN :m_list
                    """
                    arc_res = conn.execute(text(archive_sql), {
                        "prefix": prefix, "table_name": table_name,
                        "new_file": filename, "user_import": current_user_name,
                        "t_like": f"{t_clean}%", "m_list": list(unique_macns)
                    })
                    
                    # 2. Thực hiện xóa diện rộng
                    delete_sql = f"""
                        DELETE FROM `{table_name}` 
                        WHERE `thoidiem` LIKE :t_like
                          AND `macn` IN :m_list
                    """
                    del_res = conn.execute(text(delete_sql), {
                        "t_like": f"{t_clean}%", "m_list": list(unique_macns)
                    })
                    print(f">>> [DEBUG GLD] File {filename}: Đã sao lưu {arc_res.rowcount} dòng và dọn sạch diện rộng {del_res.rowcount} dòng cũ ngày {t_clean}.", flush=True)

                if actual_rows > 0:
                    column_names_sql = ", ".join([f"`{c[0]}`" for c in current_structure])
                    full_columns_sql = f"{column_names_sql}, `ten_file_goc`, `hinh_thuc_file`"
                    
                    value_placeholders = ", ".join([f":v{i}" for i in range(len(current_structure))])
                    full_values_sql = f"{value_placeholders}, :v_file, :v_ht"
                    
                    insert_query = text(f"INSERT INTO `{table_name}` ({full_columns_sql}) VALUES ({full_values_sql})")
                
                    # Chia nhỏ dữ liệu thành từng Batch để tối ưu hóa bộ nhớ và tốc độ ghi của InnoDB
                    batch_size = 3000
                    for i in range(0, actual_rows, batch_size):
                        batch_lines = cleaned_data_lines[i:i + batch_size]
                        batch_params = []
                        for fields in batch_lines:
                            row_dict = {}
                            # Đọc dữ liệu chi tiết theo đúng độ dài cấu trúc của FILE_STRUCTURES hiện hành
                            for j in range(len(current_structure)):
                                if j < len(fields):
                                    val_clean = str(fields[j]).replace('\r', '').replace('\n', '').strip()
                                    row_dict[f"v{j}"] = val_clean
                                else:
                                    row_dict[f"v{j}"] = ""
                                    
                            # Gán chính xác giá trị cho hai tham số hệ thống phục vụ truy vết tương lai
                            row_dict["v_file"] = filename
                            row_dict["v_ht"] = file_hinh_thuc # Nhận giá trị "GLD", "GLA" hoặc "GBS"
                            batch_params.append(row_dict)
                    
                        conn.execute(insert_query, batch_params)
                        yield f"data: {json.dumps({'status': 'progress', 'current': min(i + batch_size, actual_rows)})}\n\n"
                        
            # Kiểm tra logic giữa hậu tố tên bảng (yyyymm) và thoidiem, ten_file_goc
            try:
                target_month = file_date_full[:6]
                run_post_import_logic_check(engine, table_name, target_month, filename)
                print(f">>> [Check] Đã kiểm tra logic ngày tháng cho file {filename}", flush=True)
            except Exception as e:
                print(f">>> [Error] Lỗi khi kiểm tra logic sau import: {e}", flush=True)
            
            # --- BƯỚC 5: GHI LOG NHẬT KÝ VÀ TRẠNG THÁI SAU KHI NẠP THÀNH CÔNG ---
            try:
                header_data = {
                    "fn": filename,
                    "raw": header_line,
                    "macn": header_parts[0].strip() if len(header_parts) > 0 else None,
                    "thoidiem": file_date_full, 
                    "loai_bc": header_parts[2].strip() if len(header_parts) > 2 else None,
                    "hinh_thuc": header_parts[3].strip() if len(header_parts) > 3 else None,
                    "stt": header_parts[4].strip() if len(header_parts) > 4 else None,
                    "sl": actual_rows,
                    "user": current_user_name
                }
                    
                with engine.begin() as log_conn:
                    # Lớp log lịch sử: Lưu vết toàn bộ các lần import (Insert mới)
                    log_conn.execute(text("""
                        INSERT INTO `log_file_imports` 
                        (file_name, header_raw, macn, thoidiem, loai_bc, hinh_thuc, stt, so_luong, user_import, import_date) 
                        VALUES (:fn, :raw, :macn, :thoidiem, :loai_bc, :hinh_thuc, :stt, :sl, :user, NOW())
                    """), header_data)

                    if dwt_business_errors:
                        for err_detail in dwt_business_errors:
                            log_conn.execute(text("""
                                INSERT INTO `log_import_errors` 
                                (file_name, ma_loi_bc48, header_content, user_import, status) 
                                VALUES (:fn, 'L01', :err, :user, 'Chờ xử lý')
                            """), {"fn": filename, "err": err_detail, "user": current_user_name})
                        print(f">>> [Log] Đã ghi nhận {len(dwt_business_errors)} lỗi nghiệp vụ L01 cho tệp {filename}", flush=True)

                    log_conn.execute(text("""
                        INSERT INTO `log_file_imports_latest` 
                        (file_name, last_import_date, last_user, status) 
                        VALUES (:fn, NOW(), :user, 'SUCCESS')
                        ON DUPLICATE KEY UPDATE 
                            last_import_date = NOW(),
                            last_user = VALUES(last_user),
                            status = 'SUCCESS'
                    """), {"fn": filename, "user": current_user_name})
            except Exception as le:
                print(f"Lỗi ghi log lịch sử thành công: {le}")

            yield f"data: {json.dumps({'status': 'complete', 'filename': filename})}\n\n"

        except Exception as e:
            import traceback
            traceback.print_exc()
            yield f"data: {json.dumps({'status': 'error', 'msg': f'Lỗi hệ thống tại file {filename}: {str(e)}'})}\n\n"

