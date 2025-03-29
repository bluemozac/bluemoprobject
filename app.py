from flask import Flask, render_template, request, redirect, url_for, session, flash, send_from_directory, current_app, send_file, jsonify
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from datetime import datetime
from database import get_db_connection, close_db_connection
from functools import wraps
from flask import g
import os
from werkzeug.utils import secure_filename
from docx import Document
from docx.shared import Inches
import shutil
from zipfile import ZipFile
from lxml import etree
import re
import secrets
from datetime import datetime, timedelta
from config import Config
import pythoncom
from openpyxl import Workbook
from io import BytesIO

app = Flask(__name__)

# 使用配置文件
app.secret_key = Config.SECRET_KEY
app.config['UPLOAD_FOLDER'] = Config.UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = Config.MAX_CONTENT_LENGTH

def get_user_approver_status(username):
    """獲取用戶的 approver 狀態"""
    db, cursor = get_db_connection()
    try:
        cursor.execute("SELECT approver FROM user WHERE username = %s", (username,))
        result = cursor.fetchone()
        return result['approver'] if result else False
    finally:
        close_db_connection(db, cursor)

def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'username' not in session:
            return redirect(url_for('login'))
        
        # 設置通用的模板變量
        g.username = session['username']
        g.is_approver = session.get('approver', False) #審批人
        g.is_hr = session.get('is_hr', False)  # HR
        g.is_supperuser = session.get('supperuser', False)  # 添加超級用戶狀態
        
        return f(*args, **kwargs)
    return decorated_function

@app.route('/', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']

        db, cursor = get_db_connection()
        query = "SELECT * FROM user WHERE loginname = %s AND password = %s"
        values = (username, password)
        cursor.execute(query, values)
        result = cursor.fetchone()
        close_db_connection(db, cursor)

        if result:
            session['username'] = result['username']
            session['loginname'] = result['loginname']
            session['approver'] = result['approver']  # 保存 approver 狀態到 session
            session['is_hr'] = result['usergroup'] == 'hr'  # 添加 HR 狀態檢查
            # 添加 supperuser 狀態到 session
            session['supperuser'] = bool(result['supperuser'])  # 使用 bool() 轉換 tinyint
        
            return redirect(url_for('base'))
        else:
            return "Invalid username or password."
    else:
        return render_template('login.html')

@app.route('/base')
@login_required
def base():
    return render_template('base.html', 
                         username=g.username,
                         is_approver=g.is_approver,
                         is_hr=g.is_hr,
                         is_supperuser=session.get('supperuser', False))  # 添加超級用戶狀態

@app.route('/logout')
def logout():
    session.pop('username', None)
    return redirect(url_for('login'))

@app.route('/a_leave_app')
@login_required
def a_leave_app():
    db, cursor = get_db_connection()
    try:
        query = """
        SELECT l.*, GROUP_CONCAT(la.filename) as attachments
        FROM eformleave l
        LEFT JOIN leave_attachments la ON l.refno = la.refno
        WHERE l.approver = %s AND l.status = 'Pending'
        GROUP BY l.refno
        ORDER BY l.applytime DESC
        """
        cursor.execute(query, (g.username,))
        leave_requests = cursor.fetchall()
        
        return render_template('a_leave_app.html', 
                             username=g.username,
                             is_approver=g.is_approver,
                             is_hr=g.is_hr,
                             leave_requests=leave_requests)
    finally:
        close_db_connection(db, cursor)

def process_leave_document(refno, approver_username):
    """處理請假文檔並生成 PDF"""
    approved_path = os.path.join('approved', 'leave', refno)
    docx_path = os.path.join(approved_path, f'{refno}.docx')
    pdf_path = os.path.join(approved_path, f'{refno}.pdf')
    
    pdf_created = False
    if os.path.exists(docx_path):
        try:
            # 打開文檔
            doc = Document(docx_path)
            
            # 尋找簽名控制項並替換內容
            for element in doc.element.body.iter():
                if element.tag.endswith('sdt'):
                    sdt_alias = element.find('.//w:alias', namespaces={'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'})
                    if sdt_alias is not None and sdt_alias.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val') == 'Signature':
                        signature_path = os.path.join('capfile', 'sign', f'{approver_username}.bmp')
                        if os.path.exists(signature_path):
                            sdtContent = element.find('.//w:sdtContent', namespaces={'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'})
                            if sdtContent is not None:
                                for child in list(sdtContent):
                                    sdtContent.remove(child)
                                
                                p = doc.add_paragraph()
                                r = p.add_run()
                                r.add_picture(signature_path, width=Inches(1.5), height=Inches(0.6))
                                
                                new_p = p._element
                                p._element.getparent().remove(p._element)
                                sdtContent.append(new_p)
            
            # 保存修改後的文檔
            doc.save(docx_path)
            
            # 轉換為 PDF
            try:
                import platform
                if platform.system() == 'Windows':
                    # Windows 環境使用 win32com
                    pythoncom.CoInitialize()
                    try:
                        from win32com import client
                        word = client.Dispatch('Word.Application')
                        word.Visible = False
                        doc = word.Documents.Open(os.path.abspath(docx_path))
                        doc.SaveAs(os.path.abspath(pdf_path), FileFormat=17)
                        doc.Close()
                        word.Quit()
                        pdf_created = True
                    finally:
                        pythoncom.CoUninitialize()
                else:
                    # Linux 環境使用 LibreOffice
                    import subprocess
                    cmd = ['soffice', '--headless', '--convert-to', 'pdf', '--outdir', 
                           os.path.dirname(pdf_path), docx_path]
                    process = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
                    if process.returncode == 0:
                        pdf_created = True
                    else:
                        print(f"LibreOffice 轉換錯誤: {process.stderr.decode()}")
                
            except Exception as pdf_error:
                print(f"PDF 轉換錯誤: {str(pdf_error)}")
            
        except Exception as doc_error:
            print(f"處理文檔錯誤: {str(doc_error)}")
    
    return pdf_created, pdf_path if pdf_created else None

@app.route('/approve_leave', methods=['POST'])
@login_required
def approve_leave():
    if not g.is_approver:
        return "Unauthorized", 403
    
    data = request.get_json()
    refno = data.get('refno')
    current_date = datetime.now()
    
    db, cursor = get_db_connection()
    try:
        # 先獲取請假申請的相信息
        query_leave = """
        SELECT username FROM eformleave 
        WHERE refno = %s
        """
        cursor.execute(query_leave, (refno,))
        leave_result = cursor.fetchone()
        applicant = leave_result['username']
        
        # 獲取申請人的郵箱
        query_email = """
        SELECT email FROM user 
        WHERE username = %s
        """
        cursor.execute(query_email, (applicant,))
        email_result = cursor.fetchone()
        recipient_mail = email_result['email']
        
        # 更新請假狀態為批准
        query = """
        UPDATE eformleave 
        SET status = 'Approved',
            approvedate1 = %s
        WHERE refno = %s AND approver = %s
        """
        cursor.execute(query, (current_date, refno, g.username))
        
        # 處理文檔並生成 PDF
        pdf_created, pdf_path = process_leave_document(refno, g.username)
        
        # 發送郵件
        if pdf_created:
            sendemail("leaveapply_accessed", recipient_mail, applicant, g.username, refno, pdf_attachment=pdf_path)
        else:
            sendemail("leaveapply_accessed", recipient_mail, applicant, g.username, refno)
        
        db.commit()
        return "Success", 200
    except Exception as e:
        db.rollback()
        return str(e), 500
    finally:
        close_db_connection(db, cursor)

@app.route('/reject_leave', methods=['POST'])
@login_required
def reject_leave():
    if not g.is_approver:
        return "Unauthorized", 403
    
    data = request.get_json()
    refno = data.get('refno')
    
    db, cursor = get_db_connection()
    try:
        # 先獲取假申請的相關信息
        query_leave = """
        SELECT username FROM eformleave 
        WHERE refno = %s
        """
        cursor.execute(query_leave, (refno,))
        leave_result = cursor.fetchone()
        applicant = leave_result['username']
        
        # 獲取申請人的郵箱
        query_email = """
        SELECT email  FROM user 
        WHERE username = %s
        """
        cursor.execute(query_email, (applicant,))
        email_result = cursor.fetchone()
        recipient_mail = email_result['email']
        
        # 更新請假狀態為拒絕
        query = """
        UPDATE eformleave 
        SET status = 'Rejected'
        WHERE refno = %s AND approver = %s
        """
        cursor.execute(query, (refno, g.username))
        
        # 發送郵件給申請人
        sendemail("leaveapply_reject", recipient_mail, applicant, g.username, refno)
        
        db.commit()
        return "Success", 200
    except Exception as e:
        db.rollback()
        return str(e), 500
    finally:
        close_db_connection(db, cursor)

@app.route('/leave_application')
@login_required
def leave_application():
    return render_template('leave_application.html',
                         username=g.username,
                         is_approver=g.is_approver,
                         is_hr=g.is_hr)

def allowed_file(filename):
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in Config.ALLOWED_EXTENSIONS

@app.route('/submit_leave', methods=['POST'])
def submit_leave():
    if 'username' not in session:
        return redirect(url_for('login'))
    
    db, cursor = get_db_connection()
    if not db or not cursor:
        return "Database connection failed"

    try:
        # 初始化變量
        approval_link = None
        recipient_email = None
        deparhead = None
        department = None
        
        # 生成新的 refno
        current_year = datetime.now().year
        # 查詢當前年份最大的 refno
        ref_query = """
        SELECT MAX(refno) as max_refno FROM eformleave 
        WHERE refno LIKE %s
        """
        cursor.execute(ref_query, (f'L{current_year}%',))
        result = cursor.fetchone()
        max_refno = result['max_refno'] if result else None
        
        if max_refno:
            # 如果存在記錄，取最後的數字加1
            last_num = int(max_refno[5:])  # L2024001 -> 001
            new_num = str(last_num + 1).zfill(3)  # 補足3位數
            refno = f'L{current_year}{new_num}'
        else:
            # 如果是該年第一筆記錄
            refno = f'L{current_year}001'

        # 修改這裡的欄位名稱以匹配表單
        leave_type = request.form['leave_type']
        start_date = request.form['start_date']
        end_date = request.form['end_date']
        start_time = request.form['start_time']
        end_time = request.form['end_time']
        reason = request.form.get('reason', '')
        username = session['username']
        
        # 查詢戶的部門主管
        depart_query = """
        SELECT deparhead, department FROM user WHERE username = %s
        """
        cursor.execute(depart_query, (username,))
        depart_result = cursor.fetchone()
        
        if depart_result:
            department = depart_result['department']
            deparhead = depart_result['deparhead']
            
            if deparhead:
                departmail_query = """
                SELECT email FROM user WHERE username = %s
                """
                cursor.execute(departmail_query, (deparhead,))
                departmail_result = cursor.fetchone()
                if departmail_result:
                    recipient_email = departmail_result['email']

        # 插入請假記錄
        insert_query = """
        INSERT INTO eformleave (
            refno, username, leavetype, startdate, enddate, 
            start_time, end_time, 
            reason, applytime, status, approver, department
        ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
        """
        current_time = datetime.now()
        values = (
            refno, username, leave_type, start_date, end_date,
            start_time, end_time,
            reason or None,
            current_time, 'Pending', deparhead, department
        )

        cursor.execute(insert_query, values)
        
        # 如果有部門主管和郵箱，生成審批接
        if deparhead and recipient_email:
            token = secrets.token_urlsafe(32)
            expired_at = datetime.now() + timedelta(days=7)
            
            link_query = """
            INSERT INTO approval_links (refno, token, created_at, expired_at)
            VALUES (%s, %s, %s, %s)
            """
            cursor.execute(link_query, (refno, token, datetime.now(), expired_at))
            approval_link = Config.get_approval_link(token)
        
        db.commit()
        
        # 修改上傳目錄的創建
        upload_path = os.path.join(app.config['UPLOAD_FOLDER'], 'leave', refno)
        if not os.path.exists(upload_path):
            os.makedirs(upload_path)

        # 處理文件上傳
        files = request.files.getlist('attachments')
        uploaded_files = []
        
        for file in files:
            if file and allowed_file(file.filename):
                filename = secure_filename(file.filename)
                file_path = os.path.join(upload_path, filename)
                file.save(file_path)
                uploaded_files.append(filename)

        # 如果需要，可以將文件信息保存到數據庫
        for filename in uploaded_files:
            file_query = """
            INSERT INTO leave_attachments (refno, filename)
            VALUES (%s, %s)
            """
            cursor.execute(file_query, (refno, filename))
        
        db.commit()
        
        # 新增功能：創建approved\leave\refno目錄
        approved_path = os.path.join('approved', 'leave', refno)
        if not os.path.exists(approved_path):
            os.makedirs(approved_path)
        
        # 新增功能：讀取leave.doc並修改內容
        template_path = os.path.join('capfile', 'leave.docx')
        if os.path.exists(template_path):
            # 首先複製模板件到新位置
            new_file_path = os.path.join(approved_path, f'{refno}.docx')
            shutil.copy2(template_path, new_file_path)
            
            try:
                # 使用 zipfile 打開 docx 文件
                with ZipFile(new_file_path, 'r') as docx:
                    # 讀取 document.xml
                    xml_content = docx.read('word/document.xml')
                    tree = etree.fromstring(xml_content)
                    
                    # 定義命名空間
                    namespaces = {
                        'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
                    }
                    
                    # 查找所有文本節點
                    for text_element in tree.xpath('//w:t', namespaces=namespaces):
                        text = text_element.text
                        if text:
                            # 替換文本
                            new_text = text.replace('Ref_No', refno)
                            new_text = new_text.replace('Applicant', username)
                            new_text = new_text.replace('L1', leave_type)
                            new_text = new_text.replace('Total_Days', f'{start_date} to {end_date}')
                            
                            if new_text != text:
                                text_element.text = new_text
                    
                    # 將修改後的 XML 寫回文件
                    with ZipFile(new_file_path, 'w') as new_docx:
                        # 複製原始文件中的所有其他文件
                        with ZipFile(template_path, 'r') as template_docx:
                            for item in template_docx.filelist:
                                if item.filename != 'word/document.xml':
                                    new_docx.writestr(item.filename, template_docx.read(item.filename))
                        
                        # 寫入修改後的 document.xml
                        new_docx.writestr('word/document.xml', etree.tostring(tree))
                
            except Exception as doc_error:
                print(f"處理 Word 文檔時發生錯誤: {str(doc_error)}")
                # 即使處理文檔失敗也繼續執行其他操作

        flash('Leave Application submitted successfully!', 'success')
        return redirect(url_for('leave_application'))
    
    except Exception as e:
        print(f"詳細錯誤信息: {str(e)}")
        db.rollback()
        flash('提交失敗：系統錯誤，請稍後再試', 'error')
        return redirect(url_for('leave_application'))

    finally:
        # 確保在發送郵件前關閉數據連接
        close_db_connection(db, cursor)
        # 只在有收件人郵箱時才發送郵件
        if recipient_email:
            sendemail("leaveapply", recipient_email, username, deparhead, refno, approval_link)

# 添加錯誤處理
@app.errorhandler(413)
def request_entity_too_large(error):
    flash('file size over（Max20MB）', 'error')
    return redirect(url_for('leave_application')), 413

@app.route('/download_attachment/<refno>/<filename>')
@login_required
def download_attachment(refno, filename):
    db, cursor = get_db_connection()
    try:
        form_type = 'leave' if refno.startswith('L') else 'expense'
        
        if form_type == 'leave':
            query = """
            SELECT 1 FROM eformleave 
            WHERE refno = %s AND (approver = %s OR username = %s)
            """
            cursor.execute(query, (refno, g.username, g.username))
        else:
            query = """
            SELECT attachments FROM eformexpense 
            WHERE refno = %s AND (approver = %s OR username = %s)
            """
            cursor.execute(query, (refno, g.username, g.username))
            
        result = cursor.fetchone()
        if not result:
            print(f"No permission or record not found for refno: {refno}")
            return "未授權訪問", 403
            
        if form_type == 'expense':
            attachments = result['attachments'].split(',') if result['attachments'] else []
            if filename not in attachments:
                print(f"File {filename} not found in attachments list")
                return "file not found", 404
            
        upload_folder = os.path.abspath(current_app.config['UPLOAD_FOLDER'])
        file_path = os.path.join(upload_folder, form_type, refno, filename)
        
        if not os.path.exists(file_path):
            print(f"File not found at path: {file_path}")
            return "file not in system", 404
            
        try:
            # 獲取文件的MIME類型
            mime_type = get_mime_type(filename)
            
            # 返回文件，設置為內聯顯示
            directory = os.path.join(upload_folder, form_type, refno)
            response = send_from_directory(directory, filename)
            response.headers["Content-Type"] = mime_type
            response.headers["Content-Disposition"] = f"inline; filename={filename}"
            return response
            
        except Exception as file_error:
            print(f"Error sending file: {str(file_error)}")
            return "Error sending file", 500
        
    except Exception as e:
        print(f"Download file error: {str(e)}")
        return f"下載文件時發生錯誤: {str(e)}", 500
    finally:
        close_db_connection(db, cursor)

def get_mime_type(filename):
    """根據文件擴展名返回MIME類型"""
    extension = filename.lower().split('.')[-1]
    mime_types = {
        'pdf': 'application/pdf',
        'jpg': 'image/jpeg',
        'jpeg': 'image/jpeg',
        'png': 'image/png',
        'gif': 'image/gif',
        'doc': 'application/msword',
        'docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        'xls': 'application/vnd.ms-excel',
        'xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'txt': 'text/plain',
        'csv': 'text/csv'
    }
    return mime_types.get(extension, 'application/octet-stream')

@app.route('/s_leave_app')
@login_required
def s_leave_app():
    db, cursor = get_db_connection()
    try:
        query = """
        SELECT 
            l.*,
            GROUP_CONCAT(la.filename) as attachments,
            CASE
                WHEN l.startdate = l.enddate THEN
                    CASE
                        WHEN l.start_time = 'FULL' THEN 1
                        WHEN l.start_time IN ('AM', 'PM') THEN 0.5
                        ELSE 1
                    END
                ELSE
                    DATEDIFF(l.enddate, l.startdate) + 
                    CASE
                        WHEN l.start_time = 'FULL' THEN 1
                        WHEN l.start_time IN ('AM', 'PM') THEN 0.5
                        ELSE 1
                    END +
                    CASE
                        WHEN l.end_time = 'FULL' THEN 0
                        WHEN l.end_time IN ('AM', 'PM') THEN -0.5
                        ELSE 0
                    END
            END as leave_days
        FROM eformleave l
        LEFT JOIN leave_attachments la ON l.refno = la.refno
        WHERE l.username = %s
        GROUP BY l.refno
        ORDER BY l.applytime DESC
        """
        cursor.execute(query, (g.username,))
        leave_requests = cursor.fetchall()

        # 確保 leave_days 是浮點數
        for request in leave_requests:
            if isinstance(request['leave_days'], (int, float)):
                request['leave_days'] = float(request['leave_days'])
        
        return render_template('s_leave_app.html', 
                             username=g.username,
                             is_approver=g.is_approver,
                             is_hr=g.is_hr,
                             leave_requests=leave_requests)
    finally:
        close_db_connection(db, cursor)

@app.route('/staffleavestatus')
@login_required
def staffleavestatus():
    return render_template('staffleavestatus.html', 
                         username=g.username,
                         is_approver=g.is_approver,
                         is_hr=g.is_hr)  # 添加 HR 狀態
@app.route('/expenses_claim')
@login_required
def expenses_claim():
    return render_template('expenses_claim.html', 
                         username=g.username,
                         is_approver=g.is_approver,
                         is_hr=g.is_hr)  # 添加 HR 狀態

def sendemail(mailtype, recipient_email, applicant, approver, refno, approval_link=None, total_amount=None, pdf_attachment=None):
    # 檢查郵件開關
    if not Config.EMAIL_ENABLED:
        print(f"Email sending is disabled. Would have sent {mailtype} email to {recipient_email}")
        return
        
    # 設定件者、收件者與 SMTP 伺服器資訊
    smtp_server = Config.SMTP_SERVER
    smtp_port = Config.SMTP_PORT
    sender_email = Config.SMTP_SENDER
    sender_password = Config.SMTP_PASSWORD
    if mailtype == "leaveapply":
        # 建立郵件內容
        subject = f"{applicant} leave application"
        body = f"""
Dear Deparmenthead,
Applicant: {applicant}
Ref_No: {refno}

Quick Approval Link (valid for 7 days):
{approval_link}
"""
    if mailtype == "leaveapply_reject":
        subject = f"{approver} rejected your leave apply"
        body = f"""
Dear {applicant},
{approver} rejected your leave apply Ref_No: {refno}
"""
    if mailtype == "leaveapply_accessed":
        subject = f"{approver} accessed your leave apply"
        body = f"""
Dear {applicant},
{approver} accessed your leave apply Ref_No: {refno}
"""
    if mailtype == "leaveapply_withdrawn":
        subject = f"{applicant} has withdrawn leave application"
        body = f"""
Dear {approver},

{applicant} has withdrawn the leave application (Ref_No: {refno}).
No further action is required.
"""
    if mailtype == "expenseclaim":
        subject = f"{applicant} expense claim application"
        body = f"""
Dear {approver},

{applicant} has submitted an expense claim (Ref_No: {refno})"""
        
        # 檢查 total_amount 是否存在且不為 None
        if total_amount is not None:
            body += f"\nTotal Amount: ${float(total_amount):.2f}"
        
        if approval_link:
            body += f"\n\nQuick Approval Link (valid for 7 days):\n{approval_link}"

    if mailtype == "expenseclaim_approved":
        subject = f"Your expense claim has been approved"
        body = f"""
Dear {applicant},

Your expense claim (Ref_No: {refno}) has been approved by {approver}.
"""

    if mailtype == "expenseclaim_reject":
        subject = f"Your expense claim has been rejected"
        body = f"""
Dear {applicant},

Your expense claim (Ref_No: {refno}) has been rejected by {approver}.

Please contact your supervisor for more information.
"""

    # 建立 MIME 件
    msg = MIMEMultipart()
    msg['From'] = sender_email
    msg['To'] = recipient_email
    msg['Subject'] = subject
    msg.attach(MIMEText(body, 'plain'))
    
    # 如果有 PDF 附件，添到郵件中
    if pdf_attachment and os.path.exists(pdf_attachment):
        with open(pdf_attachment, 'rb') as f:
            pdf = MIMEText(f.read(), 'base64', 'utf-8')
            pdf.add_header('Content-Type', 'application/pdf')
            pdf.add_header('Content-Disposition', 'attachment', 
                         filename=f'leave_application_{refno}.pdf')
            msg.attach(pdf)
    
    try:
        # 連線到 Microsoft 365 SMTP 伺服器
        server = smtplib.SMTP(smtp_server, smtp_port)
        server.starttls()  # 啟用 TLS 加密
        server.login(sender_email, sender_password)
        
        # 寄送郵件
        server.sendmail(sender_email, recipient_email, msg.as_string())
        print("Email sent successfully!")
    except Exception as e:
        print(f"Failed to send email: {e}")
    finally:
        server.quit()

# 添加新的路由處理快速審批
@app.route('/quick_approve/<token>')
def quick_approve(token):
    db, cursor = get_db_connection()
    try:
        # 檢查鏈接是否有效
        query = """
        SELECT al.*, e.approver 
        FROM approval_links al
        JOIN eformleave e ON al.refno = e.refno
        WHERE al.token = %s AND al.expired_at > NOW() AND al.is_used = FALSE
        """
        cursor.execute(query, (token,))
        result = cursor.fetchone()
        
        if not result:
            return "this link is expired or already used", 400
            
        refno = result['refno']
        approver = result['approver']
        
        # 更新請假申請狀態
        update_query = """
        UPDATE eformleave 
        SET status = 'Approved',
            approvedate1 = %s
        WHERE refno = %s
        """
        cursor.execute(update_query, (datetime.now(), refno))
        
        # 處理文檔並生成 PDF
        pdf_created, pdf_path = process_leave_document(refno, approver)
        
        # 改這裡的查詢，明確指定表名
        query = """
        SELECT e.username as applicant_username, u.email 
        FROM eformleave e 
        JOIN user u ON e.username = u.username 
        WHERE e.refno = %s
        """
        cursor.execute(query, (refno,))
        user_info = cursor.fetchone()
        
        if pdf_created:
            sendemail("leaveapply_accessed", user_info['email'], user_info['applicant_username'], approver, refno, pdf_attachment=pdf_path)
        else:
            sendemail("leaveapply_accessed", user_info['email'], user_info['applicant_username'], approver, refno)
        
        # 標記鏈接為已使用
        mark_used_query = "UPDATE approval_links SET is_used = TRUE WHERE token = %s"
        cursor.execute(mark_used_query, (token,))
        
        db.commit()
        return render_template('quick_approve_success.html', refno=refno)
        
    except Exception as e:
        db.rollback()
        return str(e), 500
    finally:
        close_db_connection(db, cursor)

@app.route('/hr_leave_summary')
@login_required
def hr_leave_summary():
    if not g.is_hr:
        return "Unauthorized", 403
        
    db, cursor = get_db_connection()
    try:
        # 獲取所有已批准的請假記錄
        query = """
        SELECT 
            e.username,
            e.leavetype,
            e.startdate,
            e.enddate,
            e.start_time,
            e.end_time,
            e.status,
            e.approver,
            e.approvedate1,
            CASE
                WHEN e.startdate = e.enddate THEN
                    CASE
                        WHEN e.start_time = 'FULL' THEN 1
                        WHEN e.start_time IN ('AM', 'PM') THEN 0.5
                    END
                ELSE
                    DATEDIFF(e.enddate, e.startdate) + 
                    CASE
                        WHEN e.start_time = 'FULL' THEN 1
                        WHEN e.start_time IN ('AM', 'PM') THEN 0.5
                    END +
                    CASE
                        WHEN e.end_time = 'FULL' THEN 0
                        WHEN e.end_time IN ('AM', 'PM') THEN -0.5
                    END
            END as leave_days,
            u.department,
            u.max_al_days
        FROM eformleave e
        JOIN user u ON e.username = u.username
        WHERE e.status = 'Approved'
        ORDER BY e.username, e.startdate DESC
        """
        cursor.execute(query)
        leave_records = cursor.fetchall()
        
        # 按員工組統計
        summary = {}
        for record in leave_records:
            username = record['username']
            if username not in summary:
                summary[username] = {
                    'department': record['department'],
                    'total_days': 0,
                    'max_al_days': record['max_al_days'],
                    'leave_types': {},
                    'records': []
                }
            
            leave_type = record['leavetype']
            days = record['leave_days']
            
            # 更新總天數
            summary[username]['total_days'] += days
            
            # 更新假期類型統計
            if leave_type not in summary[username]['leave_types']:
                summary[username]['leave_types'][leave_type] = 0
            summary[username]['leave_types'][leave_type] += days
            
            # 添加詳細記錄
            summary[username]['records'].append(record)
        
        return render_template('hr_leave_summary.html',
                             username=g.username,
                             is_approver=g.is_approver,
                             is_hr=g.is_hr,
                             summary=summary)
    finally:
        close_db_connection(db, cursor)

@app.route('/export_leave_summary')
@login_required
def export_leave_summary():
    if not g.is_hr:
        return "Unauthorized", 403
        
    db, cursor = get_db_connection()
    try:
        # 獲取所有已批准的請假記錄
        query = """
        SELECT 
            e.username,
            u.department,
            e.leavetype,
            e.startdate,
            e.enddate,
            DATEDIFF(e.enddate, e.startdate) + 1 as leave_days,
            e.approver,
            e.approvedate1
        FROM eformleave e
        JOIN user u ON e.username = u.username
        WHERE e.status = 'Approved'
        ORDER BY e.username, e.startdate DESC
        """
        cursor.execute(query)
        records = cursor.fetchall()
        
        # 創建Excel工作簿
        wb = Workbook()
        ws = wb.active
        ws.title = "Leave Summary"
        
        # 添加表頭
        headers = ['username', 'department', 'leavetype', 'startdate', 'enddate', 
                  'leave_days', 'approver', 'approvedate1']
        ws.append(headers)
        
        # 添加數據
        for record in records:
            ws.append([
                record['username'],
                record['department'],
                record['leavetype'],
                record['startdate'].strftime('%Y-%m-%d'),
                record['enddate'].strftime('%Y-%m-%d'),
                record['leave_days'],
                record['approver'],
                record['approvedate1'].strftime('%Y-%m-%d') if record['approvedate1'] else ''
            ])
        
        # 保存到內存中
        excel_file = BytesIO()
        wb.save(excel_file)
        excel_file.seek(0)
        
        return send_file(
            excel_file,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=f'leave_summary_{datetime.now().strftime("%Y%m%d")}.xlsx'
        )
        
    finally:
        close_db_connection(db, cursor)

@app.route('/withdraw_leave', methods=['POST'])
@login_required
def withdraw_leave():
    data = request.get_json()
    refno = data.get('refno')
    
    db, cursor = get_db_connection()
    try:
        # 檢查否是本人的申請且狀態為Pending
        query = """
        SELECT approver FROM eformleave 
        WHERE refno = %s AND username = %s AND status = 'Pending'
        """
        cursor.execute(query, (refno, g.username))
        result = cursor.fetchone()
        
        if not result:
            return jsonify({
                'status': 'error',
                'message': '無法撤回此申請'
            }), 400
            
        approver = result['approver']
        
        # 獲取審批人郵箱
        query_email = """
        SELECT email FROM user WHERE username = %s
        """
        cursor.execute(query_email, (approver,))
        email_result = cursor.fetchone()
        approver_email = email_result['email'] if email_result else None
        
        # 更新狀態為Withdrawn
        update_query = """
        UPDATE eformleave 
        SET status = 'Withdrawn'
        WHERE refno = %s
        """
        cursor.execute(update_query, (refno,))
        
        # 如果有審批人郵箱，發送通知郵件
        if approver_email:
            sendemail(
                "leaveapply_withdrawn", 
                approver_email,
                g.username,
                approver,
                refno
            )
        
        db.commit()
        return jsonify({
            'status': 'success',
            'message': '申請已撤回'
        })
        
    except Exception as e:
        db.rollback()
        return jsonify({
            'status': 'error',
            'message': str(e)
        }), 500
    finally:
        close_db_connection(db, cursor)

@app.route('/usersetting')
@login_required
def usersetting():
    # 檢查是否為超級用戶
    if not session.get('supperuser'):
        return "未授權訪問", 403
        
    db, cursor = get_db_connection()
    try:
        # 獲取所有用戶信息
        query = """
        SELECT * FROM user 
        ORDER BY username
        """
        cursor.execute(query)
        users = cursor.fetchall()
        
        # 獲取所有部門列表（用於下拉選單）
        query = """
        SELECT DISTINCT department FROM user 
        WHERE department IS NOT NULL
        """
        cursor.execute(query)
        departments = [row['department'] for row in cursor.fetchall()]
        
        return render_template('usersetting.html',
                             username=g.username,
                             is_approver=g.is_approver,
                             is_hr=g.is_hr,
                             users=users,
                             departments=departments)
    finally:
        close_db_connection(db, cursor)

@app.route('/api/user', methods=['POST', 'PUT', 'DELETE'])
@login_required
def manage_user():
    if not session.get('supperuser'):
        return jsonify({'error': '未授權訪問'}), 403
        
    db, cursor = get_db_connection()
    try:
        if request.method == 'POST':
            # 新增用戶
            data = request.get_json()
            query = """
            INSERT INTO user (
                loginname, username, password, department, approver,
                usergroup, email, supperuser, deparhead, mange, max_al_days
            ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
            """
            values = (
                data.get('loginname'), data.get('username'), data.get('password'),
                data.get('department'), data.get('approver', False),
                data.get('usergroup'), data.get('email'), data.get('supperuser', False),
                data.get('deparhead'), data.get('mange'), data.get('max_al_days', 0)
            )
            
        elif request.method == 'PUT':
            # 更新用戶
            data = request.get_json()
            query = """
            UPDATE user SET
                password = %s, department = %s, approver = %s,
                usergroup = %s, email = %s, supperuser = %s,
                deparhead = %s, mange = %s, max_al_days = %s
            WHERE loginname = %s
            """
            values = (
                data.get('password'), data.get('department'),
                data.get('approver', False), data.get('usergroup'),
                data.get('email'), data.get('supperuser', False),
                data.get('deparhead'), data.get('mange'),
                data.get('max_al_days', 0), data.get('loginname')
            )
            
        elif request.method == 'DELETE':
            # 刪除用戶
            loginname = request.get_json().get('loginname')
            query = "DELETE FROM user WHERE loginname = %s"
            values = (loginname,)
            
        cursor.execute(query, values)
        db.commit()
        return jsonify({'message': '操作成功'})
        
    except Exception as e:
        db.rollback()
        return jsonify({'error': str(e)}), 500
    finally:
        close_db_connection(db, cursor)

@app.route('/api/user/<loginname>', methods=['GET'])
@login_required
def get_user(loginname):
    if not session.get('supperuser'):
        return jsonify({'error': '未授權訪問'}), 403
        
    db, cursor = get_db_connection()
    try:
        query = "SELECT * FROM user WHERE loginname = %s"
        cursor.execute(query, (loginname,))
        user = cursor.fetchone()
        
        if user:
            # 轉換為可序列化的字典
            user_dict = {
                'loginname': user['loginname'],
                'username': user['username'],
                'department': user['department'],
                'usergroup': user['usergroup'],
                'email': user['email'],
                'approver': bool(user['approver']),
                'supperuser': bool(user['supperuser']),
                'deparhead': user['deparhead'],
                'mange': user['mange'],
                'max_al_days': user['max_al_days']
            }
            return jsonify(user_dict)
        else:
            return jsonify({'error': '用戶不存在'}), 404
            
    except Exception as e:
        return jsonify({'error': str(e)}), 500
    finally:
        close_db_connection(db, cursor)

# 添加新的路由來處理 capfile 資料夾中的檔案
@app.route('/capfile/<path:filename>')
def capfile(filename):
    return send_from_directory('capfile', filename)

@app.route('/download_leave_pdf/<refno>')
@login_required
def download_leave_pdf(refno):
    db, cursor = get_db_connection()
    try:
        query = """
        SELECT 1 FROM eformleave 
        WHERE refno = %s AND username = %s AND status = 'Approved'
        """
        cursor.execute(query, (refno, g.username))
        if not cursor.fetchone():
            return "未授權訪問", 403
            
        pdf_path = os.path.join('approved', 'leave', refno, f'{refno}.pdf')
        
        if not os.path.exists(pdf_path):
            return "文件不存在", 404
            
        # 移除 as_attachment 參數，這樣 PDF 將直接在瀏覽器中打開
        return send_file(
            pdf_path,
            mimetype='application/pdf'
        )
        
    except Exception as e:
        print(f"下載PDF文件時發生錯誤: {str(e)}")
        return "下載文件時發生錯誤", 500
    finally:
        close_db_connection(db, cursor)

@app.route('/submit_expense', methods=['POST'])
@login_required
def submit_expense():
    db, cursor = get_db_connection()
    try:
        # 生成新的 refno
        current_year = datetime.now().year
        ref_query = """
        SELECT MAX(refno) as max_refno FROM eformexpense 
        WHERE refno LIKE %s
        """
        cursor.execute(ref_query, (f'E{current_year}%',))
        result = cursor.fetchone()
        max_refno = result['max_refno']
        
        if max_refno:
            last_num = int(max_refno[5:])
            new_num = str(last_num + 1).zfill(3)
            refno = f'E{current_year}{new_num}'
        else:
            refno = f'E{current_year}001'

        # 獲取用戶的部門主管和部門信息
        user_query = """
        SELECT deparhead, department, mange FROM user 
        WHERE username = %s
        """
        cursor.execute(user_query, (g.username,))
        user_info = cursor.fetchone()
        deparhead = user_info['deparhead']
        department = user_info['department']

        # 保存主表數據
        claim_date = request.form['claimDate']
        total_amount = sum(float(amount) for amount in request.form.getlist('amounts[]'))
        remarks = request.form.get('remarks', '')

        # 處理文上傳
        uploaded_files = request.files.getlist('attachments[]')
        attachment_names = []
        
        if uploaded_files:
            upload_folder = os.path.join(app.config['UPLOAD_FOLDER'], 'expense', refno)
            os.makedirs(upload_folder, exist_ok=True)
            
            for file in uploaded_files:
                if file and allowed_file(file.filename):
                    filename = secure_filename(file.filename)
                    file.save(os.path.join(upload_folder, filename))
                    attachment_names.append(filename)

        # 插入主表數據
        insert_query = """
        INSERT INTO eformexpense (
            refno, username, claim_date, total_amount, remarks,
            status, applytime, approver, department, attachments
        ) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
        """
        cursor.execute(insert_query, (
            refno, g.username, claim_date, total_amount, remarks,
            'Pending', datetime.now(), deparhead, department,
            ','.join(attachment_names) if attachment_names else None
        ))

        # 插入費用項目
        dates = request.form.getlist('dates[]')
        types = request.form.getlist('types[]')
        descriptions = request.form.getlist('descriptions[]')
        amounts = request.form.getlist('amounts[]')

        items_query = """
        INSERT INTO expense_items (
            refno, expense_date, expense_type, description, amount
        ) VALUES (%s, %s, %s, %s, %s)
        """
        for date, type_, desc, amount in zip(dates, types, descriptions, amounts):
            cursor.execute(items_query, (refno, date, type_, desc, float(amount)))

        # 生成審批鏈接
        token = secrets.token_urlsafe(32)
        expired_at = datetime.now() + timedelta(days=7)
        
        link_query = """
        INSERT INTO approval_links (refno, token, created_at, expired_at, approvestep)
        VALUES (%s, %s, %s, %s, 1)
        """
        cursor.execute(link_query, (refno, token, datetime.now(), expired_at))
        approval_link = f"{Config.BASE_URL}/quick_approve_expense/{token}"

        # 獲取部門主管的郵箱
        email_query = "SELECT email FROM user WHERE username = %s"
        cursor.execute(email_query, (deparhead,))
        approver_result = cursor.fetchone()
        
        if not approver_result or not approver_result['email']:
            raise Exception("Approver email not found")
            
        approver_email = approver_result['email']

        db.commit()  # 提交數據庫更改

        # 發送郵件給部門主管
        try:
            sendemail(
                "expenseclaim",
                approver_email,
                g.username,
                deparhead,
                refno,
                approval_link,
                total_amount
            )
            print(f"Email sent successfully to {approver_email}")  # 添加日誌
        except Exception as mail_error:
            print(f"Error sending email: {str(mail_error)}")  # 添加日誌
            # 不要因為郵件發送失敗而回滾整交易
            flash(f'Expense claim submitted but email notification failed: {str(mail_error)}', 'warning')
            return redirect(url_for('expenses_claim'))

        flash('Expense claim submitted successfully!', 'success')
        return redirect(url_for('expenses_claim'))

    except Exception as e:
        db.rollback()
        print(f"Error in submit_expense: {str(e)}")  # 添加日誌
        flash(f'Error submitting expense claim: {str(e)}', 'error')
        return redirect(url_for('expenses_claim'))
    finally:
        close_db_connection(db, cursor)

@app.route('/quick_approve_expense/<token>')
def quick_approve_expense(token):
    db, cursor = get_db_connection()
    try:
        # 檢查鏈接是否有效
        query = """
        SELECT al.*, e.approver, e.username, e.total_amount, u.mange 
        FROM approval_links al
        JOIN eformexpense e ON al.refno = e.refno
        JOIN user u ON e.username = u.username
        WHERE al.token = %s AND al.expired_at > NOW() AND al.is_used = FALSE
        """
        cursor.execute(query, (token,))
        result = cursor.fetchone()
        
        if not result:
            print("Link validation failed")  # 添加日誌
            return "Link expired or invalid", 400

        refno = result['refno']
        approvestep = result['approvestep']
        current_approver = result['approver']
        applicant = result['username']
        mange = result['mange']
        total_amount = result['total_amount']

        print(f"Debug info: approvestep={approvestep}, current_approver={current_approver}, mange={mange}")  # 添加日誌

        # 檢查當前審批步驟
        if approvestep == 2:
            print("Processing final approval")  # 添加日誌
            # 最終審批的代碼 ...
            update_query = """
            UPDATE eformexpense 
            SET status = 'Approved',
                approvedate2 = %s
            WHERE refno = %s
            """
            cursor.execute(update_query, (datetime.now(), refno))

            # 獲取申請人郵箱
            cursor.execute("SELECT email FROM user WHERE username = %s", (applicant,))
            applicant_email = cursor.fetchone()['email']

            # 發送通知給申請人
            if applicant_email:
                sendemail(
                    "expenseclaim_approved",
                    applicant_email,
                    applicant,
                    current_approver,
                    refno
                )
        else:
            print("Processing first approval")  # 添加日誌
            # 如果有 mange 且當前審批人不是 mange，則轉給 mange 審批
            update_query = """
            UPDATE eformexpense 
            SET approver = %s,
                approvedate = %s
            WHERE refno = %s
            """
            cursor.execute(update_query, (mange, datetime.now(), refno))

            # 生成新的審批鏈接
            new_token = secrets.token_urlsafe(32)
            expired_at = datetime.now() + timedelta(days=7)
            
            link_query = """
            INSERT INTO approval_links (refno, token, created_at, expired_at, approvestep)
            VALUES (%s, %s, %s, %s, 2)
            """
            cursor.execute(link_query, (refno, new_token, datetime.now(), expired_at))
            new_approval_link = f"{Config.BASE_URL}/quick_approve_expense/{new_token}"  # 修正鏈接生成

            # 獲取 mange 的郵箱
            cursor.execute("SELECT email FROM user WHERE username = %s", (mange,))
            mange_result = cursor.fetchone()
            print(f"Mange email query result: {mange_result}")  # 添加日誌

            if mange_result and mange_result['email']:
                mange_email = mange_result['email']
                print(f"Sending email to mange: {mange_email}")  # 添加日誌
                try:
                    sendemail(
                        "expenseclaim",
                        mange_email,
                        applicant,
                        mange,
                        refno,
                        new_approval_link,
                        total_amount
                    )
                    print("Email sent successfully to mange")  # 添加日誌
                except Exception as mail_error:
                    print(f"Error sending email to mange: {str(mail_error)}")  # 添加日誌
            else:
                print("Mange email not found")  # 添加日誌

        # 標記當前鏈接為已使用
        cursor.execute(
            "UPDATE approval_links SET is_used = TRUE WHERE token = %s",
            (token,)
        )

        db.commit()
        return render_template('quick_approve_success.html', refno=refno)

    except Exception as e:
        db.rollback()
        print(f"Error in quick_approve_expense: {str(e)}")  # 添加日誌
        return str(e), 500
    finally:
        close_db_connection(db, cursor)

@app.route('/s_expenses_claim')
@login_required
def s_expenses_claim():
    db, cursor = get_db_connection()
    try:
        # 獲取用戶的所有費用申請記錄
        query = """
        SELECT e.*, 
               GROUP_CONCAT(DISTINCT ei.expense_type) as expense_types,
               GROUP_CONCAT(DISTINCT ei.description) as descriptions
        FROM eformexpense e
        LEFT JOIN expense_items ei ON e.refno = ei.refno
        WHERE e.username = %s
        GROUP BY e.refno
        ORDER BY e.applytime DESC
        """
        cursor.execute(query, (g.username,))
        expense_claims = cursor.fetchall()
        
        return render_template('s_expenses_claim.html', 
                             username=g.username,
                             is_approver=g.is_approver,
                             is_hr=g.is_hr,
                             expense_claims=expense_claims)
    finally:
        close_db_connection(db, cursor)

@app.route('/withdraw_expense', methods=['POST'])
@login_required
def withdraw_expense():
    data = request.get_json()
    refno = data.get('refno')
    
    if not refno:
        print("Error: No refno provided")  # 添加日誌
        return jsonify({
            'status': 'error',
            'message': '未提供參考編號'
        }), 400
    
    print(f"Processing withdrawal for refno: {refno}")  # 添加日誌
    
    db, cursor = get_db_connection()
    try:
        # 檢查是否是本人的申請且狀態為Pending
        query = """
        SELECT approver, status FROM eformexpense 
        WHERE refno = %s AND username = %s
        """
        cursor.execute(query, (refno, g.username))
        result = cursor.fetchone()
        
        if not result:
            print(f"Error: No expense claim found for refno {refno}")  # 添加日誌
            return jsonify({
                'status': 'error',
                'message': '找不到此申請記錄'
            }), 404
            
        if result['status'] != 'Pending':
            print(f"Error: Cannot withdraw claim with status {result['status']}")  # 添加日誌
            return jsonify({
                'status': 'error',
                'message': '只能撤回待審批的申請'
            }), 400
            
        approver = result['approver']
        print(f"Approver for refno {refno}: {approver}")  # 添加日誌
        
        try:
            # 更新狀態為Withdrawn
            update_query = """
            UPDATE eformexpense 
            SET status = 'Withdrawn'
            WHERE refno = %s AND username = %s AND status = 'Pending'
            """
            cursor.execute(update_query, (refno, g.username))
            
            if cursor.rowcount == 0:
                print(f"Error: No rows updated for refno {refno}")  # 添加日誌
                raise Exception('更新申請狀態失敗')
            
            # 撤銷所有未使用的快速批准鏈接
            invalidate_links_query = """
            UPDATE approval_links 
            SET expired_at = NOW(), 
                is_used = TRUE 
            WHERE refno = %s 
            AND is_used = FALSE 
            AND expired_at > NOW()
            """
            cursor.execute(invalidate_links_query, (refno,))
            print(f"Invalidated {cursor.rowcount} approval links")  # 添加日誌
            
            db.commit()
            print(f"Successfully withdrew expense claim {refno}")  # 添加日誌
            
            return jsonify({
                'status': 'success',
                'message': '申請已成功撤回'
            })
            
        except Exception as update_error:
            print(f"Error during database update: {str(update_error)}")  # 添加日誌
            raise update_error
            
    except Exception as e:
        db.rollback()
        print(f"Error in withdraw_expense: {str(e)}")  # 添加日誌
        return jsonify({
            'status': 'error',
            'message': f'撤回申請時發生錯誤: {str(e)}'
        }), 500
    finally:
        close_db_connection(db, cursor)

@app.route('/a_expenses_claim')
@login_required
def a_expenses_claim():
    if not g.is_approver:
        return "授權訪問", 403
        
    db, cursor = get_db_connection()
    try:
        # 獲取待審批的費用申請
        query = """
        SELECT e.*, 
               GROUP_CONCAT(DISTINCT ei.expense_type) as expense_types,
               GROUP_CONCAT(DISTINCT ei.description) as descriptions,
               GROUP_CONCAT(DISTINCT ei.expense_date) as expense_dates,
               GROUP_CONCAT(DISTINCT ei.amount) as expense_amounts,
               u.department
        FROM eformexpense e
        LEFT JOIN expense_items ei ON e.refno = ei.refno
        LEFT JOIN user u ON e.username = u.username
        WHERE (e.approver = %s) 
        AND e.status = 'Pending'
        GROUP BY e.refno
        ORDER BY e.applytime DESC
        """
        cursor.execute(query, (g.username,))
        expense_claims = cursor.fetchall()
        
        return render_template('a_expenses_claim.html',
                             username=g.username,
                             is_approver=g.is_approver,
                             is_hr=g.is_hr,
                             expense_claims=expense_claims)
    finally:
        close_db_connection(db, cursor)

@app.route('/get_expense_details/<refno>')
@login_required
def get_expense_details(refno):
    if not g.is_approver:
        return jsonify({'error': '未授權訪問'}), 403
        
    db, cursor = get_db_connection()
    try:
        # 獲取費用申請���細信息
        items_query = """
        SELECT expense_date, expense_type, description, amount
        FROM expense_items
        WHERE refno = %s
        ORDER BY expense_date
        """
        cursor.execute(items_query, (refno,))
        items = cursor.fetchall()
        
        # 獲取附件信息
        main_query = """
        SELECT attachments
        FROM eformexpense
        WHERE refno = %s
        """
        cursor.execute(main_query, (refno,))
        result = cursor.fetchone()
        attachments = result['attachments'].split(',') if result and result['attachments'] else []
        
        return jsonify({
            'items': [dict(item) for item in items],
            'attachments': attachments
        })
    finally:
        close_db_connection(db, cursor)

@app.route('/approve_expense', methods=['POST'])
@login_required
def approve_expense():
    if not g.is_approver:
        return jsonify({'error': '未授權訪問'}), 403
        
    data = request.get_json()
    refno = data.get('refno')
    
    db, cursor = get_db_connection()
    try:
        # 檢查當前用戶是否為審批人，並獲取相關信息
        query = """
        SELECT e.*, 
               u.email as applicant_email, 
               u.username as applicant_name,
               u.mange,
               (SELECT email FROM user WHERE username = u.mange) as mange_email
        FROM eformexpense e
        JOIN user u ON e.username = u.username
        WHERE e.refno = %s AND e.approver = %s
        """
        cursor.execute(query, (refno, g.username))
        result = cursor.fetchone()
        
        if not result:
            return jsonify({'error': '未找到相關申請或無權限審批'}), 404

        mange = result['mange']
        
        # 如果當前審批人是部門主管（第一次審批）
        if result['approvedate'] is None:
            # 更新第一次審批時間
            update_query = """
            UPDATE eformexpense 
            SET approvedate = %s,
                approver = %s
            WHERE refno = %s
            """
            cursor.execute(update_query, (datetime.now(), mange, refno))
            
            # 生成新的審批鏈接
            token = secrets.token_urlsafe(32)
            expired_at = datetime.now() + timedelta(days=7)
            
            link_query = """
            INSERT INTO approval_links (refno, token, created_at, expired_at, approvestep)
            VALUES (%s, %s, %s, %s, 2)
            """
            cursor.execute(link_query, (refno, token, datetime.now(), expired_at))
            approval_link = f"{Config.BASE_URL}/quick_approve_expense/{token}"
            
            # 發送郵件給 mange
            if result['mange_email']:
                sendemail(
                    "expenseclaim",
                    result['mange_email'],
                    result['applicant_name'],
                    mange,
                    refno,
                    approval_link,
                    result['total_amount']
                )
        
        # 如果當前審批人是 mange（最終審批）
        elif g.username == mange:
            update_query = """
            UPDATE eformexpense 
            SET status = 'Approved',
                approvedate2 = %s
            WHERE refno = %s
            """
            cursor.execute(update_query, (datetime.now(), refno))
            
            # 發送通知給申請人
            sendemail(
                "expenseclaim_approved",
                result['applicant_email'],
                result['applicant_name'],
                g.username,
                refno
            )
        
        db.commit()
        return jsonify({'message': 'Approval successful'})
        
    except Exception as e:
        db.rollback()
        print(f"Error in approve_expense: {str(e)}")  # 添加日誌
        return jsonify({'error': str(e)}), 500
    finally:
        close_db_connection(db, cursor)

@app.route('/reject_expense', methods=['POST'])
@login_required
def reject_expense():
    if not g.is_approver:
        return jsonify({'error': 'No permission to approve'}), 403
        
    data = request.get_json()
    refno = data.get('refno')
    
    db, cursor = get_db_connection()
    try:
        # 檢查當前用戶是否為審批人
        query = """
        SELECT e.*, u.email as applicant_email, u.username as applicant_name
        FROM eformexpense e
        JOIN user u ON e.username = u.username
        WHERE e.refno = %s AND (e.approver = %s)
        """
        cursor.execute(query, (refno, g.username,))
        result = cursor.fetchone()
        
        if not result:
            return jsonify({'error': 'No related application or no permission to approve'}), 404
            
        # 更新狀態為拒絕
        update_query = """
        UPDATE eformexpense 
        SET status = 'Rejected'
        WHERE refno = %s
        """
        cursor.execute(update_query, (refno,))
        
        # 發送拒絕通知郵件給申請人
        sendemail(
            "expenseclaim_reject",  # 郵件模板名稱
            result['applicant_email'],  # 收件人郵箱
            result['applicant_name'],   # 申請人姓名
            g.username,                 # 審批人姓名
            refno                       # 申請編號
        )
        
        db.commit()
        return jsonify({'message': 'Application rejected'})
        
    except Exception as e:
        db.rollback()
        return jsonify({'error': str(e)}), 500
    finally:
        close_db_connection(db, cursor)

@app.route('/change_password', methods=['POST'])
@login_required
def change_password():
    data = request.get_json()
    old_password = data.get('oldPassword')
    new_password = data.get('newPassword')
    if session['loginname'] == '123' or session['loginname'] == 'usagi' or session['loginname'] == 'bg':
        return jsonify({
            'status': 'info',
            'message': 'this is demo account, no change password'
        }), 400

    if not old_password or not new_password:
        return jsonify({
            'status': 'error',
            'message': 'Please provide all necessary password information'
        }), 400
    
    db, cursor = get_db_connection()
    try:
        # 驗證舊密碼
        query = """
        SELECT 1 FROM user 
        WHERE loginname = %s AND password = %s
        """
        cursor.execute(query, (session['loginname'], old_password))
        if not cursor.fetchone():
            return jsonify({
                'status': 'error',
                'message': 'Current password is incorrect'
            }), 400
        
        # 更新新密碼
        update_query = """
        UPDATE user 
        SET password = %s 
        WHERE loginname = %s
        """
        cursor.execute(update_query, (new_password, session['loginname']))
        db.commit()
        
        return jsonify({
            'status': 'success',
            'message': 'Password changed successfully'
        })
        
    except Exception as e:
        db.rollback()
        return jsonify({
            'status': 'error',
            'message': str(e)
        }), 500
    finally:
        close_db_connection(db, cursor)

if __name__ == '__main__':
    app.run(debug=True)