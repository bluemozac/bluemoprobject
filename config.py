import os

class Config:
    # 基礎路徑配置
    BASE_DIR = os.path.abspath(os.path.dirname(__file__))
    
    # 文件上傳配置
    UPLOAD_FOLDER = os.path.join('userupload')
   # UPLOAD_FOLDER2 = os.path.join('userupload', 'expense')
    ALLOWED_EXTENSIONS = {'pdf', 'doc', 'docx', 'jpg', 'jpeg', 'png'}
    MAX_CONTENT_LENGTH = 20 * 1024 * 1024  # 20MB
    
    # 應用配置
    SECRET_KEY = '1234567890'
    SERVER_HOST = 'workflow.bluemo.org'
    SERVER_PORT = 1234
    # 構建 BASE_URL
    BASE_URL = f'http://{SERVER_HOST}:{SERVER_PORT}'
   
    
    # 郵件配置
    SMTP_SERVER = 'smtp.gmail.com'
    SMTP_PORT = 587
    SMTP_SENDER = 'a34983438@gmail.com'
    SMTP_PASSWORD = 'ofblonfksdqmytcw'
    
    # 郵件開關設置
    #EMAIL_ENABLED = True  # 設置為 False 將停止所有郵件發送
    EMAIL_ENABLED = False  # 設置為 False 將停止所有郵件發送
    @staticmethod
    def get_approval_link(token):
        return f"http://{Config.SERVER_HOST}:{Config.SERVER_PORT}/quick_approve/{token}" 