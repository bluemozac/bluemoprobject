import mysql.connector
from mysql.connector import Error

def get_db_connection():
    """
    創建並返回數據庫連接
    返回: (connection, cursor) 元組，如果連接失敗則返回 (None, None)
    """
    try:
        connection = mysql.connector.connect(
            host="localhost",
            user="root",
            password="root",
            database="bmworkflow"
        )
        cursor = connection.cursor(dictionary=True)
        return connection, cursor
    except Error as e:
        print(f"數據庫連接錯誤: {e}")
        return None, None

def close_db_connection(connection, cursor):
    """
    關閉數據庫連接和游標
    """
    if cursor:
        cursor.close()
    if connection:
        connection.close() 