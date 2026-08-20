import psycopg2
import psycopg2.extras

DB_CONFIG = {
    "host":     "localhost",
    "port":     5432,
    "dbname":   "Respirator",
    "user":     "postgres",
    "password": "1234",
}


def get_connection():
    try:
        conn = psycopg2.connect(**DB_CONFIG)
        conn.autocommit = False
        return conn
    except Exception as e:
        import tkinter.messagebox as messagebox
        messagebox.showerror("Ошибка БД", f"Не удалось подключиться к PostgreSQL:\n{e}")
        raise SystemExit


def log_action(conn, user_id, action, entity_type, entity_id=None):
    with conn.cursor() as cur:
        cur.execute(
            "INSERT INTO audit_log (user_id, action, entity_type, entity_id) VALUES (%s,%s,%s,%s)",
            (user_id, action, entity_type, entity_id),
        )