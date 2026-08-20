from database import get_connection
from app import ContractApp

if __name__ == "__main__":
    try:
        conn = get_connection()
        with conn.cursor() as cur:
            for col, typ in [("payment_terms", "VARCHAR(200)"), ("delivery_days", "VARCHAR(100)")]:
                cur.execute(f"""
                    DO $$ BEGIN
                        ALTER TABLE contracts ADD COLUMN IF NOT EXISTS {col} {typ};
                    EXCEPTION WHEN duplicate_column THEN NULL;
                    END $$;
                """)
        conn.commit()
        conn.close()
    except Exception:
        pass
    ContractApp().run()