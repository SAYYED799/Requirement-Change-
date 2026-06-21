import os
from app.database import engine
from app import models

# Get the actual path to the SQLite file
db_path = "srs_db.sqlite"
if os.path.exists(db_path):
    print(f"Deleting DB file at {db_path}...")
    os.remove(db_path)
else:
    print(f"DB file not found at {db_path}")

print("Recreating database schema...")
models.Base.metadata.create_all(bind=engine)
print("Database schema successfully recreated.")
