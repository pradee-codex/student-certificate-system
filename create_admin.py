
from firebase_config import db
from werkzeug.security import generate_password_hash

# Check whether admin already exists
existing = db.collection("users").where(
    "username", "==", "admin"
).limit(1).get()

if existing:
    print("Admin account already exists!")
else:
    admin_data = {
        "id": 1,
        "username": "admin",
        "password": generate_password_hash("1234"),
        "role": "admin",
        "profile_photo": "",
        "full_name": "Admin",
        "email": "",
        "phone": ""
    }

    db.collection("users").document("1").set(admin_data)

    print("Admin account created successfully!")
