
from firebase_config import db
from werkzeug.security import generate_password_hash

username = "sivabalan.aids@sritcbe.ac.in"
password = "aids"
hod_name = "Sivabalan"
department = "AIDS"

# Check existing user
existing = db.collection("users").where(
    "username", "==", username
).limit(1).get()

if existing:
    print("HOD user already exists!")
else:
    user_id = fs_next_id = 2

    # Generate unique user ID
    users = db.collection("users").stream()
    ids = [
        int(doc.to_dict().get("id", 0))
        for doc in users
        if str(doc.to_dict().get("id", "")).isdigit()
    ]
    user_id = max(ids, default=0) + 1

    db.collection("users").document(str(user_id)).set({
        "id": user_id,
        "username": username,
        "password": generate_password_hash(password),
        "role": "hod",
        "full_name": hod_name,
        "profile_photo": "",
        "email": username,
        "phone": ""
    })

    hod_id = user_id

    db.collection("hods").document(str(hod_id)).set({
        "hod_id": hod_id,
        "user_id": user_id,
        "hod_name": hod_name,
        "department": department,
        "email": username,
        "phone": "",
        "profile_photo": ""
    })

    print("HOD account created successfully!")
    print("Username:", username)
    print("Department:", department)
