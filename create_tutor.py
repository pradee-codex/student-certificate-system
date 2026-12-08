
from firebase_config import db
from werkzeug.security import generate_password_hash

USERNAME = "yogabalajee.aids@sritcbe.ac.in"
PASSWORD = "ai2026"
TUTOR_NAME = "Yogabalajee"
DEPARTMENT = "AIDS"


def next_id(collection, field):
    docs = collection.stream()
    ids = []

    for doc in docs:
        value = doc.to_dict().get(field)
        try:
            ids.append(int(value))
        except (TypeError, ValueError):
            pass

    return max(ids, default=0) + 1


# Check existing username
users = db.collection("users").stream()

for doc in users:
    data = doc.to_dict()
    if data.get("username") == USERNAME:
        print("Username already exists!")
        raise SystemExit

# Generate IDs
user_id = next_id(db.collection("users"), "id")
tutor_id = next_id(db.collection("tutors"), "tutor_id")

# Create User account
user_data = {
    "id": user_id,
    "username": USERNAME,
    "password": generate_password_hash(PASSWORD),
    "role": "tutor",
    "full_name": TUTOR_NAME,
    "email": USERNAME,
    "phone": "",
    "profile_photo": ""
}

db.collection("users").document(str(user_id)).set(user_data)

# Create Tutor profile
tutor_data = {
    "tutor_id": tutor_id,
    "user_id": user_id,
    "tutor_name": TUTOR_NAME,
    "department": DEPARTMENT,
    "class_year": None,
    "section": None,
    "email": USERNAME,
    "phone": "",
    "profile_photo": ""
}

db.collection("tutors").document(str(tutor_id)).set(tutor_data)

print("Tutor account created successfully!")
print("Username:", USERNAME)
print("Department:", DEPARTMENT)
