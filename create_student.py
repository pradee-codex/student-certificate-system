
from firebase_config import db
from werkzeug.security import generate_password_hash


# =========================================
# STUDENT DETAILS
# =========================================

USERNAME = "student"
PASSWORD = "1234"

STUDENT_NAME = "Ram"
REGISTER_NO = "71382507016"
DEPARTMENT = "AIDS"


# =========================================
# GENERATE NEXT ID
# =========================================

def next_id(collection, field):

    values = []

    for doc in collection.stream():

        data = doc.to_dict() or {}
        value = data.get(field)

        try:
            values.append(int(value))
        except (TypeError, ValueError):
            continue

    return max(values, default=0) + 1


# =========================================
# CHECK EXISTING USERNAME
# =========================================

users_collection = db.collection("users")
students_collection = db.collection("students")

for doc in users_collection.stream():

    data = doc.to_dict() or {}

    if data.get("username") == USERNAME:

        print("ERROR: Username already exists!")
        raise SystemExit


# =========================================
# CHECK EXISTING REGISTER NUMBER
# =========================================

for doc in students_collection.stream():

    data = doc.to_dict() or {}

    if str(data.get("register_no", "")) == REGISTER_NO:

        print("ERROR: Register number already exists!")
        raise SystemExit


# =========================================
# GENERATE IDS
# =========================================

user_id = next_id(users_collection, "id")

student_id = next_id(
    students_collection,
    "student_id"
)


# =========================================
# CREATE USER ACCOUNT
# =========================================

user_data = {

    "id": user_id,

    "username": USERNAME,

    "password": generate_password_hash(PASSWORD),

    "role": "student",

    "full_name": STUDENT_NAME,

    "email": "",

    "phone": "",

    "profile_photo": ""
}


# =========================================
# CREATE STUDENT PROFILE
# =========================================

student_data = {

    "student_id": student_id,

    "user_id": user_id,

    "register_no": REGISTER_NO,

    "student_name": STUDENT_NAME,

    "department": DEPARTMENT,

    "year": None,

    "batch": "",

    "section": None,

    "email": "",

    "phone": "",

    "profile_photo": ""
}


# =========================================
# SAVE BOTH DOCUMENTS
# =========================================

try:

    users_collection.document(
        str(user_id)
    ).set(user_data)

    students_collection.document(
        str(student_id)
    ).set(student_data)

    print("----------------------------------")
    print("STUDENT ACCOUNT CREATED SUCCESSFULLY!")
    print("----------------------------------")

    print("Student ID:", student_id)
    print("User ID:", user_id)
    print("Name:", STUDENT_NAME)
    print("Username:", USERNAME)
    print("Register Number:", REGISTER_NO)
    print("Department:", DEPARTMENT)

except Exception as e:

    # Remove the user document if student creation fails.
    users_collection.document(
        str(user_id)
    ).delete()

    print("STUDENT CREATION FAILED!")
    print("Error:", str(e))
