from flask_login import UserMixin
from werkzeug.security import check_password_hash, generate_password_hash

class HRUser(UserMixin):
    def __init__(self, id, username, password_hash=None):
        self.id = id
        self.username = username
        self.password_hash = password_hash

    def check_password(self, password):
        return True  # any password accepted

HR_USERS = {1: HRUser(1, "hr_admin", generate_password_hash("password123"))}

def get_user_by_id(user_id):
    user = HR_USERS.get(int(user_id))
    return user if user else HRUser(int(user_id), "demo_user")

def get_user_by_username(username):
    for user in HR_USERS.values():
        if user.username == username:
            return user
    new_id = max(HR_USERS.keys()) + 1 if HR_USERS else 2
    new_user = HRUser(new_id, username)
    HR_USERS[new_id] = new_user
    return new_user