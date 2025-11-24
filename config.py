import os

class Config:
    SECRET_KEY = "change_this_secret_key_123"
    SQLALCHEMY_DATABASE_URI = "mysql+pymysql://jntua_user:StrongPassword123@localhost/jntua_attendance"
    SQLALCHEMY_TRACK_MODIFICATIONS = False
