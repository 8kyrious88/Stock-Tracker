import keyring, getpass
from main import SERVICE 

user = input("Email Address:")
pw = getpass.getpass("App password (hidden):")
keyring.set_password(SERVICE, user, pw)
print("Saved.")