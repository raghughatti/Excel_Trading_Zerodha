"""
Created on Thu Feb 23 12:45:05 2023
@author: rajiv gupta
"""

import requests, json, pyotp
from kiteext import KiteExt
from urllib.parse import urlparse
from urllib.parse import parse_qs
from keys import *

def login():
    # Use the direct authentication method that works with KiteExt
    kite = KiteExt()
    
    # Generate TOTP
    totp = pyotp.TOTP(totp_key)
    current_otp = totp.now()
    
    # Login with credentials
    enctoken, public_token = kite.login_with_credentials(
        userid=user_id,
        password=user_password,
        twofa=current_otp
    )
    
    return kite