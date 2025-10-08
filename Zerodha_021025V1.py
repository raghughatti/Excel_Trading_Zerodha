# -*- coding: utf-8 -*-
"""
Zerodha Trading Terminal V3 - Fully Optimized Version
Created on Fri Oct 14 09:13:23 2022

This tool fetches option chain data and provides a trade terminal with web socket integration
for low latency trading without API restrictions.

Contact details:
- Telegram Channel: https://t.me/pythontrader
- Developer Telegram: https://t.me/pythontrader_admin
- Gmail: mnkumar2020@gmail.com 
- Whatsapp: 9470669031 
- Youtube: youtube.com/@pythontraders

Disclaimer: Educational purposes only. Consult your financial adviser before trading.
Developer is not responsible for any profit/loss.

Features:
1. Trade terminal for paper/real trading
2. Target/SL management with trailing SL
3. Voice and Telegram notifications
4. Order book management
5. Position management
6. Dual option chains with live Greeks
"""

# =============================================================================
# IMPORTS AND AUTO-INSTALLATION
# =============================================================================

import warnings
warnings.filterwarnings("ignore")

# Core Python libraries
import os
import json
import sys
import logging
import copy
import threading
from threading import Thread
from datetime import datetime as dt, timedelta, time
from time import sleep
import platform

def install_and_import(package_name, import_name=None):
    """Install and import a package if not available"""
    import_name = import_name or package_name
    try:
        return __import__(import_name)
    except (ModuleNotFoundError, ImportError):
        print(f"{package_name} module not found - installing...")
        os.system(f"{sys.executable} -m pip install -U {package_name}")
        return __import__(import_name)

# Auto-install and import required packages
try:
    from tzlocal import get_localzone
except (ModuleNotFoundError, ImportError):
    print("tzlocal module not found")
    os.system(f"{sys.executable} -m pip install -U tzlocal")
    from tzlocal import get_localzone

try:
    import numpy as np 
except (ModuleNotFoundError, ImportError):
    print("numpy module not found")
    os.system(f"{sys.executable} -m pip install -U numpy")
    import numpy as np 

try:
    import requests
except (ModuleNotFoundError, ImportError):
    print("requests module not found")
    os.system(f"{sys.executable} -m pip install -U requests")
    import requests

try:
    import pyotp
except (ModuleNotFoundError, ImportError):
    print("pyotp module not found")
    os.system(f"{sys.executable} -m pip install -U pyotp")
    import pyotp

try:
    import xlwings as xw
except (ModuleNotFoundError, ImportError):
    print("xlwings module not found")
    os.system(f"{sys.executable} -m pip install -U xlwings")
    import xlwings as xw

try:
    import pyttsx3
except (ModuleNotFoundError, ImportError):
    os.system(f"{sys.executable} -m pip install -U pyttsx3")
    import pyttsx3

try:
    import psutil
except (ModuleNotFoundError, ImportError):
    print("psutil module not found")
    os.system(f"{sys.executable} -m pip install -U psutil")
    import psutil

try:
    import pandas as pd
except (ModuleNotFoundError, ImportError):
    print("pandas module not found")
    os.system(f"{sys.executable} -m pip install -U pandas")
    import pandas as pd

# Import KiteExt and Greeks calculation
from kiteext import KiteExt

try:
    from GetIVGreeks import DayCountType, ExpType, TryMatchWith, CalcIvGreeks
except ImportError:
    exec(
        __import__("requests")
        .get(
            "https://gist.githubusercontent.com/ShabbirHasan1"
            + "/7695687d87053c7e3df46810ab2e3046"
            + "/raw/30551841a3fd3641c8416266fd27c5254d2150b3"
            + "/GetIVGreeks.py"
        )
        .text
    )

print("HI welcome")

# =============================================================================
# GLOBAL CONFIGURATION AND VARIABLES
# =============================================================================

# Trading configuration
Market_Safety = 1
# TradeTerminalFileName will be set via command line argument or default to 'Zerodha_Trade_Terminal_V3.xlsm'
TradeTerminalFileName = 'Zerodha_Trade_Terminal_V3.xlsm'

# Global data storage
SYMBOLDICT = {}
live_data = {}
Token_yet_to_subscribe = []
Telegram_Message = ["Welcome to Excel Trader excel based trade terminal", "Have a Good Day"]
Voice_Message = []
TelegramBotCredential = None
ReceiverTelegramID = None

# Add debugging for live_data
print("Initializing global variables")
print(f"live_data type: {type(live_data)}")
print(f"Token_yet_to_subscribe type: {type(Token_yet_to_subscribe)}")

# Trading system globals
df_orderbook = pd.DataFrame()
df_openPosition = pd.DataFrame()
df_instrument = pd.DataFrame()  # Add this line
LimitOrderBook = {}
prev_day_oi = {} 
prev_day_oi_pro = {} 
stop_get_oi_thread = False
stop_get_oi_pro_thread = False

# Symbol mapping for spot instruments
Symbol_spot = {
    "NIFTY": {"Exchange": "NSE", "Name": "NIFTY 50"},
    "BANKNIFTY": {"Exchange": "NSE", "Name": "NIFTY BANK"},
    "FINNIFTY": {"Exchange": "NSE", "Name": "NIFTY FIN SERVICE"},
    "MIDCPNIFTY": {"Exchange": "NSE", "Name": "NIFTY MID SELECT"},
    "SENSEX": {"Exchange": "BSE", "Name": "SENSEX"},
    "BANKEX": {"Exchange": "BSE", "Name": "BANKEX"}
}

# =============================================================================
# UTILITY FUNCTIONS
# =============================================================================

def Text2Speech(Text):
    """Convert text to speech with error handling"""
    try:
        engine = pyttsx3.init()
        voices = engine.getProperty('voices')
        if isinstance(voices, (list, tuple)) and len(voices) > 1:
            try:
                engine.setProperty('voice', voices[1].id)
            except Exception:
                pass
        engine.setProperty('rate', 160)
        engine.say(Text)
        engine.runAndWait()
        del engine
    except Exception:
        # Silently handle voice module issues
        pass

# Welcome message
try:
    Text2Speech("Welcome to excel trader trade terminal tool, have a nice day. Hope u r enjoying our work")
except Exception:
    # Silently handle any Text2Speech issues that might interfere with input
    pass
print("Welcome to excel trader trade terminal tool, have a nice day. Hope u r enjoying our work")

def SendMessageToTelegram(Message):
    """Send notification message to Telegram"""
    global TelegramBotCredential, ReceiverTelegramID
    try:
        if not TelegramBotCredential or not ReceiverTelegramID:
            return
        
        Url = "https://api.telegram.org/bot" + str(TelegramBotCredential) + "/sendMessage?chat_id=" + str(ReceiverTelegramID)
        textdata = {"text": Message}
        response = requests.request("POST", Url, params=textdata)
    except Exception:
        # Silently handle telegram errors
        pass

# =============================================================================
# ZERODHA LOGIN AND AUTHENTICATION
# =============================================================================

def Zerodha_login():
    """Handle Zerodha authentication using Keys.py credentials"""
    print("I am inside Zerodha_login")
    global kite, excel_master
    global TelegramBotCredential, ReceiverTelegramID
    global UserID, client_name
    
    isConnected = 0
    Credential_sheet = None
    
    try:
        Credential_sheet = excel_master.sheets['User_Credential']
        
        # Get Telegram credentials from Excel
        TelegramBotCredential = str(Credential_sheet.range("b8").value)
        ReceiverTelegramID = str(Credential_sheet.range("b9").value)
        index = ReceiverTelegramID.find(".")
        if index != -1:
            ReceiverTelegramID = ReceiverTelegramID[:len(ReceiverTelegramID)-2]
        
        # Set up Excel sheet headers and styling
        Credential_sheet.range('a1').value = 'Welcome To Excel Trader'
        Credential_sheet.range('a1').color = (46, 132, 198)
        Credential_sheet.range('a11').value = 'Tool developed by ExcelTrader, Please follow us on social media site for more tools or freelancing work'
        Credential_sheet.range('a11').color = (46, 132, 198)
        Credential_sheet.range('b12').value = 'https://www.youtube.com/@pythontraders'
        Credential_sheet.range('b13').value = 'https://www.t.me/pythontrader'
        Credential_sheet.range('b12:b13').color = (220, 214, 32)
        
        # Initialize kite object
        kite = KiteExt()
        
        # Bypass Excel credentials and use Keys.py directly
        print("Bypassing Excel credentials and using Keys.py directly...")
        try:
            # Import credentials from Keys.py
            from keys import user_id, user_password, totp_key
            
            print(f"Using credentials from Keys.py for user: {user_id}")
            
            # Use direct authentication with KiteExt
            UserID = user_id
            Password = user_password
            Totp = totp_key
            
            # Generate TOTP
            pin = pyotp.TOTP(Totp).now()
            twoFA = f"{int(pin):06d}" if len(pin) <= 5 else pin    
            
            print(f"UserID={UserID},Password={'*' * len(Password)},Totp={'*' * len(Totp)},twoFA={twoFA}")
            
            enctoken, public_token = kite.login_with_credentials(userid=UserID, password=Password, twofa=twoFA)
            
            # Get profile information (with error handling)
            try:
                Profile = kite.profile()
                if isinstance(Profile, dict):
                    client_name = Profile.get('user_name', 'Unknown')
                    UserID = Profile['user_id']
                    
                    Welcome_Message = "Login Successful, Welcome " + str(client_name) + " (via Keys.py)"
                    
                    Credential_sheet.range('c2').value = Welcome_Message
                    Credential_sheet.range('c2').color = (118, 224, 280)
                    isConnected = 1
                    print(f"✅ Login successful! Welcome {client_name} ({UserID})")
                else:
                    # Even if profile fails, we can still proceed with basic authentication
                    client_name = "User"
                    Welcome_Message = "Login Successful (Profile Unavailable) via Keys.py"
                    Credential_sheet.range('c2').value = Welcome_Message
                    Credential_sheet.range('c2').color = (118, 224, 280)
                    isConnected = 1
                    print(f"✅ Login successful! Welcome {client_name} ({UserID})")
            except Exception as profile_error:
                # Even if profile fails, we can still proceed with basic authentication
                print(f"⚠️ Profile access failed: {profile_error}")
                client_name = "User"
                Welcome_Message = "Login Successful (Profile Unavailable) via Keys.py"
                Credential_sheet.range('c2').value = Welcome_Message
                Credential_sheet.range('c2').color = (118, 224, 280)
                isConnected = 1
                print(f"✅ Login successful! Welcome {client_name} ({UserID})")
                
        except ImportError as e:
            print(f"❌ Failed to import Keys.py: {e}")
            if Credential_sheet is not None:
                Credential_sheet.range('c2').value = f'Login Failed: {str(e)}'
                Credential_sheet.range('c2').color = (255, 0, 0)
            raise Exception("Required file (keys.py) not found")
        except Exception as e:
            print(f"❌ Login failed: {e}")
            if Credential_sheet is not None:
                Credential_sheet.range('c2').value = f'Login Failed: {str(e)}'
                Credential_sheet.range('c2').color = (255, 0, 0)
            raise Exception(f"Login failed: {str(e)}")
        
    except Exception as e:
        print(f"Error : {e}")
        print(f"Error type: {type(e)}")
        import traceback
        traceback.print_exc()
        if Credential_sheet is not None:
            Credential_sheet.range('c2').value = f'Login Failed: {str(e)}'
            Credential_sheet.range('c2').color = (255, 0, 0)

    return isConnected

# =============================================================================
# WEBSOCKET EVENT HANDLERS
# =============================================================================

def on_ticks(ws, ticks):
    """Callback to receive and process tick data"""
    global Token_yet_to_subscribe, live_data
    
    # Debug: Print when we receive ticks
    print(f"Received {len(ticks)} ticks")
    
    for stock in ticks:
        try:
            # Extract tick data with safe defaults
            volume = stock.get("volume_traded", 0)
            OI = stock.get("oi", 0)
            Vwap = stock.get("average_traded_price", 0)
            
            # Extract bid/ask prices safely
            try:
                bp1 = stock["depth"]["buy"][0]["price"]
            except (KeyError, IndexError):
                bp1 = 0
            try:
                sp1 = stock["depth"]["sell"][0]["price"]
            except (KeyError, IndexError):
                sp1 = 0
            
            # Store live data
            live_data[stock['instrument_token']] = {
                "Open": stock["ohlc"]["open"],
                "High": stock["ohlc"]["high"],
                "Low": stock["ohlc"]["low"],
                "Close": stock["ohlc"]["close"],
                "LTP": stock["last_price"],
                "Volume": volume,
                "OI": OI,
                "Vwap": Vwap,
                "change": stock.get("change", 0),
                "bp1": bp1,
                "sp1": sp1
            }
            print(f"Stored live data for token {stock['instrument_token']}: LTP={stock['last_price']}")
        except Exception as e:
            print(f"Error processing stock data: {e}")
            continue
    
    # Subscribe to new tokens if any pending
    if len(Token_yet_to_subscribe) > 0:
        try:
            print(f"Subscribing to {len(Token_yet_to_subscribe)} new tokens: {Token_yet_to_subscribe}")
            kws.subscribe(Token_yet_to_subscribe)
            kws.set_mode(ws.MODE_FULL, Token_yet_to_subscribe)
            Token_yet_to_subscribe = []
            print("Subscription completed successfully")
        except Exception as e:
            print(f"Error subscribing to tokens: {e}")
            pass

def on_connect(ws, response):
    """Callback on successful websocket connect"""
    global Initial_Subscribr_TokenList
    ws.subscribe(Initial_Subscribr_TokenList)
    ws.set_mode(ws.MODE_FULL, Initial_Subscribr_TokenList)


def on_error(ws, code, reason):
    """Handle websocket errors"""
    logging.error('Ticker errored out. code = %d, reason = %s', code, reason)

def on_close(ws, code, reason):
    """Handle websocket connection close"""
    ws.stop()

def on_order_update(ws, data):
    """Handle order update notifications"""
    logging.info('Ticker: order update %s', data)

def on_reconnect(ws, attempts_count):
    """Handle websocket reconnection"""
    logging.info("Reconnecting: {}".format(attempts_count))

def on_noreconnect(ws):
    """Handle failed reconnection"""
    logging.info("Reconnect failed.")
    
def stop_ticker():
    """Stop ticker connection"""
    logging.info('Ticker: stopping..')
    kws.close(1000, "Manual close")

def on_max_reconnect_attempts(ws):
    """Handle maximum reconnection attempts reached"""
    logging.error('Ticker max auto reconnects attempted and giving up..')

# =============================================================================
# TRADING UTILITY FUNCTIONS
# =============================================================================

def GetToken(exchange, tradingsymbol):
    """Get instrument token for given exchange and trading symbol"""
    global df_instrument
    
    try:
        Token = df_instrument[(df_instrument.tradingsymbol == tradingsymbol) & (df_instrument.exchange == exchange)].iloc[0]['instrument_token']
        print(f"Found token {Token} for {exchange}:{tradingsymbol}")
        return Token
    except Exception as e:
        print(f"Error getting token for {exchange}:{tradingsymbol} - {e}")
        return None

def GetLotSize(token):
    """Get lot size for given instrument token by looking up in instrument data"""
    global df_instrument
    
    try:
        # Look up lot size directly by token
        lot_size_data = df_instrument[df_instrument['instrument_token'] == token]
        if len(lot_size_data) > 0:
            lot_size = lot_size_data.iloc[0]['lot_size']
            print(f"Found lot size {lot_size} for token {token}")
            return lot_size
        else:
            print(f"Lot size not found for token {token}, using default value 1")
            return 1  # Default lot size
    except Exception as e:
        print(f"Error getting lot size for token {token} - {e}")
        return 1  # Default lot size

def order_status(orderid):
    """Get order status, filled quantity and average execution price"""
    filled_quantity = 0
    AverageExecutedPrice = 0
    status = "PENDING"
    global kite
    
    try:
        order_history = kite.order_history(orderid)
        if order_history:
            latest_order = order_history[-1]
            filled_quantity = latest_order.get('filled_quantity', 0)
            AverageExecutedPrice = latest_order.get('average_price', 0)
            status = latest_order.get('status', 'PENDING')
    except Exception as e:
        Message = str(e) + " : Exception occur in order_status"
    return filled_quantity, AverageExecutedPrice, status

def place_trade(tradingsymbol_exchange, quantity, transaction_type, order_type=None, price=None):
    """Place a trade order with comprehensive error handling"""
    global kite, Product_type
    
    try:
        exchange = tradingsymbol_exchange[:3]
        tradingsymbol = tradingsymbol_exchange[4:]
              
        # Determine product type
        if Product_type == 'MIS':
            product = kite.PRODUCT_MIS
        else:
            if exchange == 'NSE':
                product = kite.PRODUCT_CNC
            else:
                product = kite.PRODUCT_NRML
        
        variety = kite.VARIETY_REGULAR
        
        # Handle different order types
        price = price or 0
        trigger_price = None
        if order_type == 'MARKET':
            price = 0
            trigger_price = None
        elif order_type == 'LIMIT':
            trigger_price = None
        elif order_type == 'SL-M':
            order_type = 'SL'
            trigger_price = price
                
            # Calculate market safety adjusted price
            if transaction_type == 'BUY':
                if price is not None:
                    price = price * (100 + Market_Safety) / 100

                if exchange == 'CDS':
                    round_to = .0025
                    if price > 0:
                        result = (int(price / round_to) + 1) * round_to
                        price = float("{:.4f}".format(result))
                else:
                    round_to = .1
                    if price > 0:
                        result = (int(price / round_to) + 1) * round_to
                        price = float("{:.1f}".format(result))
            else:
                if price is not None:
                    price = price * (100 - Market_Safety) / 100
                if exchange == 'CDS':
                    round_to = .0025
                    if price > 0:
                        result = (int(price / round_to)) * round_to
                        price = float("{:.4f}".format(result))
                else:
                    round_to = .1
                    if price > 0:
                        result = (int(price / round_to)) * round_to
                        price = float("{:.1f}".format(result))
        
        Message = "Order placed for " + str(tradingsymbol) + " " + str(quantity) + " quantity " + str(transaction_type)
        print(Message)
        Telegram_Message.append(Message)
        Voice_Message.append(Message)
    
        order_id = None
        try:
            order_id = kite.place_order(
                tradingsymbol=tradingsymbol,
                exchange=exchange,
                transaction_type=transaction_type,
                quantity=int(quantity),
                price=price,
                trigger_price=trigger_price,
                variety=variety,
                order_type=order_type,
                product=product
            )
            print(f"Order id = {order_id}")
        except Exception as e:
            Message = "Order rejected with error : " + str(e)
            print(Message)
            Telegram_Message.append(Message)
        return order_id
    except Exception as e:
        Message = "Error in place_trade: " + str(e)
        print(Message)
        Telegram_Message.append(Message)
        return None

def GetMarginDetail(segment='equity'):
    """Get margin details for specified segment"""
    global kite
    try:
        Fund_Detail = kite.margins()
        if isinstance(Fund_Detail, dict) and segment in Fund_Detail:
            segment_detail = Fund_Detail[segment]
            Available_Fund = segment_detail.get('net', 0)
            utilised = segment_detail.get('utilised', {})
            Exposure_Margin = utilised.get('exposure', 0)
            SPAN_Margin = utilised.get('span', 0)
        else:
            # Fallback to equity if segment not found
            equity_detail = Fund_Detail.get('equity', {}) if isinstance(Fund_Detail, dict) else {}
            Available_Fund = equity_detail.get('net', 0)
            utilised = equity_detail.get('utilised', {})
            Exposure_Margin = utilised.get('exposure', 0)
            SPAN_Margin = utilised.get('span', 0)
        
        return float(Available_Fund), float(Exposure_Margin), float(SPAN_Margin)
    except Exception:
        # Return default values in case of error
        return 0.0, 0.0, 0.0

# =============================================================================
# POSITION AND ORDER MANAGEMENT
# =============================================================================

def start_Open_Position():
    """Main thread for position and order management"""
    excel_op = xw.Book(TradeTerminalFileName)
    op_op = excel_op.sheets("OpenPosition")
    op_tt = excel_op.sheets("Trade_Terminal")
    op_config = excel_op.sheets("Config")
    
    # Get configuration settings
    isTelegramEnable = bool(op_config.range("b3").value)
    isVoiceEnable = bool(op_config.range("b6").value)
    
    # Initialize Excel sheets
    op_tt.range("r2").value = 0
    op_op.range("a2").value = 0
    op_hold = excel_op.sheets("Holdings")
    op_op.range("b3:k500").value = None
    op_hold.range("a1:w500").value = None
    op_ob = excel_op.sheets("OrderBook")
    op_ob.range("b1:p500").value = None
    op_ob.range("a2:a500").value = None
    op_op.range("a4:a100").value = None
    
    global LimitOrderBook, df_orderbook, df_openPosition
    global kite, Telegram_Message, Voice_Message
    
    while True:
        try:
            # Update margin details for equity
            Available_Fund, Exposure_Margin, SPAN_Margin = GetMarginDetail()
            op_tt.range("a2").value = Available_Fund
            op_tt.range("b2").value = Exposure_Margin
            op_tt.range("c2").value = SPAN_Margin
            
            # Update margin details for commodity
            Available_Fund, Exposure_Margin, SPAN_Margin = GetMarginDetail('commodity')
            op_tt.range("e2").value = Available_Fund
            op_tt.range("f2").value = Exposure_Margin
            op_tt.range("g2").value = SPAN_Margin
            
            # Update positions
            df_openPosition = get_position()
            if len(df_openPosition) > 0:
                OverAllPnL = GetOverAllPnL()
                op_tt.range("r2").value = OverAllPnL
                op_op.range("a2").value = OverAllPnL
                
                if excel_op.sheets.active.name == "OpenPosition":
                    df_openPosition = RemoveUnwantedColumn(df_openPosition)
                    op_op.range("b3").options(index=False, header=True).value = df_openPosition
                    
                    # Handle kill switch
                    KillSwitch = op_op.range("d2").value
                    try:
                        Reconfirm = int(op_op.range("e2").value) if op_op.range("e2").value is not None else 0
                    except (ValueError, TypeError):
                        Reconfirm = 0
                    if KillSwitch == 'Execute' and Reconfirm == 1:
                        CloseTrade()
                        op_op.range("d2").value = False
                        op_op.range("e2").value = 0
                    else:
                        # Handle individual position square off
                        UserAction = op_op.range(f"a{4}:a{3 + len(df_openPosition)}").value
                        for i in range(0, len(df_openPosition)):
                            if UserAction and UserAction[i] in ['Square_Off', 'S']:
                                _square_off_position(df_openPosition, i, op_op, 4 + i)
            
            # Update holdings if on Holdings sheet
            if excel_op.sheets.active.name == "Holdings":
                df_holdings = getholdings()
                if len(df_holdings) > 0:
                    op_hold.range("a1").options(index=False, header=True).value = df_holdings
            
            # Update order book if on OrderBook sheet
            if excel_op.sheets.active.name == "OrderBook":
                df_orderbook = get_order_book()
                if len(df_orderbook) > 0:
                    op_ob.range("b1").options(index=False).value = df_orderbook
                    # Handle order cancellation
                    UserAction = op_ob.range(f"a{2}:a{1 + len(df_orderbook)}").value
                    if UserAction:
                        for i in range(0, len(df_orderbook)):
                            if UserAction[i] in ['CANCEL', 'C']:
                                _cancel_order(df_orderbook, i, op_ob, 2 + i)

        except Exception:
            pass
        
        # Update limit order book status
        try:
            for key, value in LimitOrderBook.items():
                if value['status'] == 'PENDING':
                    filled_quantity, Executed_price, status = order_status(key)
                    if status == 'COMPLETE':
                        value['status'] = 'COMPLETE'
                        value['Executed_price'] = Executed_price
                    elif status == 'CANCELLED':
                        value['status'] = 'CANCELLED'
                    value['Remarks'] = status
        except Exception:
            pass
        
        # Send Telegram messages
        try:
            if isTelegramEnable and len(Telegram_Message) > 0:
                SendMessageToTelegram(Telegram_Message[0])
                del Telegram_Message[0]
        except Exception:
            pass
            
        # Play voice messages
        try:
            if isVoiceEnable and len(Voice_Message) > 0:
                Text2Speech(Voice_Message[0])
                del Voice_Message[0]
        except Exception:
            pass

def _square_off_position(df_openPosition, index, op_op, row_num):
    """Helper function to square off a position"""
    global kite
    try:
        exchange = df_openPosition['exchange'].iloc[index]
        tradingsymbol = df_openPosition['tradingsymbol'].iloc[index]
        product = df_openPosition['product'].iloc[index]
        quantity = abs(df_openPosition['quantity'].iloc[index])
        
        transaction_type = 'BUY' if df_openPosition['quantity'].iloc[index] < 0 else 'SELL'
        tag = "PT user Exit"
        
        kite.place_order(
            variety='regular',
            exchange=exchange,
            tradingsymbol=tradingsymbol,
            transaction_type=transaction_type,
            quantity=quantity,
            product=product,
            order_type='MARKET',
            tag=tag
        )
        op_op.range(f"a{row_num}").value = None
    except Exception:
        pass

def _cancel_order(df_orderbook, index, op_ob, row_num):
    """Helper function to cancel an order"""
    global kite
    try:
        order_id = df_orderbook['order_id'].iloc[index]
        variety = df_orderbook['variety'].iloc[index]
        kite.cancel_order(variety=variety, order_id=order_id)
        op_ob.range(f"a{row_num}").value = None
    except Exception:
        pass

def getholdings():
    """Get current holdings"""
    global kite
    df_holdings = pd.DataFrame()
    try:
        holding = kite.holdings()
        df_holdings = pd.DataFrame(holding)
        if 'authorisation' in df_holdings.columns:
            df_holdings = df_holdings.drop(['authorisation'], axis=1)
    except Exception:
        pass
    return df_holdings
    
def CloseTrade():
    """Close all open positions"""
    global kite

    try:
        position = kite.positions()
        # Safely access the 'net' key
        if isinstance(position, dict) and 'net' in position:
            df_position_net = pd.DataFrame(position['net'])
            df_open_position_net = df_position_net[df_position_net.quantity != 0]
            
            if len(df_open_position_net) > 0:
                
                # Close short positions
                df_position_net_short = df_position_net[df_position_net.quantity < 0]
                if len(df_position_net_short) > 0:
                    for ind in df_position_net_short.index:
                        try:
                            kite.place_order(
                                variety='regular',
                                exchange=df_position_net_short['exchange'][ind],
                                tradingsymbol=df_position_net_short['tradingsymbol'][ind],
                                transaction_type='BUY',
                                quantity=abs(df_position_net_short['quantity'][ind]),
                                product=df_position_net_short['product'][ind],
                                order_type='MARKET',
                                tag="short_exit"
                            )
                        except Exception as e:
                            Message = str(e) + " : Exception occur in zerodha order placement"
                            print(Message) 
                
                # Close long positions
                df_position_net_long = df_position_net[df_position_net.quantity > 0]
                if len(df_position_net_long) > 0:
                    for ind in df_position_net_long.index:
                        try:
                            kite.place_order(
                                variety='regular',
                                exchange=df_position_net_long['exchange'][ind],
                                tradingsymbol=df_position_net_long['tradingsymbol'][ind],
                                transaction_type='SELL',
                                quantity=abs(df_position_net_long['quantity'][ind]),
                                product=df_position_net_long['product'][ind],
                                order_type='MARKET',
                                tag="long_exit"
                            )
                        except Exception as e:
                            Message = str(e) + " : Exception occur in zerodha order placement"
                            print(Message)
            else:
                Message = "No Open position found"
        else:
            Message = "No position data available"
    except Exception as e:
        Message = "Error closing trades: " + str(e)
        print(Message)

def get_position():
    """Get current positions"""
    global kite
    try:
        position = kite.positions()
        # Safely access the 'net' key
        if isinstance(position, dict) and 'net' in position:
            df_position_net = pd.DataFrame(position['net'])
            return df_position_net
        else:
            return pd.DataFrame()
    except Exception:
        return pd.DataFrame()
    
def get_order_book():
    """Get current order book"""
    global kite
    
    order_book = pd.DataFrame()
    try:
        orders = kite.orders()
        if orders and len(orders) > 0:
            order_book = pd.DataFrame(orders)
            
            # Remove unwanted columns
            columns_to_drop = [
                'meta', 'placed_by', 'validity', 'instrument_token', 'disclosed_quantity',
                'modified', 'exchange_order_id', 'parent_order_id', 'status_message',
                'status_message_raw', 'exchange_update_timestamp', 'exchange_timestamp',
                'validity_ttl', 'market_protection', 'tag', 'guid'
            ]
            existing_columns = [col for col in columns_to_drop if col in order_book.columns]
            order_book = order_book.drop(existing_columns, axis=1)
            order_book.sort_values(by='order_id', inplace=True)
            order_book = order_book.reset_index(drop=True)
    except Exception:
        pass
    return order_book

def GetOverAllPnL():
    """Calculate overall P&L from all positions"""
    global kite
    try:
        position = kite.positions()
        # Safely access the 'net' key
        if isinstance(position, dict) and 'net' in position:
            df_position_net = pd.DataFrame(position['net'])
        else:
            return 0
            
        Running_Algo_M2M = 0
        
        if len(df_position_net) > 0:
            df_position_net['LTP'] = None 
            df_position_net['Algo_realised'] = None 
            df_position_net['Algo_non_realised'] = None 
            df_position_net['Algo_M2M'] = None

            for ind in df_position_net.index: 
                try:
                    Exchange_Symbol = str(df_position_net['exchange'][ind]) + ':' + str(df_position_net['tradingsymbol'][ind]) 
                    quote_data = kite.quote([Exchange_Symbol])
                    if isinstance(quote_data, dict) and Exchange_Symbol in quote_data:
                        LTP = float(quote_data[Exchange_Symbol]['last_price']) 
                        df_position_net['LTP'][ind] = LTP
                    else:
                        LTP = 0
                        df_position_net['LTP'][ind] = LTP

                    quantity = int(df_position_net['quantity'][ind]) if df_position_net['quantity'][ind] is not None else 0
                    buy_quantity = int(df_position_net['buy_quantity'][ind]) if df_position_net['buy_quantity'][ind] is not None else 0
                    buy_price = float(df_position_net['buy_price'][ind]) if df_position_net['buy_price'][ind] is not None else 0
                    Sell_quantity = int(df_position_net['sell_quantity'][ind]) if df_position_net['sell_quantity'][ind] is not None else 0
                    sell_price = float(df_position_net['sell_price'][ind]) if df_position_net['sell_price'][ind] is not None else 0
                    multiplier = int(df_position_net['multiplier'][ind]) if df_position_net['multiplier'][ind] is not None else 1

                    if quantity == 0:  # no open position found
                        df_position_net['Algo_realised'][ind] = (sell_price - buy_price) * buy_quantity * multiplier
                        df_position_net['Algo_non_realised'][ind] = 0
                    elif quantity > 0:  # few longs position r available
                        if Sell_quantity == 0:
                            df_position_net['Algo_realised'][ind] = 0
                            df_position_net['Algo_non_realised'][ind] = (LTP - buy_price) * buy_quantity * multiplier
                        else:
                            df_position_net['Algo_realised'][ind] = (sell_price - buy_price) * Sell_quantity * multiplier
                            df_position_net['Algo_non_realised'][ind] = (LTP - buy_price) * quantity * multiplier
                    elif quantity < 0:  # few shorts position r available
                        if buy_quantity == 0:
                            df_position_net['Algo_realised'][ind] = 0
                            df_position_net['Algo_non_realised'][ind] = (sell_price - LTP) * Sell_quantity * multiplier
                        else:
                            df_position_net['Algo_realised'][ind] = (sell_price - buy_price) * buy_quantity * multiplier
                            df_position_net['Algo_non_realised'][ind] = (sell_price - LTP) * abs(quantity) * multiplier

                    df_position_net['Algo_M2M'][ind] = df_position_net['Algo_realised'][ind] + df_position_net['Algo_non_realised'][ind] 
                except Exception as e:
                    print(f"Error processing position {ind}: {e}")
                    df_position_net['LTP'][ind] = 0
                    df_position_net['Algo_realised'][ind] = 0
                    df_position_net['Algo_non_realised'][ind] = 0
                    df_position_net['Algo_M2M'][ind] = 0
        
            Running_Algo_M2M = df_position_net['Algo_M2M'].sum()
        
        return Running_Algo_M2M
    except Exception as e:
        print(f"Error in GetOverAllPnL: {e}")
        return 0
       
def RemoveUnwantedColumn(df_openPosition):
    """Remove unwanted columns from position dataframe"""
    try:
        columns_to_remove = [
            'overnight_quantity', 'multiplier', 'close_price', 'value', 'm2m',
            'buy_quantity', 'buy_price', 'buy_value', 'buy_m2m',
            'sell_quantity', 'sell_price', 'sell_value', 'sell_m2m',
            'day_buy_quantity', 'day_buy_price', 'day_buy_value',
            'day_sell_quantity', 'day_sell_price', 'day_sell_value'
        ]
        existing_columns = [col for col in columns_to_remove if col in df_openPosition.columns]
        df_openPosition = df_openPosition.drop(columns=existing_columns, axis=1)
    except Exception:
        pass
    return df_openPosition

# =============================================================================
# TRADE TERMINAL MAIN FUNCTION
# =============================================================================

def start_Trade_Terminal():
    """Main trade terminal thread - handles all trading logic"""
    global excel_TT, live_data, kws, SYMBOLDICT, Token_yet_to_subscribe
    global Product_type, Trade_Mode, Telegram_Message, Voice_Message, LimitOrderBook
    
    excel_TT = xw.Book(TradeTerminalFileName)
    tt = excel_TT.sheets("Trade_Terminal")
    
    # Initialize Excel sheet
    tt.range("a2:c2").value = 0
    tt.range("q4:s1000").value = None
    tt.range("u4:w1000").value = None
    tt.range("aa4:ac1000").value = None
    
    # Set up headers
    headers = [
        "Symbol", "Open", "High", "Low", "Close", "VWAP", "Best Buy Price",
        "Best Sell Price", "Volume", "OI", "LTP", "Percentage change", "Qty", 
        "BUY/SELL", "Entry Signal", "Entry Limit Price", "Entry Done @", 
        "Entry Order ID", "Entry Remarks", "Exit Signal", "Exit Done @", 
        "Exit Order ID", "Exit Remarks", "Target", "SL", "Trail Enable",    
        "Latest SL", "Trade Status", "PnL"
    ]
    tt.range("a3:ac3").value = headers
      
    tt.range('k1').value = 'PYTHON TRADER'
    tt.range('k1').color = (46, 132, 198)
    
    # Get trade mode
    Trade_Mode = str(tt.range('s2').value).upper() if tt.range('s2').value else 'PAPER'
    
    AlertMessage = Trade_Mode + " trade mode enabled"
    Telegram_Message.append(AlertMessage)
    Voice_Message.append(AlertMessage)
    
    subs_lst = []
    Symbol_Token = {}
    
    # Cache for lot size to avoid repeated expensive lookups
    lot_size_cache = {}
    
    # Track previous symbols to detect changes
    previous_symbols = []
    
    # Main trading loop
    while True:
        try:
            Product_type = tt.range("P2").value or 'MIS'
            
            # Get symbols and trading info from Excel
            symbols = tt.range("a4:a1000").value
            trading_info = tt.range("m4:ac1000").value
            
            # Check if symbols have changed
            symbols_changed = (symbols != previous_symbols)
            if symbols_changed:
                previous_symbols = list(symbols)  # Make a copy for comparison
            
            main_list = []
            
            idx = 0
            for i in symbols:
                lst = [None] * 11  # Initialize with 11 None values
                
                if i:
                    # Subscribe to new symbols
                    if i not in subs_lst:
                        subs_lst.append(i)
                        try:
                            exchange = i[:3]
                            tradingsymbol = i[4:]
                            Token = GetToken(exchange, tradingsymbol)
                            if Token is not None:
                                Symbol_Token[i] = int(Token)
                                Token_yet_to_subscribe.append(int(Token))
                                print(f"Symbol = {i}, Token={Token} subscribed")
                        except Exception as e:
                            print(f"Subscribe error {i} : {e}")
                    
                    # Process live data for subscribed symbols
                    if i in subs_lst and i in Symbol_Token:
                        try:
                            TokenKey = Symbol_Token[i]
                            # Make sure TokenKey is an integer to match the live_data keys
                            if isinstance(TokenKey, (int, float)):
                                TokenKey = int(TokenKey)
                            if TokenKey is not None and TokenKey in live_data:
                                lst = [
                                    live_data[TokenKey].get("Open", "-"),
                                    live_data[TokenKey].get("High", "-"),
                                    live_data[TokenKey].get("Low", "-"),
                                    live_data[TokenKey].get("Close", "-"),
                                    live_data[TokenKey].get("Vwap", "-"),
                                    live_data[TokenKey].get("bp1", "-"),
                                    live_data[TokenKey].get("sp1", "-"),
                                    live_data[TokenKey].get("Volume", "-"),
                                    live_data[TokenKey].get("OI", "-"),
                                    live_data[TokenKey].get("LTP", "-"),
                                    round(live_data[TokenKey].get("change", 0), 2)
                                ]
                                
                                # Process trading logic
                                try:
                                    if idx < len(trading_info) and trading_info[idx]:
                                        trade_info = trading_info[idx]
                                        idx_location = idx + 2
                                        
                                        if (trade_info[0] is not None and 
                                            trade_info[1] is not None and
                                            isinstance(trade_info[0], (int, float)) and 
                                            isinstance(trade_info[1], str)):
                                            
                                            LTP = live_data[TokenKey].get("LTP", 0)
                                            
                                            if Trade_Mode == 'REAL':
                                                _handle_real_trading(i, trade_info, LTP, idx_location, tt)
                                            else:
                                                _handle_paper_trading(i, trade_info, LTP, idx_location, tt)
                                                
                                except Exception:
                                    pass
                        except Exception:
                            pass
                    elif i in subs_lst:
                        # Symbol is in subs_lst but not in Symbol_Token
                        lst = ["-"] * 11
                else:
                    # For empty rows, still add empty data to maintain row alignment
                    lst = [None] * 11
                
                main_list.append(lst)
                idx += 1

            # Update Excel with live data
            tt.range("b4:l1000").value = main_list
            
            # Small delay to prevent excessive CPU usage but keep it responsive
            import time
            time.sleep(0.1)  # 100ms delay for more responsive updates
                
        except Exception:
            # Small delay on error to prevent excessive CPU usage
            import time
            time.sleep(1)

def _handle_real_trading(symbol, trade_info, LTP, row_idx, sheet):
    """Handle real trading logic"""
    global LimitOrderBook, Telegram_Message, Voice_Message
    
    if not LTP:
        return
        
    # Buy order logic
    if trade_info[1].upper() == "BUY":
        if trade_info[2] in ['True_Market', 'True_Limit_LTP', 'Limit_Below', 'Limit_Above']:
            
            # Entry logic for new trades
            if trade_info[15] not in ['Active', 'Entry_Pending', 'Exit_Pending', 'Closed'] or not trade_info[15]:
                
                if trade_info[2] == 'True_Market':
                    order_id = place_trade(symbol, int(trade_info[0]), "BUY", "MARKET")
                    _update_entry_order(sheet, row_idx, order_id, None)
                    
                elif trade_info[2] == 'True_Limit_LTP':
                    order_id = place_trade(symbol, int(trade_info[0]), "BUY", "LIMIT", LTP)
                    _update_entry_order(sheet, row_idx, order_id, None)
                    
                elif trade_info[2] == 'Limit_Below' and trade_info[3] is not None:
                    order_id = place_trade(symbol, int(trade_info[0]), "BUY", "LIMIT", trade_info[3])
                    _update_entry_order(sheet, row_idx, order_id, None)
                    
                elif trade_info[2] == 'Limit_Above' and trade_info[3] is not None:
                    order_id = place_trade(symbol, int(trade_info[0]), "BUY", "SL-M", trade_info[3])
                    _update_entry_order(sheet, row_idx, order_id, None)
            
            # Handle pending entry orders
            elif trade_info[15] == 'Entry_Pending':
                _handle_pending_entry(trade_info, sheet, row_idx, symbol)
                
            # Handle active positions
            elif trade_info[15] == 'Active':
                _handle_active_buy_position(trade_info, LTP, sheet, row_idx, symbol)
                
            # Handle pending exit orders
            elif trade_info[15] == 'Exit_Pending':
                _handle_pending_exit(trade_info, sheet, row_idx, symbol)
    
    # Sell order logic
    elif trade_info[1].upper() == "SELL":
        if trade_info[2] in ['True_Market', 'True_Limit_LTP', 'Limit_Below', 'Limit_Above']:
            
            # Entry logic for new trades
            if trade_info[15] not in ['Active', 'Entry_Pending', 'Exit_Pending', 'Closed'] or not trade_info[15]:
                if trade_info[2] == 'True_Market':
                    order_id = place_trade(symbol, int(trade_info[0]), "SELL", "MARKET")
                    _update_entry_order(sheet, row_idx, order_id, None)
                    
                elif trade_info[2] == 'True_Limit_LTP':
                    order_id = place_trade(symbol, int(trade_info[0]), "SELL", "LIMIT", LTP)
                    _update_entry_order(sheet, row_idx, order_id, None)
                    
                elif trade_info[2] == 'Limit_Above' and trade_info[3] is not None:
                    order_id = place_trade(symbol, int(trade_info[0]), "SELL", "LIMIT", trade_info[3])
                    _update_entry_order(sheet, row_idx, order_id, None)
                    
                elif trade_info[2] == 'Limit_Below' and trade_info[3] is not None:
                    order_id = place_trade(symbol, int(trade_info[0]), "SELL", "SL-M", trade_info[3])
                    _update_entry_order(sheet, row_idx, order_id, None)
            
            # Handle pending entry orders
            elif trade_info[15] == 'Entry_Pending':
                _handle_pending_entry(trade_info, sheet, row_idx, symbol)
                
            # Handle active positions
            elif trade_info[15] == 'Active':
                _handle_active_sell_position(trade_info, LTP, sheet, row_idx, symbol)
                
            # Handle pending exit orders
            elif trade_info[15] == 'Exit_Pending':
                _handle_pending_exit(trade_info, sheet, row_idx, symbol)

def _handle_paper_trading(symbol, trade_info, LTP, row_idx, sheet):
    """Handle paper trading logic"""
    
    if not LTP:
        return
        
    # Paper Buy order logic
    if trade_info[1].upper() == "BUY":
        if trade_info[2] in ['True_Market', 'True_Limit_LTP', 'Limit_Below', 'Limit_Above']:
            
            # Entry logic for new trades
            if trade_info[15] not in ['Active', 'Exit_Pending', 'Closed'] or not trade_info[15]:
                
                if trade_info[2] in ['True_Market', 'True_Limit_LTP']:
                    # Immediate execution at LTP
                    _update_paper_entry(sheet, row_idx, LTP, 'PAPER', 'Active')
                    
                elif trade_info[2] == 'Limit_Below' and trade_info[3] is not None:
                    if LTP <= trade_info[3]:
                        _update_paper_entry(sheet, row_idx, LTP, 'PAPER', 'Active')
                    elif trade_info[15] != 'Entry_Pending':
                        sheet.range(f"Ab{row_idx + 2}").value = 'Entry_Pending'
                        
                elif trade_info[2] == 'Limit_Above' and trade_info[3] is not None:
                    if LTP >= trade_info[3]:
                        _update_paper_entry(sheet, row_idx, LTP, 'PAPER', 'Active')
                    elif trade_info[15] != 'Entry_Pending':
                        sheet.range(f"Ab{row_idx + 2}").value = 'Entry_Pending'
            
            # Handle active positions
            elif trade_info[15] in ['Active', 'Exit_Pending']:
                _handle_paper_active_buy(trade_info, LTP, sheet, row_idx)
    
    # Paper Sell order logic
    elif trade_info[1].upper() == "SELL":
        if trade_info[2] in ['True_Market', 'True_Limit_LTP', 'Limit_Below', 'Limit_Above']:
            
            # Entry logic for new trades
            if trade_info[15] not in ['Active', 'Exit_Pending', 'Closed'] or not trade_info[15]:
                
                if trade_info[2] in ['True_Market', 'True_Limit_LTP']:
                    # Immediate execution at LTP
                    _update_paper_entry(sheet, row_idx, LTP, 'PAPER', 'Active')
                    
                elif trade_info[2] == 'Limit_Above' and trade_info[3] is not None:
                    if LTP >= trade_info[3]:
                        _update_paper_entry(sheet, row_idx, LTP, 'PAPER', 'Active')
                    elif trade_info[15] != 'Entry_Pending':
                        sheet.range(f"Ab{row_idx + 2}").value = 'Entry_Pending'
                        
                elif trade_info[2] == 'Limit_Below' and trade_info[3] is not None:
                    if LTP <= trade_info[3]:
                        _update_paper_entry(sheet, row_idx, LTP, 'PAPER', 'Active')
                    elif trade_info[15] != 'Entry_Pending':
                        sheet.range(f"Ab{row_idx + 2}").value = 'Entry_Pending'
            
            # Handle active positions
            elif trade_info[15] in ['Active', 'Exit_Pending']:
                _handle_paper_active_sell(trade_info, LTP, sheet, row_idx)

def _update_entry_order(sheet, row_idx, order_id, executed_price):
    """Update Excel sheet with entry order details"""
    global LimitOrderBook
    
    if order_id is None:
        sheet.range(f"O{row_idx + 2}").value = None
    else:
        LimitOrderBook.update({str(order_id): {'status': 'PENDING', 'Remarks': None, 'Executed_price': None}})
        sheet.range(f"q{row_idx + 2}").value = executed_price
        sheet.range(f"r{row_idx + 2}").value = order_id
        sheet.range(f"Ab{row_idx + 2}").value = 'Entry_Pending'
        # Clear exit fields
        for col in ['u', 'v', 'AA', 'AC']:
            sheet.range(f"{col}{row_idx + 2}").value = None

def _update_paper_entry(sheet, row_idx, price, order_id, status):
    """Update Excel sheet with paper trading entry"""
    sheet.range(f"q{row_idx + 2}").value = price
    sheet.range(f"r{row_idx + 2}").value = order_id
    sheet.range(f"Ab{row_idx + 2}").value = status
    # Clear other fields
    for col in ['u', 'v', 'AA', 'AC']:
        sheet.range(f"{col}{row_idx + 2}").value = None

def _handle_pending_entry(trade_info, sheet, row_idx, symbol):
    """Handle pending entry orders"""
    global LimitOrderBook, Telegram_Message, Voice_Message
    
    try:
        order_id = str(int(trade_info[5]))
        if order_id in LimitOrderBook:
            status = LimitOrderBook[order_id]['status']
            if status == 'COMPLETE':
                executed_price = LimitOrderBook[order_id]['Executed_price']
                sheet.range(f"q{row_idx + 2}").value = executed_price
                sheet.range(f"Ab{row_idx + 2}").value = 'Active'
                
                message = f"{int(trade_info[0])} quantity {symbol[4:]} {'Bought' if trade_info[1].upper() == 'BUY' else 'Sold'} at {executed_price}"
                Telegram_Message.append(message)
                Voice_Message.append(message)
            
            sheet.range(f"S{row_idx + 2}").value = LimitOrderBook[order_id]['Remarks']
    except Exception:
        pass

def _handle_active_buy_position(trade_info, LTP, sheet, row_idx, symbol):
    """Handle active buy positions"""
    global LimitOrderBook, Telegram_Message, Voice_Message
    
    # Calculate P&L
    pnl = (float(LTP) - float(trade_info[4])) * int(trade_info[0])
    sheet.range(f"AC{row_idx + 2}").value = pnl
    
    # Calculate trailing stop loss
    TSL = _calculate_trailing_sl_buy(trade_info, LTP)
    if TSL is not None:
        sheet.range(f"AA{row_idx + 2}").value = TSL
    
    # Check exit conditions
    if trade_info[7] == 'True_Market':
        order_id = place_trade(symbol, int(trade_info[0]), "SELL", "MARKET")
        _update_exit_order(sheet, row_idx, order_id)
        
    elif trade_info[7] == 'True_Limit_LTP':
        order_id = place_trade(symbol, int(trade_info[0]), "SELL", "LIMIT", LTP)
        _update_exit_order(sheet, row_idx, order_id)
        
    elif isinstance(trade_info[11], (int, float)) and trade_info[11] <= LTP:
        # Target hit
        order_id = place_trade(symbol, int(trade_info[0]), "SELL", "MARKET")
        _update_exit_order(sheet, row_idx, order_id)
        
    elif TSL is not None and TSL >= LTP and isinstance(trade_info[12], (int, float)):
        # Stop loss hit
        order_id = place_trade(symbol, int(trade_info[0]), "SELL", "MARKET")
        _update_exit_order(sheet, row_idx, order_id)

def _handle_active_sell_position(trade_info, LTP, sheet, row_idx, symbol):
    """Handle active sell positions"""
    global LimitOrderBook
    
    # Calculate P&L
    pnl = (float(trade_info[4]) - float(LTP)) * int(trade_info[0])
    sheet.range(f"AC{row_idx + 2}").value = pnl
    
    # Calculate trailing stop loss
    TSL = _calculate_trailing_sl_sell(trade_info, LTP)
    if TSL is not None:
        sheet.range(f"AA{row_idx + 2}").value = TSL
    
    # Check exit conditions
    if trade_info[7] == 'True_Market':
        order_id = place_trade(symbol, int(trade_info[0]), "BUY", "MARKET")
        _update_exit_order(sheet, row_idx, order_id)
        
    elif trade_info[7] == 'True_Limit_LTP':
        order_id = place_trade(symbol, int(trade_info[0]), "BUY", "LIMIT", LTP)
        _update_exit_order(sheet, row_idx, order_id)
        
    elif isinstance(trade_info[11], (int, float)) and trade_info[11] >= LTP:
        # Target hit
        order_id = place_trade(symbol, int(trade_info[0]), "BUY", "MARKET")
        _update_exit_order(sheet, row_idx, order_id)
        
    elif TSL is not None and TSL <= LTP and isinstance(trade_info[12], (int, float)):
        # Stop loss hit
        order_id = place_trade(symbol, int(trade_info[0]), "BUY", "MARKET")
        _update_exit_order(sheet, row_idx, order_id)

def _handle_paper_active_buy(trade_info, LTP, sheet, row_idx):
    """Handle active paper buy positions"""
    
    # Calculate P&L
    pnl = (float(LTP) - float(trade_info[4])) * int(trade_info[0])
    sheet.range(f"AC{row_idx + 2}").value = pnl
    
    # Calculate trailing stop loss
    TSL = _calculate_trailing_sl_buy(trade_info, LTP)
    if TSL is not None:
        sheet.range(f"AA{row_idx + 2}").value = TSL
    
    # Check exit conditions
    if (trade_info[7] in ['True_Market', 'True_Limit_LTP'] or
        (isinstance(trade_info[11], (int, float)) and trade_info[11] <= LTP) or
        (TSL is not None and TSL >= LTP and isinstance(trade_info[12], (int, float)))):
        
        # Execute paper exit
        sheet.range(f"u{row_idx + 2}").value = LTP
        sheet.range(f"v{row_idx + 2}").value = 'PAPER'
        sheet.range(f"Ab{row_idx + 2}").value = 'Closed'
        
        final_pnl = (float(LTP) - float(trade_info[4])) * int(trade_info[0])
        sheet.range(f"AC{row_idx + 2}").value = final_pnl

def _handle_paper_active_sell(trade_info, LTP, sheet, row_idx):
    """Handle active paper sell positions"""
    
    # Calculate P&L
    pnl = (float(trade_info[4]) - float(LTP)) * int(trade_info[0])
    sheet.range(f"AC{row_idx + 2}").value = pnl
    
    # Calculate trailing stop loss
    TSL = _calculate_trailing_sl_sell(trade_info, LTP)
    if TSL is not None:
        sheet.range(f"AA{row_idx + 2}").value = TSL
    
    # Check exit conditions
    if (trade_info[7] in ['True_Market', 'True_Limit_LTP'] or
        (isinstance(trade_info[11], (int, float)) and trade_info[11] >= LTP) or
        (TSL is not None and TSL <= LTP and isinstance(trade_info[12], (int, float)))):
        
        # Execute paper exit
        sheet.range(f"u{row_idx + 2}").value = LTP
        sheet.range(f"v{row_idx + 2}").value = 'PAPER'
        sheet.range(f"Ab{row_idx + 2}").value = 'Closed'
        
        final_pnl = (float(trade_info[4]) - float(LTP)) * int(trade_info[0])
        sheet.range(f"AC{row_idx + 2}").value = final_pnl

def _calculate_trailing_sl_buy(trade_info, LTP):
    """Calculate trailing stop loss for buy positions"""
    if not isinstance(trade_info[12], (int, float)):
        return None
        
    if trade_info[13]:  # Trail enabled
        if LTP >= trade_info[4]:
            cur_tsl = LTP - trade_info[4] + trade_info[12]
        else:
            cur_tsl = trade_info[12]
        
        old_tsl = trade_info[14]
        if old_tsl is not None:
            return max(cur_tsl, old_tsl)
        else:
            return cur_tsl
    else:
        return trade_info[12]

def _calculate_trailing_sl_sell(trade_info, LTP):
    """Calculate trailing stop loss for sell positions"""
    if not isinstance(trade_info[12], (int, float)):
        return None
        
    if trade_info[13]:  # Trail enabled
        if LTP <= trade_info[4]:
            cur_tsl = trade_info[12] - (trade_info[4] - LTP)
        else:
            cur_tsl = trade_info[12]
        
        old_tsl = trade_info[14]
        if old_tsl is not None:
            return min(cur_tsl, old_tsl)
        else:
            return cur_tsl
    else:
        return trade_info[12]

def _update_exit_order(sheet, row_idx, order_id):
    """Update Excel sheet with exit order details"""
    global LimitOrderBook
    
    if order_id is not None:
        LimitOrderBook.update({str(order_id): {'status': 'PENDING', 'Remarks': None, 'Executed_price': None}})
        sheet.range(f"v{row_idx + 2}").value = order_id
        sheet.range(f"Ab{row_idx + 2}").value = 'Exit_Pending'

def _handle_pending_exit(trade_info, sheet, row_idx, symbol):
    """Handle pending exit orders"""
    global LimitOrderBook, Telegram_Message, Voice_Message
    
    try:
        order_id = str(int(trade_info[9]))
        if order_id in LimitOrderBook:
            status = LimitOrderBook[order_id]['status']
            if status == 'COMPLETE':
                executed_price = LimitOrderBook[order_id]['Executed_price']
                sheet.range(f"u{row_idx + 2}").value = executed_price
                sheet.range(f"Ab{row_idx + 2}").value = 'Closed'
                
                # Calculate final P&L
                if trade_info[1].upper() == 'BUY':
                    pnl = (float(executed_price) - float(trade_info[4])) * int(trade_info[0])
                else:
                    pnl = (float(trade_info[4]) - float(executed_price)) * int(trade_info[0])
                
                sheet.range(f"AC{row_idx + 2}").value = pnl
                
                action = 'Sold' if trade_info[1].upper() == 'BUY' else 'buyback'
                message = f"{int(trade_info[0])} quantity {symbol[4:]} {action} at {executed_price}, Trade P&L = {round(pnl, 2)}"
                Telegram_Message.append(message)
                Voice_Message.append(message)
            
            sheet.range(f"W{row_idx + 2}").value = LimitOrderBook[order_id]['Remarks']
    except Exception:
        pass

# =============================================================================
# OPTION CHAIN MANAGEMENT
# =============================================================================

def get_oi(data):
    """Get previous day OI data for option chain"""
    global prev_day_oi, kite, stop_get_oi_thread 
    
    for symbol, v in data.items(): 
        if stop_get_oi_thread:
            break 
        while True: 
            try:
                prev_day_oi[symbol]
                break 
            except Exception: 
                try: 
                    pre_day_data = kite.historical_data(
                        v["token"], 
                        (dt.now() - timedelta(days=5)).date(),
                        (dt.now() - timedelta(days=1)).date(), 
                        "day", 
                        oi=True
                    ) 
                    try:
                        prev_day_oi[symbol] = pre_day_data[-1]["oi"] 
                    except Exception:
                        prev_day_oi[symbol] = 0 
                    sleep(0.5)
                    break 
                except Exception:
                    sleep(0.5)
    stop_get_oi_thread = True
    
def start_optionchain():
    """Main option chain monitoring thread"""
    global excel_OC, TradeTerminalFileName, df_instrument, prev_day_oi, stop_get_oi_thread
    
    excel_OC = xw.Book(TradeTerminalFileName)
    pre_selected_segment = pre_selected_symbol = pre_selected_expiry = "" 
    pre_selected_NoOfStrike = 1000
    instrument_dict = {}
    
    oci = excel_OC.sheets("Option_Chain_Input")
    oco = excel_OC.sheets("Option_Chain_Output") 
    
    # Set up input sheet headers
    oci.range("d2").value = "Segment==>>"
    oci.range("d3").value, oci.range("d4").value = "Symbol==>>", "Expiry==>>"
    oci.range("d5").value, oci.range("d6").value = "RefreshRate==>>", "NoOfStrike==>>"
    oci.range("d7").value, oci.range("d8").value = "ExpiryType==>>", "GreekMatch==>>"
    
    print("Excel option chain : Started") 
    
    while True:
        while True:
            UserInput = oci.range(f"e{2}:e{8}").value
            print(f"Option_Chain_Input UserInput: {UserInput}")
            selected_segment, selected_symbol, selected_expiry = UserInput[0], UserInput[1], UserInput[2]
            selected_refreshrate, NoOfStrike, ExpiryType, GreekMatch = UserInput[3], UserInput[4], UserInput[5], UserInput[6]
            
            # Set defaults
            if selected_refreshrate is None:
                selected_refreshrate = 5
            if NoOfStrike is None:
                NoOfStrike = 100
                
            Exchange = selected_segment[:3] if selected_segment else 'NFO'
            if Exchange not in ['NFO', 'CDS', 'MCX', 'BCD', 'BFO']:
                Exchange = 'NFO'
                
            # Handle segment change
            if pre_selected_segment != selected_segment:
                _reset_option_chain_data(oci, oco)
                instrument_dict = {}
                df_exp = pd.DataFrame()
                stop_get_oi_thread = True
                
                df_instrument_temp = df_instrument[df_instrument["segment"] == selected_segment] 
                if len(df_instrument_temp) == 0:
                    oci.range("f2").value = "Please enter correct symbol"
                else:
                    oci.range("f2").value = None
                    df_instrument_temp = df_instrument_temp.drop_duplicates("name", keep='first')
                    df_instrument_temp = df_instrument_temp[['name']]
                    df_instrument_temp.sort_values(by='name', inplace=True)
                    print(f"Writing {len(df_instrument_temp)} symbols to Option_Chain_Input sheet")
                    print(f"Symbols: {df_instrument_temp.head(10).to_string(index=False)}")
                    try:
                        oci.range("a2").options(index=False, header=False).value = df_instrument_temp
                        print("Successfully wrote symbols to Option_Chain_Input sheet")
                    except Exception as e:
                        print(f"Error writing symbols to Option_Chain_Input sheet: {e}")
                
            # Handle symbol change
            elif pre_selected_symbol != selected_symbol:
                oci.range("b2:c500").value = None
                oci.range("i3:j26").value = None
                oco.range("a3:AE500").value = None
                instrument_dict = {}
                stop_get_oi_thread = True
                df_exp = pd.DataFrame()
            # Handle expiry change
            elif pre_selected_expiry != selected_expiry:
                oci.range("i3:j26").value = None
                oco.range("a3:AE500").value = None
                instrument_dict = {}
                stop_get_oi_thread = True 
                
            # Update tracking variables
            pre_selected_segment = selected_segment
            pre_selected_symbol = selected_symbol
            pre_selected_expiry = selected_expiry
            
            if selected_symbol is not None: 
                try: 
                    # Build expiry list
                    if len(df_exp) == 0:
                        df_instrument_temp = df_instrument[
                            (df_instrument["name"] == selected_symbol) & 
                            (df_instrument["segment"] == selected_segment)
                        ] 
                        if len(df_instrument_temp) == 0:
                            oci.range("f3").value = "Please enter correct symbol"
                        else:
                            oci.range("f3").value = None
                            df_exp = df_instrument_temp.drop_duplicates("expiry", keep='first')
                            df_exp = df_exp[['expiry', 'lot_size']]
                            df_exp.sort_values(by='expiry', inplace=True)
                            oci.range("b2").options(index=False, header=False).value = df_exp
    
                    # Build instrument dictionary
                    if not instrument_dict and selected_expiry is not None:
                        df_instrument_temp = df_instrument[
                            (df_instrument["name"] == selected_symbol) & 
                            (df_instrument["segment"] == selected_segment) &
                            (df_instrument["expiry"] == selected_expiry.date())
                        ]
                        
                        if len(df_instrument_temp) == 0:
                            oci.range("f4").value = "Please enter correct expiry in dd-mm-YYYY format"
                        else:
                            oci.range("f4").value = None
                            lot_size = list(df_instrument_temp["lot_size"])[0]
                            
                            for i in df_instrument_temp.index: 
                                symbol_key = f'{Exchange}:{df_instrument_temp["tradingsymbol"][i]}'
                                instrument_dict[symbol_key] = {
                                    "strike": float(df_instrument_temp["strike"][i]),
                                    "instrumentType": df_instrument_temp["instrument_type"][i],
                                    "token": df_instrument_temp["instrument_token"][i]
                                }
                            
                            stop_get_oi_thread = False 
                            thread = threading.Thread(target=get_oi, args=(instrument_dict,))
                            thread.start()
                    
                    # Process option chain data
                    if instrument_dict:
                        option_chain_data = _process_option_chain_data(
                            instrument_dict, selected_symbol, Exchange, lot_size, oci, oco, 
                            NoOfStrike, pre_selected_NoOfStrike, selected_expiry, ExpiryType, GreekMatch
                        )
                        pre_selected_NoOfStrike = NoOfStrike
                    
                    sleep(selected_refreshrate) 
                    
                except Exception:
                    pass
        
        sleep(5)

def get_oi_pro(data):
    """Get previous day OI data for pro option chain"""
    global prev_day_oi_pro, kite, stop_get_oi_pro_thread 
    
    for symbol, v in data.items(): 
        if stop_get_oi_pro_thread:
            break 
        while True: 
            try:
                prev_day_oi_pro[symbol]
                break 
            except Exception: 
                try: 
                    pre_day_data = kite.historical_data(
                        v["token"], 
                        (dt.now() - timedelta(days=5)).date(),
                        (dt.now() - timedelta(days=1)).date(), 
                        "day", 
                        oi=True
                    ) 
                    try:
                        prev_day_oi_pro[symbol] = pre_day_data[-1]["oi"] 
                    except Exception:
                        prev_day_oi_pro[symbol] = 0 
                    sleep(0.5)
                    break 
                except Exception:
                    sleep(0.5)
    stop_get_oi_pro_thread = True
    
def start_optionchain_Pro():
    """Main pro option chain monitoring thread"""
    global excel_OC_pro, TradeTerminalFileName, df_instrument, prev_day_oi_pro, stop_get_oi_pro_thread
    
    try:
        excel_OC_pro = xw.Book(TradeTerminalFileName)
    except Exception as e:
        print(f"Error opening Excel file for Pro option chain: {e}")
        return
        
    pre_selected_segment = pre_selected_symbol = pre_selected_expiry = "" 
    pre_selected_NoOfStrike = 1000
    instrument_dict = {}
    
    try:
        oci_pro = excel_OC_pro.sheets("Option_Chain_Pro_Input")
        oco_pro = excel_OC_pro.sheets("Option_Chain_Pro_Output") 
    except Exception as e:
        print(f"Error accessing Pro Excel sheets: {e}")
        return
    
    # Set up input sheet headers
    try:
        oci_pro.range("d2").value = "Segment==>>"
        oci_pro.range("d3").value, oci_pro.range("d4").value = "Symbol==>>", "Expiry==>>"
        oci_pro.range("d5").value, oci_pro.range("d6").value = "RefreshRate==>>", "NoOfStrike==>>"
        oci_pro.range("d7").value, oci_pro.range("d8").value = "ExpiryType==>>", "GreekMatch==>>"
    except Exception as e:
        print(f"Error setting up Pro Excel headers: {e}")
    
    print("Excel option chain Pro: Started") 
    
    while True:
        try:
            while True:
                try:
                    UserInput = oci_pro.range(f"e{2}:e{8}").value
                    print(f"Option_Chain_Pro_Input UserInput: {UserInput}")
                    selected_segment, selected_symbol, selected_expiry = UserInput[0], UserInput[1], UserInput[2]
                    selected_refreshrate, NoOfStrike, ExpiryType, GreekMatch = UserInput[3], UserInput[4], UserInput[5], UserInput[6]
                except Exception as e:
                    print(f"Error reading Pro user input: {e}")
                    sleep(1)
                    continue
                
                # Set defaults
                if selected_refreshrate is None:
                    selected_refreshrate = 5
                if NoOfStrike is None:
                    NoOfStrike = 100
                    
                Exchange = selected_segment[:3] if selected_segment else 'NFO'
                if Exchange not in ['NFO', 'CDS', 'MCX', 'BCD', 'BFO']:
                    Exchange = 'NFO'
                    
                # Handle segment change
                if pre_selected_segment != selected_segment:
                    try:
                        _reset_option_chain_pro_data(oci_pro, oco_pro)
                    except Exception as e:
                        print(f"Error resetting Pro option chain data: {e}")
                    instrument_dict = {}
                    df_exp = pd.DataFrame()
                    stop_get_oi_pro_thread = True
                    
                    try:
                        df_instrument_temp = df_instrument[df_instrument["segment"] == selected_segment] 
                        if len(df_instrument_temp) == 0:
                            oci_pro.range("f2").value = "Please enter correct symbol"
                        else:
                            oci_pro.range("f2").value = None
                            df_instrument_temp = df_instrument_temp.drop_duplicates("name", keep='first')
                            df_instrument_temp = df_instrument_temp[['name']]
                            df_instrument_temp.sort_values(by='name', inplace=True)
                            print(f"Writing {len(df_instrument_temp)} symbols to Option_Chain_Pro_Input sheet")
                            print(f"Symbols: {df_instrument_temp.head(10).to_string(index=False)}")
                            try:
                                oci_pro.range("a2").options(index=False, header=False).value = df_instrument_temp
                                print("Successfully wrote symbols to Option_Chain_Pro_Input sheet")
                            except Exception as e:
                                print(f"Error writing symbols to Option_Chain_Pro_Input sheet: {e}")
                    except Exception as e:
                        print(f"Error handling Pro segment change: {e}")
                
                # Handle symbol change
                elif pre_selected_symbol != selected_symbol:
                    try:
                        oci_pro.range("b2:c500").value = None
                        oci_pro.range("i3:j26").value = None
                        oco_pro.range("a3:AE500").value = None
                    except Exception as e:
                        print(f"Error clearing Pro symbol data: {e}")
                    instrument_dict = {}
                    stop_get_oi_pro_thread = True
                    df_exp = pd.DataFrame()
                
                # Handle expiry change
                elif pre_selected_expiry != selected_expiry:
                    try:
                        oci_pro.range("i3:j26").value = None
                        oco_pro.range("a3:AE500").value = None
                    except Exception as e:
                        print(f"Error clearing Pro expiry data: {e}")
                    instrument_dict = {}
                    stop_get_oi_pro_thread = True 
                    
                # Update tracking variables
                pre_selected_segment = selected_segment
                pre_selected_symbol = selected_symbol
                pre_selected_expiry = selected_expiry
                
                if selected_symbol is not None: 
                    try: 
                        # Build expiry list
                        if len(df_exp) == 0:
                            df_instrument_temp = df_instrument[
                                (df_instrument["name"] == selected_symbol) & 
                                (df_instrument["segment"] == selected_segment)
                            ] 
                            if len(df_instrument_temp) == 0:
                                oci_pro.range("f3").value = "Please enter correct symbol"
                            else:
                                oci_pro.range("f3").value = None
                                df_exp = df_instrument_temp.drop_duplicates("expiry", keep='first')
                                df_exp = df_exp[['expiry', 'lot_size']]
                                df_exp.sort_values(by='expiry', inplace=True)
                                print(f"Writing {len(df_exp)} expiry dates to Option_Chain_Pro_Input sheet")
                                print(f"Expiries: {df_exp.head(10).to_string(index=False)}")
                                try:
                                    oci_pro.range("b2").options(index=False, header=False).value = df_exp
                                    print("Successfully wrote expiries to Option_Chain_Pro_Input sheet")
                                except Exception as e:
                                    print(f"Error writing expiries to Option_Chain_Pro_Input sheet: {e}")
                
                        # Build instrument dictionary
                        if not instrument_dict and selected_expiry is not None:
                            df_instrument_temp = df_instrument[
                                (df_instrument["name"] == selected_symbol) & 
                                (df_instrument["segment"] == selected_segment) &
                                (df_instrument["expiry"] == selected_expiry.date())
                            ]
                            
                            if len(df_instrument_temp) == 0:
                                oci_pro.range("f4").value = "Please enter correct expiry in dd-mm-YYYY format"
                            else:
                                oci_pro.range("f4").value = None
                                lot_size = list(df_instrument_temp["lot_size"])[0]
                                
                                for i in df_instrument_temp.index: 
                                    symbol_key = f'{Exchange}:{df_instrument_temp["tradingsymbol"][i]}'
                                    instrument_dict[symbol_key] = {
                                        "strike": float(df_instrument_temp["strike"][i]),
                                        "instrumentType": df_instrument_temp["instrument_type"][i],
                                        "token": df_instrument_temp["instrument_token"][i]
                                    }
                                
                                stop_get_oi_pro_thread = False 
                                thread = threading.Thread(target=get_oi_pro, args=(instrument_dict,))
                                thread.start()
                        
                        # Process option chain data
                        if instrument_dict:
                            try:
                                option_chain_data = _process_option_chain_data(
                                    instrument_dict, selected_symbol, Exchange, lot_size, oci_pro, oco_pro, 
                                    NoOfStrike, pre_selected_NoOfStrike, selected_expiry, ExpiryType, GreekMatch, is_pro=True
                                )
                                pre_selected_NoOfStrike = NoOfStrike
                            except Exception as e:
                                print(f"Error processing Pro option chain data: {e}")
                        
                        sleep(selected_refreshrate) 
                        
                    except Exception as e:
                        print(f"Error in main Pro option chain loop: {e}")
                        sleep(1)
                
                sleep(1)  # Small delay to prevent excessive CPU usage
                
        except Exception as e:
            print(f"Error in Pro option chain thread: {e}")
            sleep(5)
        
        sleep(5)

def _reset_option_chain_data(input_sheet, output_sheet):
    """Reset option chain data sheets"""
    input_sheet.range("a2:c500").value = None
    input_sheet.range("i3:j26").value = None
    output_sheet.range("a3:AE500").value = None

def _reset_option_chain_pro_data(input_sheet, output_sheet):
    """Reset pro option chain data sheets"""
    input_sheet.range("a2:c500").value = None
    input_sheet.range("i3:j26").value = None
    output_sheet.range("a3:AE500").value = None

def _process_option_chain_data(instrument_dict, selected_symbol, Exchange, lot_size, 
                              input_sheet, output_sheet, NoOfStrike, pre_selected_NoOfStrike,
                              selected_expiry, ExpiryType, GreekMatch, is_pro=False):
    """Process and display option chain data"""
    global kite, prev_day_oi, prev_day_oi_pro, stop_get_oi_thread, stop_get_oi_pro_thread, Symbol_spot
    
    print(f"Processing option chain data for {selected_symbol}")
    print(f"Parameters: Exchange={Exchange}, lot_size={lot_size}, is_pro={is_pro}")
    print(f"Input sheet: {input_sheet.name}, Output sheet: {output_sheet.name}")
    print(f"Number of instruments: {len(instrument_dict)}")
    
    option_data = {}
    
    # Get spot and future data
    spot_data = _get_spot_data(selected_symbol, Exchange)
    future_data = _get_future_data(selected_symbol, Exchange)
    
    print(f"Spot data: {spot_data is not None}")
    print(f"Future data: {future_data is not None}")
    if spot_data:
        print(f"Spot last price: {spot_data.get('last_price', 'N/A')}")
    if future_data:
        print(f"Future last price: {future_data.get('last_price', 'N/A')}")
    
    if not future_data:
        print("No future data found, returning None")
        return None
    
    # Process option quotes
    quote_symbols = list(instrument_dict.keys())
    print(f"Processing {len(quote_symbols)} symbols")
    
    try:
        quotes = kite.quote(quote_symbols)
        print(f"Received quotes for {len(quotes)} symbols")
    except Exception as e:
        print(f"Error getting quotes: {e}")
        return None
        
    for symbol, values in quotes.items():
        try:
            if symbol not in option_data:
                option_data[symbol] = {}

            option_data[symbol].update({
                "strike": instrument_dict[symbol]["strike"],
                "instrumentType": instrument_dict[symbol]["instrumentType"],
                "lastPrice": values["last_price"],
                "totalTradedvolume": int(values.get("volume", 0) / lot_size),
                "openInterest": int(values.get("oi", 0) / lot_size),
                "BIDQTY": values.get('depth', {}).get('buy', [{}])[0].get('quantity', 0),
                "BIDPRICE": values.get('depth', {}).get('buy', [{}])[0].get('price', 0),
                "ASKPRICE": values.get('depth', {}).get('sell', [{}])[0].get('price', 0),
                "ASKQTY": values.get('depth', {}).get('sell', [{}])[0].get('quantity', 0),
                "change": values["last_price"] - values["ohlc"]["close"] if values["last_price"] != 0 else 0
            })
            
            # Add change in OI
            try:
                oi_dict = prev_day_oi_pro if is_pro else prev_day_oi
                stop_flag = stop_get_oi_pro_thread if is_pro else stop_get_oi_thread
                
                if stop_flag:
                    option_data[symbol]["changeinopeninterest"] = int((values.get("oi", 0) - oi_dict.get(symbol, 0)) / lot_size)
                else:
                    option_data[symbol]["changeinopeninterest"] = None
            except Exception:
                option_data[symbol]["changeinopeninterest"] = None
                
        except Exception as e:
            print(f"Error processing symbol {symbol}: {e}")
            pass
    
    # Build dataframes
    df_oc = pd.DataFrame(option_data).transpose()
    print(f"Created DataFrame with {len(df_oc)} rows")
    
    if len(df_oc) == 0:
        print("No data in DataFrame, returning None")
        return None
        
    # Process CE and PE data
    try:
        df_oc_ce, df_oc_pe = _process_ce_pe_data(df_oc)
        print(f"Processed CE data: {len(df_oc_ce)} rows, PE data: {len(df_oc_pe)} rows")
    except Exception as e:
        print(f"Error processing CE/PE data: {e}")
        return None
    
    # Combine data
    try:
        df_oc_combined = pd.concat([df_oc_ce, df_oc_pe], axis=1).sort_index()
        df_oc_combined = df_oc_combined.replace(np.nan, 0)
        df_oc_combined["Strike"] = df_oc_combined.index
        print(f"Combined data: {len(df_oc_combined)} rows")
    except Exception as e:
        print(f"Error combining data: {e}")
        return None
    
    # Calculate statistics
    try:
        statistics = _calculate_option_statistics(df_oc_combined, future_data["last_price"], lot_size, future_data)
        print(f"Calculated statistics: {statistics}")
        print(f"Statistics keys: {list(statistics.keys())}")
    except Exception as e:
        print(f"Error calculating statistics: {e}")
        import traceback
        traceback.print_exc()
        return None
    
    # Update summary data
    try:
        print("About to call _update_summary_data function")
        print(f"Input sheet name: {input_sheet.name}")
        print(f"Statistics keys: {list(statistics.keys()) if statistics else 'None'}")
        print(f"Spot data type: {type(spot_data) if spot_data else 'None'}")
        _update_summary_data(input_sheet, statistics, spot_data)
        print("Updated summary data")
    except Exception as e:
        print(f"Error updating summary data: {e}")
        import traceback
        traceback.print_exc()
    
    # Calculate Greeks
    try:
        if spot_data and future_data:
            df_oc_combined = _calculate_greeks(
                df_oc_combined, spot_data["last_price"], future_data["last_price"],
                statistics["ATM_strike"], statistics["LTP_at_ATM_CE"], statistics["LTP_at_ATM_PE"],
                selected_expiry, ExpiryType, GreekMatch
            )
            print("Calculated Greeks")
        else:
            print("Skipping Greeks calculation - missing spot or future data")
    except Exception as e:
        print(f"Error calculating Greeks: {e}")
    
    # Ensure all columns have proper data types
    for col in df_oc_combined.columns:
        if df_oc_combined[col].dtype == 'object':
            df_oc_combined[col] = pd.to_numeric(df_oc_combined[col], errors='coerce').fillna(0)
    
    print(f"Final data shape: {df_oc_combined.shape}")
    print(f"Columns: {list(df_oc_combined.columns)}")
    
    # Filter and display data
    if pre_selected_NoOfStrike != NoOfStrike:
        output_sheet.range("a3:AE500").value = None
        output_sheet.range("a3:AE500").color = (255, 255, 255)
        output_sheet.range(f"p3:p{2 * int(NoOfStrike) + 3}").color = (46, 132, 198)
    
    # Filter data by number of strikes
    try:
        ATM_pos = df_oc_combined.index.get_loc(statistics["ATM_strike"])
        if NoOfStrike * 2 < len(df_oc_combined):
            df_oc_combined = df_oc_combined.iloc[ATM_pos - int(NoOfStrike) : ATM_pos + int(NoOfStrike) + 1]
            ATM_Row = int(NoOfStrike) + 3
            output_sheet.range(f"a{ATM_Row}:AE{ATM_Row}").color = (46, 132, 198)
    except Exception as e:
        print(f"Error filtering data: {e}")
    
    # Display data - ensure proper formatting
    try:
        # Clear the range first to avoid conflicts
        output_sheet.range("a3:AE500").value = None
        # Write data with proper formatting
        output_sheet.range("a3").options(index=False, header=False).value = df_oc_combined.fillna(0)
        print("Successfully wrote data to Excel")
    except Exception as e:
        print(f"Error writing to Excel (primary method): {e}")
        # Fallback: try writing without formatting
        try:
            output_sheet.range("a3").value = df_oc_combined.fillna(0).values.tolist()
            print("Successfully wrote data to Excel (fallback method)")
        except Exception as e2:
            print(f"Fallback write also failed: {e2}")
    
    return df_oc_combined

def _get_spot_data(selected_symbol, Exchange):
    """Get spot price data"""
    global kite, Symbol_spot
    
    print(f"Getting spot data for {selected_symbol} on {Exchange}")
    
    try:
        if Exchange in ['NFO', 'BFO']:
            if selected_symbol in Symbol_spot:
                spot_instrument = f"{Symbol_spot[selected_symbol]['Exchange']}:{Symbol_spot[selected_symbol]['Name']}"
            else:
                spot_instrument = f"{'NSE' if Exchange == 'NFO' else 'BSE'}:{selected_symbol}"
        else:
            print(f"Exchange {Exchange} not supported for spot data")
            return None
            
        print(f"Spot instrument: {spot_instrument}")
        
        spot_data = kite.quote(spot_instrument)[spot_instrument]
        print(f"Spot data retrieved: {spot_data}")
        return spot_data
    except Exception as e:
        print(f"Error getting spot data: {e}")
        return None

def _get_future_data(selected_symbol, Exchange):
    """Get future price data"""
    global kite, df_instrument
    
    print(f"Getting future data for {selected_symbol} on {Exchange}")
    
    try:
        # Get future instrument
        df_instrument_temp = df_instrument[
            (df_instrument["name"] == selected_symbol) & 
            (df_instrument["segment"] == Exchange + "-FUT")
        ]
        df_instrument_temp.sort_values(by='expiry', inplace=True)
        
        if len(df_instrument_temp) == 0:
            print(f"No future instruments found for {selected_symbol}")
            return None
            
        instrument_for_future = Exchange + ":" + df_instrument_temp.iloc[0]['tradingsymbol']
        print(f"Future instrument: {instrument_for_future}")
        
        future_quote = kite.quote(instrument_for_future)[instrument_for_future]
        print(f"Future data retrieved: {future_quote}")
        return future_quote
    except Exception as e:
        print(f"Error getting future data: {e}")
        return None

def _process_ce_pe_data(df_oc):
    """Process CE and PE data from option chain"""
    try:
        # Process CE data
        df_oc_ce = df_oc[df_oc["instrumentType"] == "CE"]
        # Check if required columns exist before selecting them
        ce_columns = ["totalTradedvolume", "change", "lastPrice", "changeinopeninterest", 
                     "openInterest", "strike", "BIDQTY", "BIDPRICE", "ASKPRICE", "ASKQTY"]
        available_ce_columns = [col for col in ce_columns if col in df_oc_ce.columns]
        if available_ce_columns:
            df_oc_ce = df_oc_ce[available_ce_columns]
        
        df_oc_ce = df_oc_ce.rename(columns={
            "openInterest": "CE_OI", "changeinopeninterest": "CE Change in OI",
            "lastPrice": "CE LTP", "change": "CE LTP Change", "totalTradedvolume": "CE Volume",
            "BIDQTY": "CE_BIDQTY", "BIDPRICE": "CE_BIDPRICE", 
            "ASKPRICE": "CE_ASKPRICE", "ASKQTY": "CE_ASKQTY"
        })
        if "strike" in df_oc_ce.columns:
            df_oc_ce.index = df_oc_ce["strike"]
            df_oc_ce = df_oc_ce.drop(["strike"], axis=1)
        
        # Process PE data
        df_oc_pe = df_oc[df_oc["instrumentType"] == "PE"]
        # Check if required columns exist before selecting them
        pe_columns = ["strike", "openInterest", "changeinopeninterest", "lastPrice", 
                     "change", "totalTradedvolume", "BIDQTY", "BIDPRICE", "ASKPRICE", "ASKQTY"]
        available_pe_columns = [col for col in pe_columns if col in df_oc_pe.columns]
        if available_pe_columns:
            df_oc_pe = df_oc_pe[available_pe_columns]
            
        df_oc_pe = df_oc_pe.rename(columns={
            "openInterest": "PE_OI", "changeinopeninterest": "PE Change in OI",
            "lastPrice": "PE LTP", "change": "PE LTP Change", "totalTradedvolume": "PE Volume",
            "BIDQTY": "PE_BIDQTY", "BIDPRICE": "PE_BIDPRICE", 
            "ASKPRICE": "PE_ASKPRICE", "ASKQTY": "PE_ASKQTY"
        })
        if "strike" in df_oc_pe.columns:
            df_oc_pe.index = df_oc_pe["strike"]
            df_oc_pe = df_oc_pe.drop("strike", axis=1)
        
        return df_oc_ce, df_oc_pe
    except Exception as e:
        print(f"Error in _process_ce_pe_data: {e}")
        # Return empty dataframes if there's an error
        return pd.DataFrame(), pd.DataFrame()

def _calculate_option_statistics(df_oc_combined, future_price, lot_size, future_data):
    """Calculate option chain statistics"""
    try:
        # Find ATM strike
        df_oc_combined['strike_gap'] = abs(df_oc_combined['Strike'] - future_price)
        min_gap = df_oc_combined['strike_gap'].min()
        ATM_strike = df_oc_combined[df_oc_combined.strike_gap == min_gap].iloc[0]['Strike']
        
        # Calculate various statistics
        df_oc_combined['OI_SUM'] = df_oc_combined["CE_OI"] + df_oc_combined["PE_OI"]
        
        statistics = {
            'Future_LTP': future_price,
            'ATM_strike': ATM_strike,
            'LTP_at_ATM_CE': df_oc_combined[df_oc_combined.Strike == ATM_strike].iloc[0]['CE LTP'] if 'CE LTP' in df_oc_combined.columns else 0,
            'LTP_at_ATM_PE': df_oc_combined[df_oc_combined.Strike == ATM_strike].iloc[0]['PE LTP'] if 'PE LTP' in df_oc_combined.columns else 0,
            'Max_Pain_at_Strike': df_oc_combined[df_oc_combined.OI_SUM == df_oc_combined["OI_SUM"].max()].iloc[0]['Strike'] if 'OI_SUM' in df_oc_combined.columns and len(df_oc_combined) > 0 else ATM_strike,
            'Total_OI_CE': df_oc_combined["CE_OI"].sum() if 'CE_OI' in df_oc_combined.columns else 0,
            'Total_OI_PE': df_oc_combined["PE_OI"].sum() if 'PE_OI' in df_oc_combined.columns else 0,
            'Max_OI_CE': df_oc_combined["CE_OI"].max() if 'CE_OI' in df_oc_combined.columns and len(df_oc_combined) > 0 else 0,
            'Max_OI_PE': df_oc_combined["PE_OI"].max() if 'PE_OI' in df_oc_combined.columns and len(df_oc_combined) > 0 else 0,
            'Total_Volume_CE': df_oc_combined["CE Volume"].sum() if 'CE Volume' in df_oc_combined.columns else 0,
            'Total_Volume_PE': df_oc_combined["PE Volume"].sum() if 'PE Volume' in df_oc_combined.columns else 0,
            'future_oi': future_data.get("oi", 0) / lot_size if future_data else 0
        }
        
        # Add more detailed statistics
        try:
            max_pain_row = df_oc_combined[df_oc_combined.OI_SUM == df_oc_combined["OI_SUM"].max()].iloc[0]
            statistics.update({
                'Ltp_at_Max_Pain_CE': max_pain_row['CE LTP'] if 'CE LTP' in max_pain_row else 0,
                'Ltp_at_Max_Pain_PE': max_pain_row['PE LTP'] if 'PE LTP' in max_pain_row else 0
            })
        except Exception:
            # Fallback if max pain calculation fails
            statistics.update({
                'Ltp_at_Max_Pain_CE': 0,
                'Ltp_at_Max_Pain_PE': 0
            })
        
        return statistics
    except Exception as e:
        print(f"Error in _calculate_option_statistics: {e}")
        # Return default statistics if there's an error
        return {
            'Future_LTP': future_price or 0,
            'ATM_strike': 0,
            'LTP_at_ATM_CE': 0,
            'LTP_at_ATM_PE': 0,
            'Max_Pain_at_Strike': 0,
            'Total_OI_CE': 0,
            'Total_OI_PE': 0,
            'Max_OI_CE': 0,
            'Max_OI_PE': 0,
            'Total_Volume_CE': 0,
            'Total_Volume_PE': 0,
            'future_oi': 0
        }

def _update_summary_data(input_sheet, statistics, spot_data):
    """Update summary data in Excel sheet"""
    print(f"Updating summary data for sheet {input_sheet.name}")
    print(f"Statistics: {statistics}")
    print(f"Spot data available: {spot_data is not None}")
    
    # Create DataFrame with proper structure
    summary_data = [
        {'CE': spot_data["last_price"] if spot_data else None, 'PE': statistics['Future_LTP']},
        {'CE': spot_data["ohlc"]["open"] if spot_data else None, 'PE': None},
        {'CE': spot_data["ohlc"]["high"] if spot_data else None, 'PE': None},
        {'CE': spot_data["ohlc"]["low"] if spot_data else None, 'PE': None},
        {'CE': spot_data["ohlc"]["close"] if spot_data else None, 'PE': None},
        {'CE': statistics['future_oi'], 'PE': None},
        {'CE': statistics['Max_Pain_at_Strike'], 'PE': None},
        {'CE': statistics['Ltp_at_Max_Pain_CE'], 'PE': statistics['Ltp_at_Max_Pain_PE']},
        {'CE': statistics['ATM_strike'], 'PE': None},
        {'CE': statistics['LTP_at_ATM_CE'], 'PE': statistics['LTP_at_ATM_PE']},
        {'CE': statistics['Total_OI_CE'], 'PE': statistics['Total_OI_PE']},
    ]
    
    # Create DataFrame properly
    df_additional_detail = pd.DataFrame(summary_data)
    print(f"DataFrame created with shape: {df_additional_detail.shape}")
    print(f"DataFrame content:\n{df_additional_detail.to_string(index=False)}")
    
    print(f"Writing summary data to columns I and J:")
    print(f"Data shape: {df_additional_detail.shape}")
    
    try:
        print(f"Attempting to write to range i3 on sheet {input_sheet.name}")
        # Ensure we're writing the correct data types
        df_additional_detail = df_additional_detail.fillna('')
        result = input_sheet.range("i3").options(index=False, header=False).value = df_additional_detail
        print("Successfully wrote summary data to columns I and J")
        print(f"Write result: {result}")
    except Exception as e:
        print(f"Error writing summary data to columns I and J: {e}")
        print(f"Error type: {type(e)}")
        
        # Try alternative approach
        try:
            print("Trying alternative write method...")
            values_list = df_additional_detail.fillna('').values.tolist()
            print(f"Values to write: {values_list}")
            input_sheet.range("i3").value = values_list
            print("Successfully wrote summary data to columns I and J (alternative method)")
        except Exception as e2:
            print(f"Alternative write method also failed: {e2}")
            print(f"Alternative error type: {type(e2)}")
            
            # Final fallback - write each row individually
            try:
                print("Trying final fallback method - writing row by row...")
                for i, row in df_additional_detail.fillna('').iterrows():
                    input_sheet.range(f"i{3+i}").value = [row['CE'], row['PE']]
                print("Successfully wrote summary data to columns I and J (row-by-row method)")
            except Exception as e3:
                print(f"Final fallback method also failed: {e3}")

def _calculate_greeks(df_oc_combined, spot_price, future_price, atm_strike, atm_ce_price, atm_pe_price,
                     selected_expiry, expiry_type, greek_match):
    """Calculate option Greeks using IV Greeks library"""
    global CalcIvGreeks, ExpType, TryMatchWith, DayCountType
    
    # Initialize Greek columns with default values
    greek_columns = ['CE_Delta', 'CE_Gamma', 'CE_Theta', 'CE_Vega', 'CE_Rho', 'CE_IV',
                    'PE_Delta', 'PE_Gamma', 'PE_Theta', 'PE_Vega', 'PE_Rho', 'PE_IV']
    
    for col in greek_columns:
        df_oc_combined[col] = 0.0  # Initialize with 0.0 instead of None
    
    try:
        # Set up Greeks calculation parameters
        ExpiryDateTime = dt(selected_expiry.date().year, selected_expiry.date().month, selected_expiry.date().day, 15, 30, 0)  # Market close time
        ExpiryDateType = ExpType.WEEKLY if (expiry_type and expiry_type.upper() == 'WEEKLY') else ExpType.MONTHLY
        
        if dt.now().time() < time(15, 30, 0):
            FromDateTime = dt.now()
        else:
            FromDateTime = dt(dt.now().year, dt.now().month, dt.now().day, 15, 30, 0)
        
        tryMatchWith = TryMatchWith.SENSIBULL if (greek_match and greek_match.upper() == "SENSIBULL") else TryMatchWith.NSE
        dayCountType = DayCountType.CALENDARDAYS

        # Initialize Greeks calculator
        IvGreeks = CalcIvGreeks(
            SpotPrice=spot_price,
            FuturePrice=future_price,
            AtmStrike=atm_strike,
            AtmStrikeCallPrice=atm_ce_price,
            AtmStrikePutPrice=atm_pe_price,
            ExpiryDateTime=ExpiryDateTime,
            ExpiryDateType=ExpiryDateType,
            FromDateTime=FromDateTime,
            tryMatchWith=tryMatchWith,
            dayCountType=dayCountType
        )

        # Calculate Greeks for each strike
        for ind in df_oc_combined.index:
            try:
                StrikePrice = float(df_oc_combined['Strike'][ind])
                StrikeCallPrice = float(df_oc_combined['CE LTP'][ind])
                StrikePutPrice = float(df_oc_combined['PE LTP'][ind])
                
                # Skip if prices are zero or invalid
                if StrikeCallPrice <= 0 and StrikePutPrice <= 0:
                    continue
                    
                Greeks = IvGreeks.GetImpVolAndGreeks(
                    StrikePrice=StrikePrice,
                    StrikeCallPrice=StrikeCallPrice,
                    StrikePutPrice=StrikePutPrice
                )
                
                # Update CE Greeks
                df_oc_combined.loc[ind, 'CE_Delta'] = round(Greeks["CallDelta"], 2) if Greeks["CallDelta"] is not None else 0.0
                df_oc_combined.loc[ind, 'CE_Gamma'] = round(Greeks["Gamma"], 4) if Greeks["Gamma"] is not None else 0.0
                df_oc_combined.loc[ind, 'CE_Theta'] = round(Greeks["Theta"], 2) if Greeks["Theta"] is not None else 0.0
                df_oc_combined.loc[ind, 'CE_Vega'] = round(Greeks["Vega"], 2) if Greeks["Vega"] is not None else 0.0
                df_oc_combined.loc[ind, 'CE_Rho'] = round(Greeks["RhoCall"], 4) if Greeks["RhoCall"] is not None else 0.0
                
                # Update PE Greeks
                df_oc_combined.loc[ind, 'PE_Delta'] = round(Greeks["PutDelta"], 2) if Greeks["PutDelta"] is not None else 0.0
                df_oc_combined.loc[ind, 'PE_Gamma'] = round(Greeks["Gamma"], 4) if Greeks["Gamma"] is not None else 0.0
                df_oc_combined.loc[ind, 'PE_Theta'] = round(Greeks["Theta"], 2) if Greeks["Theta"] is not None else 0.0
                df_oc_combined.loc[ind, 'PE_Vega'] = round(Greeks["Vega"], 2) if Greeks["Vega"] is not None else 0.0
                df_oc_combined.loc[ind, 'PE_Rho'] = round(Greeks["RhoPut"], 4) if Greeks["RhoPut"] is not None else 0.0
                
                # Update IV based on matching method
                if greek_match and greek_match.upper() == "NSE":
                    df_oc_combined.loc[ind, 'CE_IV'] = round(Greeks["CallIV"], 2) if Greeks["CallIV"] is not None else 0.0
                    df_oc_combined.loc[ind, 'PE_IV'] = round(Greeks["PutIV"], 2) if Greeks["PutIV"] is not None else 0.0
                else:
                    df_oc_combined.loc[ind, 'CE_IV'] = round(Greeks["ImplVol"], 2) if Greeks["ImplVol"] is not None else 0.0
                    df_oc_combined.loc[ind, 'PE_IV'] = round(Greeks["ImplVol"], 2) if Greeks["ImplVol"] is not None else 0.0
            except Exception as e:
                # Silently handle individual strike calculation errors
                pass
        
        try:
            del IvGreeks
        except:
            pass
        
    except Exception as e:
        print(f"Greek calculation error: {e}")
        pass
    
    # Ensure all columns exist and have proper data types
    for col in greek_columns:
        if col not in df_oc_combined.columns:
            df_oc_combined[col] = 0.0
        else:
            df_oc_combined[col] = pd.to_numeric(df_oc_combined[col], errors='coerce').fillna(0.0)
    
    # Reorder columns for display
    column_order = [
        'CE_Delta', 'CE_Gamma', 'CE_Theta', 'CE_Vega', 'CE_Rho', 'CE_OI', 'CE Change in OI',
        'CE Volume', 'CE_IV', 'CE LTP', 'CE LTP Change', 'CE_BIDQTY', 'CE_BIDPRICE',
        'CE_ASKPRICE', 'CE_ASKQTY', 'Strike', 'PE_BIDQTY', 'PE_BIDPRICE', 'PE_ASKPRICE',
        'PE_ASKQTY', 'PE LTP Change', 'PE LTP', 'PE_IV', 'PE Volume', 'PE Change in OI',
        'PE_OI', 'PE_Rho', 'PE_Vega', 'PE_Theta', 'PE_Gamma', 'PE_Delta'
    ]
    
    # Only reorder columns that actually exist
    existing_columns = [col for col in column_order if col in df_oc_combined.columns]
    if existing_columns:
        df_oc_combined = df_oc_combined.loc[:, existing_columns]
    
    return df_oc_combined

# =============================================================================
# DATA LIVE SHEET FUNCTION
# =============================================================================

def get_oi_for_specific_date(token, date_str):
    """Get OI data for a specific date for a given instrument token"""
    global kite
    try:
        print(f"Fetching OI data for token {token} for date {date_str}")
        
        # Get data for the specific date
        data = kite.historical_data(
            token, 
            date_str,
            date_str, 
            "day", 
            oi=True
        ) 
        print(f"Received data for token {token}: {data}")
        
        if data and len(data) > 0:
            oi_value = data[-1].get("oi", 0)
            print(f"OI value found for token {token}: {oi_value}")
            return oi_value
        else:
            print(f"No data found for token {token} on {date_str}")
            return 0
    except Exception as e:
        print(f"Error fetching OI for token {token} on {date_str}: {e}")
        import traceback
        traceback.print_exc()
        return 0

def start_data_Live():
    """Main data live sheet thread - displays live data without order management"""
    global excel_DL, live_data, kws, SYMBOLDICT, Token_yet_to_subscribe
    global Product_type, Trade_Mode
    
    excel_DL = xw.Book(TradeTerminalFileName)
    dl = excel_DL.sheets("data_Live")
    
    # Initialize Excel sheet
    dl.range("a2:c2").value = 0
    dl.range("b4:o1000").value = None
    
    # Set up headers (similar to Trade_Terminal but without order management columns)
    headers = [
        "Symbol", "Open", "High", "Low", "Close", "VWAP", "Best Buy Price",
        "Best Sell Price", "Volume", "OI", "LTP", "Percentage change", "", "Prev Day OI", "Lot Size"
    ]
    dl.range("a3:o3").value = headers
      
    dl.range('k1').value = 'DATA LIVE'
    dl.range('k1').color = (46, 132, 198)
    
    subs_lst = []
    Symbol_Token = {}
    
    # Cache for previous day OI, specific date OI and lot size to avoid repeated expensive lookups
    prev_day_oi_cache = {}
    specific_date_oi_cache = {}
    lot_size_cache = {}
    
    # Track previous symbols to detect changes
    previous_symbols = []
    
    # Main data live loop
    while True:
        try:
            # Get symbols from Excel (same as Trade_Terminal)
            symbols = dl.range("a4:a1000").value
            
            # Check if symbols have changed
            symbols_changed = (symbols != previous_symbols)
            if symbols_changed:
                previous_symbols = list(symbols)  # Make a copy for comparison
                # Clear cache when symbols change to force refresh
                prev_day_oi_cache.clear()
                specific_date_oi_cache.clear()
                lot_size_cache.clear()
            
            # Check if there's a specific date entered in T2
            specific_date = dl.range("t2").value
            use_specific_date = specific_date and str(specific_date).strip()
            
            main_list = []
            
            for i in symbols:
                lst = [None] * 14  # Initialize with 14 None values (B through O)
                
                # Check if i is a valid symbol (not None, not empty string)
                if i and str(i).strip():
                    # Subscribe to new symbols
                    if i not in subs_lst:
                        subs_lst.append(i)
                        try:
                            exchange = i[:3]
                            tradingsymbol = i[4:]
                            Token = GetToken(exchange, tradingsymbol)
                            if Token is not None:
                                Symbol_Token[i] = int(Token)
                                Token_yet_to_subscribe.append(int(Token))
                        except Exception as e:
                            # Continue with other symbols even if one fails
                            continue
                    else:
                        pass  # Symbol already subscribed
                    
                    # Process live data for subscribed symbols
                    if i in subs_lst and i in Symbol_Token:
                        try:
                            TokenKey = Symbol_Token[i]
                            # Make sure TokenKey is an integer to match the live_data keys
                            if isinstance(TokenKey, (int, float)):
                                TokenKey = int(TokenKey)
                            if TokenKey is not None and TokenKey in live_data:
                                # Get OI data - either specific date or previous day
                                if use_specific_date:
                                    # Use specific date from T2 cell
                                    cache_key = f"{TokenKey}_{specific_date}"
                                    if cache_key in specific_date_oi_cache and not symbols_changed:
                                        oi_value = specific_date_oi_cache[cache_key]
                                        print(f"Using cached specific date OI for {i}: {oi_value}")
                                    else:
                                        try:
                                            oi_value = get_oi_for_specific_date(TokenKey, str(specific_date))
                                            specific_date_oi_cache[cache_key] = oi_value
                                            print(f"Fetched and cached specific date OI for {i} (token {TokenKey}) on {specific_date}: {oi_value}")
                                        except Exception as e:
                                            print(f"Error fetching specific date OI for {i}: {e}")
                                            oi_value = 0  # Default to 0 if there's an error
                                else:
                                    # Use previous day logic
                                    if TokenKey in prev_day_oi_cache and not symbols_changed:
                                        oi_value = prev_day_oi_cache[TokenKey]
                                        print(f"Using cached previous day OI for {i}: {oi_value}")
                                    else:
                                        try:
                                            oi_value = get_prev_day_oi_for_symbol(TokenKey)
                                            prev_day_oi_cache[TokenKey] = oi_value
                                            print(f"Fetched and cached previous day OI for {i} (token {TokenKey}): {oi_value}")
                                        except Exception as e:
                                            print(f"Error fetching previous day OI for {i}: {e}")
                                            oi_value = 0  # Default to 0 if there's an error
                                
                                # Get lot size from cache or fetch if needed
                                if TokenKey in lot_size_cache and not symbols_changed:
                                    lot_size = lot_size_cache[TokenKey]
                                else:
                                    try:
                                        lot_size = GetLotSize(TokenKey)
                                        lot_size_cache[TokenKey] = lot_size
                                    except Exception as e:
                                        print(f"Error fetching lot size for {i}: {e}")
                                        lot_size = 1  # Default to 1 if there's an error
                                
                                lst = [
                                    live_data[TokenKey].get("Open", "-"),
                                    live_data[TokenKey].get("High", "-"),
                                    live_data[TokenKey].get("Low", "-"),
                                    live_data[TokenKey].get("Close", "-"),
                                    live_data[TokenKey].get("Vwap", "-"),
                                    live_data[TokenKey].get("bp1", "-"),
                                    live_data[TokenKey].get("sp1", "-"),
                                    live_data[TokenKey].get("Volume", "-"),
                                    live_data[TokenKey].get("OI", "-"),
                                    live_data[TokenKey].get("LTP", "-"),
                                    round(live_data[TokenKey].get("change", 0), 2),
                                    "",  # Empty column (12th column)
                                    oi_value,  # OI value in Column N (13th column) - either specific date or previous day
                                    lot_size  # Lot size in Column O (14th column)
                                ]
                            else:
                                # If no live data, show default values
                                lst = ["-"] * 11 + [""] + [0] + [1]
                        except Exception as e:
                            print(f"Error processing data for {i}: {e}")
                            # Show default values even if there's an error
                            lst = ["-"] * 11 + [""] + [0] + [1]
                    elif i in subs_lst:
                        # Symbol is in subs_lst but not in Symbol_Token
                        lst = ["-"] * 11 + [""] + [0] + [1]
                else:
                    # For empty rows, still add empty data to maintain row alignment
                    lst = [None] * 14
                
                main_list.append(lst)

            # Update Excel with live data (starting from column B since column A contains symbols)
            dl.range("b4:o1000").value = main_list
            
            # Small delay to prevent excessive CPU usage but keep it responsive
            import time
            time.sleep(0.1)  # 100ms delay for more responsive updates
                
        except Exception as e:
            print(f"Error in data live loop: {e}")
            import traceback
            traceback.print_exc()
            # Small delay on error to prevent excessive CPU usage
            import time
            time.sleep(1)

# =============================================================================
# INSTRUMENT DATA MANAGEMENT
# =============================================================================

def Zerodha_Token():
    """Download and process all instrument tokens"""
    global kite, df_instrument, Initial_Subscribr_TokenList
    
    # Initialize with Nifty 50 token
    Initial_Subscribr_TokenList = [256265]
    
    print("Zerodha instrument token download started, may take up to 2-3 minutes...")
    try:
        instruments = kite.instruments()
        df_instrument = pd.DataFrame(instruments, index=None)
        print(f"Downloaded {len(df_instrument)} instruments")
        
        # Show some sample data
        print("Sample instrument data:")
        print(df_instrument.head(5).to_string())
        
        # Subscribe to active MCX symbols for live data
        active_mcx_symbols = ['CRUDEOIL', 'GOLDPETAL', 'NATURALGAS', 'SILVERM']
        df_subscribe_token = df_instrument[
            (df_instrument.segment == 'MCX-FUT') & 
            (df_instrument.name.isin(active_mcx_symbols))
        ]

        Initial_Subscribr_TokenList.extend(df_subscribe_token['instrument_token'].tolist())
        
        # Save instrument data to CSV for reference
        try:
            df_instrument.to_csv("Instrument.csv", index=False)       
        except Exception:
            pass
            
        print("Zerodha instrument token download completed")
        
    except Exception as e:
        print(f"Error in Zerodha_Token: {e}")
        # Try to load from existing CSV file as fallback
        try:
            print("Attempting to load instruments from CSV file...")
            df_instrument = pd.read_csv("Instrument.csv")
            print(f"Loaded {len(df_instrument)} instruments from CSV file")
            
            # Subscribe to active MCX symbols for live data
            active_mcx_symbols = ['CRUDEOIL', 'GOLDPETAL', 'NATURALGAS', 'SILVERM']
            df_subscribe_token = df_instrument[
                (df_instrument.segment == 'MCX-FUT') & 
                (df_instrument.name.isin(active_mcx_symbols))
            ]

            Initial_Subscribr_TokenList.extend(df_subscribe_token['instrument_token'].tolist())
            print("Successfully loaded instruments from CSV as fallback")
        except Exception as csv_error:
            print(f"Error loading instruments from CSV: {csv_error}")
            raise e  # Re-raise the original error if CSV loading also fails

# =============================================================================
# THREAD MANAGEMENT
# =============================================================================

def StartThread():
    """Start all enabled trading threads based on configuration"""
    global excel_master

    try:
        Config_sheet = excel_master.sheets['Config']
        threads = []
        
        # Check which features are enabled in config
        trade_terminal_enabled = Config_sheet.range("b2").value
        print(f"Trade Terminal enabled: {trade_terminal_enabled}")
        
        if trade_terminal_enabled:
            print("Starting Trade Terminal and Position Management threads...")
            threads.append(Thread(target=start_Trade_Terminal))
            threads.append(Thread(target=start_Open_Position))      
           
        # Disabled Option Chain threads to reduce API load
        # if Config_sheet.range("b4").value:
        #     print("Starting Option Chain thread...")
        #     threads.append(Thread(target=start_optionchain))
        # 
        # if Config_sheet.range("b5").value:
        #     print("Starting Option Chain Pro thread...")
        #     threads.append(Thread(target=start_optionchain_Pro))
 
        # Check if data_Live feature is enabled (using b6 as the config cell)
        data_live_enabled = Config_sheet.range("b6").value
        print(f"Data Live enabled: {data_live_enabled}")
        
        if data_live_enabled:
            print("Starting Data Live thread...")
            threads.append(Thread(target=start_data_Live))
 
        if threads:
            print(f"Starting {len(threads)} threads...")
            # Start all threads
            for thread in threads:
                thread.start()

            # Wait for all threads to complete
            for thread in threads:
                thread.join()
        else:
            print("ERROR: Please select at least one feature in config sheet and restart the application")
        
    except Exception as e:
        print(f"Error in StartThread: {e}")
        import traceback
        traceback.print_exc()

# =============================================================================
# MAIN EXECUTION FUNCTION
# =============================================================================

def run_trading_system(excel_filename=None):
    """Main function to initialize and run the trading system"""
    global excel_master, kws, TradeTerminalFileName
    
    # Set the Excel filename from parameter or use default
    if excel_filename:
        TradeTerminalFileName = excel_filename
    
    print("Excel Trader Excel Based Terminal program initialised")
    
    try:
        # Open Excel workbook
        excel_master = xw.Book(TradeTerminalFileName)
        
        # Attempt login
        if Zerodha_login() == 1:
            print("Login successful, initializing trading system...")
            
            try:
                # Download instrument tokens
                Zerodha_Token()
                
                # Initialize websocket
                kws = kite.kws()

                # Assign websocket callbacks
                kws.on_ticks = on_ticks
                kws.on_order_update = on_order_update
                kws.on_connect = on_connect
                kws.on_error = on_error
                kws.on_reconnect = on_reconnect
                kws.on_noreconnect = on_noreconnect

                # Connect websocket in threaded mode
                kws.connect(threaded=True)
            
                # Start all configured threads
                StartThread()
                
                print("Trading system started successfully!")
                
            except Exception as e:
                print(f"Error initializing trading system: {e}")
                import traceback
                traceback.print_exc()
        else:
            print("Login failed - please check your credentials in keys.py")
            
    except Exception as e:
        print(f"Critical error in run_trading_system: {e}")
        import traceback
        traceback.print_exc()

# =============================================================================
# ENTRY POINT
# =============================================================================

# Only run automatically if this file is executed directly (not imported)
if __name__ == "__main__":
    import sys
    
    # Check if Excel filename is provided as command-line argument
    if len(sys.argv) > 1:
        excel_filename = sys.argv[1]
        print(f"Using Excel file: {excel_filename}")
        run_trading_system(excel_filename)
    else:
        # Prompt user to enter Excel file name
        print("Enter the Excel File Name (.xlsm): ", end='', flush=True)
        try:
            excel_filename = input().strip()
            if excel_filename:
                print(f"Using Excel file: {excel_filename}")
                run_trading_system(excel_filename)
            else:
                print("Using default Excel file: Zerodha_Trade_Terminal_V3.xlsm")
                run_trading_system()
        except Exception as e:
            print("Using default Excel file: Zerodha_Trade_Terminal_V3.xlsm")
            run_trading_system()