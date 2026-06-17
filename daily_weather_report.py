import pyautogui
import pyperclip
import openpyxl
from datetime import datetime
import subprocess
import time
import os
import webbrowser
pyautogui.FAILSAFE=True
pyautogui.PAUSE=0.5
print("STEP 1:Open the Chrome Broser and navigate to desired website")
time.sleep(2)
website_url="https://www.accuweather.com/en/in/chennai/206671/weather-forecast/206671"
webbrowser.open(website_url)
# Wait for website to open the page
time.sleep(2)
print("STEP 2:Copy the important piece of information from the page")
for _ in range(30):
    pyautogui.press("tab")
    time.sleep(0.1)
# Select text
pyautogui.hotkey("shift", "right")
pyautogui.hotkey("ctrl", "c")
time.sleep(1)

weather_data = pyperclip.paste()

if not weather_data:
    weather_data = "Weather data not copied"

print("STEP 3:open xl and append new rows and save")
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Daily Report"

ws.append(["Date & Time", "Weather Data", "Comment"])

current_dt = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

ws.append([
    current_dt,
    weather_data,
    "Good for outdoor activities"
])

today = datetime.now().strftime("%Y-%m-%d")
file_name = f"daily_report_{today}.xlsx"

wb.save(file_name)
print("STEP 4:Take screenshot of XL and save it")
os.startfile(file_name)
time.sleep(8)
screenshot_name = f"daily_report_{today}.png"

pyautogui.screenshot(screenshot_name)

print(f"Excel File: {file_name}")
print(f"Screenshot: {screenshot_name}")
