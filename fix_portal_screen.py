import time
from playwright.sync_api import sync_playwright

with sync_playwright() as p:
    browser = p.chromium.launch(channel='msedge', headless=True)
    ctx = browser.new_context(viewport={'width': 1400, 'height': 900}, device_scale_factor=1.5)
    page = ctx.new_page()
    page.goto('http://127.0.0.1:5000/auth/login')
    page.fill('#username', 'admin')
    page.fill('#password', 'admin123')
    page.click("button[type='submit']")
    time.sleep(1.5)
    page.goto('http://127.0.0.1:5000/portal/admin')
    time.sleep(2)
    page.screenshot(path=r'R:\RWD\DRONE\PROJECT APP DRONE\BLOG-WEB-SISKEDIK\screenshots\05_portal_jaringan_wifi.png')
    print('Recaptured 05_portal_jaringan_wifi.png!')
    browser.close()
