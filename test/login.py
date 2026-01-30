from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager
import time

URL = "http://10.30.21.31:8000/login"
EMAIL = "lemtuan2003@gmail.com"
PASSWORD = "Tuan2003@"

options = webdriver.ChromeOptions()
options.add_argument("--start-maximized")
options.add_argument("--ignore-certificate-errors")

driver = webdriver.Chrome(
    service=Service(ChromeDriverManager().install()),
    options=options
)

wait = WebDriverWait(driver, 15)
driver.get(URL)

# ===== Jetstream login fields =====
email = wait.until(EC.visibility_of_element_located((By.ID, "email")))
password = wait.until(EC.visibility_of_element_located((By.ID, "password")))

email.clear()
email.send_keys(EMAIL)

password.clear()
password.send_keys(PASSWORD)
password.send_keys(Keys.RETURN)

time.sleep(5)

# ===== Check login success =====
if "/dashboard" in driver.current_url:
    print("✅ Login Jetstream thành công")
else:
    print("❌ Login thất bại")

driver.quit()
