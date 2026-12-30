from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
import time
import os

opts = Options()
opts.add_argument('--headless=new')
opts.add_argument('--window-size=1440,1000')
driver = webdriver.Chrome(options=opts)
try:
    driver.get('http://localhost:8501')
    time.sleep(5)
    
    # 1. Capture Database Tab
    elem = driver.find_element(By.XPATH, '//*[contains(text(), "Study Records Database")]')
    elem.click()
    time.sleep(4)
    driver.save_screenshot('database_final.png')
    print('database_final.png captured, size:', os.path.getsize('database_final.png'))

    # 2. Capture Analytics Tab
    elem_an = driver.find_element(By.XPATH, '//*[contains(text(), "Deep Analytics & Insights")]')
    elem_an.click()
    time.sleep(4)
    driver.save_screenshot('analytics_final.png')
    print('analytics_final.png captured, size:', os.path.getsize('analytics_final.png'))

finally:
    driver.quit()
