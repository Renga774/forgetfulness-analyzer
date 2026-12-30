"""
Script to capture clean, fully-rendered screenshots of the Streamlit dashboard tabs.
"""

import time
import os
from selenium import webdriver
from selenium.webdriver.chrome.options import Options as ChromeOptions
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from src.database import seed_sample_student_data

def capture_all():
    print("[INFO] Resetting sample data to match prompt scenarios...")
    seed_sample_student_data("9924037003", force=True)

    print("[INFO] Setting up Chrome headless driver...")
    chrome_options = ChromeOptions()
    chrome_options.add_argument("--headless=new")
    chrome_options.add_argument("--no-sandbox")
    chrome_options.add_argument("--disable-dev-shm-usage")
    chrome_options.add_argument("--disable-gpu")
    chrome_options.add_argument("--window-size=1440,1100")

    driver = webdriver.Chrome(options=chrome_options)
    
    try:
        url = "http://localhost:8501"
        print(f"[INFO] Navigating to {url}...")
        driver.get(url)
        
        out_dir = os.path.dirname(os.path.abspath(__file__))
        
        # Wait up to 15 seconds for cards or charts to render
        print("[INFO] Waiting for cards to render in the DOM...")
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.XPATH, "//*[contains(text(), 'Learning Score') or contains(text(), 'Total Topics')]"))
        )
        time.sleep(5) # Let Plotly charts finish rendering
        
        # 1. Capture Dashboard (Full view)
        dash_path = os.path.join(out_dir, "dashboard_final.png")
        driver.save_screenshot(dash_path)
        print(f"[SUCCESS] Saved Dashboard screenshot: {dash_path}")

        # Scroll down to capture the Plotly charts view
        driver.execute_script("window.scrollTo(0, 480);")
        time.sleep(2)
        charts_path = os.path.join(out_dir, "charts_final.png")
        driver.save_screenshot(charts_path)
        print(f"[SUCCESS] Saved Charts screenshot: {charts_path}")

        # Reset scroll
        driver.execute_script("window.scrollTo(0, 0);")
        time.sleep(1)

        # 2. Click "AI Risk Predictor & Simulator" in sidebar
        print("[INFO] Navigating to AI Risk Predictor & Simulator...")
        try:
            sim_radio = driver.find_element(By.XPATH, "//label[contains(., 'AI Risk Predictor')]")
            sim_radio.click()
            time.sleep(5)
            sim_path = os.path.join(out_dir, "simulator_final.png")
            driver.save_screenshot(sim_path)
            print(f"[SUCCESS] Saved Simulator screenshot: {sim_path}")
        except Exception as e:
            print(f"[WARN] Could not click simulator tab: {e}")

        # 3. Click "Log Learning Session" in sidebar
        print("[INFO] Navigating to Log Learning Session...")
        try:
            input_radio = driver.find_element(By.XPATH, "//label[contains(., 'Log Learning Session')]")
            input_radio.click()
            time.sleep(5)
            input_path = os.path.join(out_dir, "input_form_final.png")
            driver.save_screenshot(input_path)
            print(f"[SUCCESS] Saved Input Form screenshot: {input_path}")
        except Exception as e:
            print(f"[WARN] Could not click input form tab: {e}")
            
    finally:
        driver.quit()

if __name__ == "__main__":
    capture_all()
