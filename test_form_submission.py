"""
Test script for verifying that the 'Log Learning Session' form and submit button work,
and that submitting test data triggers the ML prediction and database persistence.
"""

import time
import os
import sys

# Force UTF-8 stdout encoding for safety
sys.stdout.reconfigure(encoding='utf-8')

from selenium import webdriver
from selenium.webdriver.chrome.options import Options as ChromeOptions
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from src.database import get_student_records

def test_submission():
    print("==================================================")
    print("TESTING LOG LEARNING SESSION & FORM SUBMISSION")
    print("==================================================")

    # Check database records count before
    records_before = get_student_records("9924037003")
    count_before = len(records_before)
    print(f"[INFO] Database records count before submission: {count_before}")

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

        # Wait for page to initialize
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.XPATH, "//label[contains(., 'Log Learning Session')]"))
        )

        # Step 1: Navigate to 'Log Learning Session'
        print("[INFO] Clicking 'Log Learning Session' in sidebar...")
        nav_item = driver.find_element(By.XPATH, "//label[contains(., 'Log Learning Session')]")
        nav_item.click()
        time.sleep(4)

        # Step 2: Confirm submit button exists and is rendered
        print("[INFO] Searching for submit button 'Analyze & Save to Database'...")
        submit_btn = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.XPATH, "//button[contains(., 'Analyze & Save to Database')]"))
        )
        assert submit_btn is not None, "Submit button not found!"
        print(f"  --> PASS: Submit button found: '{submit_btn.text}' (Enabled: {submit_btn.is_enabled()})")

        # Step 3: Click the submit button
        print("[INFO] Clicking 'Analyze & Save to Database'...")
        driver.execute_script("arguments[0].scrollIntoView(true);", submit_btn)
        time.sleep(1)
        submit_btn.click()

        # Step 4: Wait for success notification
        print("[INFO] Waiting for submission success message and AI prediction...")
        success_msg = WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.XPATH, "//*[contains(text(), 'successfully analyzed and saved to database')]"))
        )
        print(f"  --> PASS: Success alert confirmed: '{success_msg.text}'")

        # Step 5: Save screenshot showing success message and live prediction
        out_dir = os.path.dirname(os.path.abspath(__file__))
        screenshot_path = os.path.join(out_dir, "form_submission_success.png")
        driver.save_screenshot(screenshot_path)
        print(f"[SUCCESS] Saved proof screenshot: {screenshot_path}")

        # Step 6: Verify database record count increased
        records_after = get_student_records("9924037003")
        count_after = len(records_after)
        print(f"[INFO] Database records count after submission: {count_after}")
        assert count_after == count_before + 1, f"Expected {count_before + 1}, got {count_after}"
        
        latest_record = records_after[0] # Ordered by record_id DESC
        print("\n[VERIFIED LATEST INSERTED RECORD IN SQLITE]:")
        print(f"  • Record ID:       {latest_record['record_id']}")
        print(f"  • Topic:           {latest_record['topic']}")
        print(f"  • Subject:         {latest_record['subject']}")
        print(f"  • Quiz Score:      {latest_record['quiz_score']}%")
        print(f"  • Forgetting Risk: {latest_record['forgetting_risk_pct']}% ({latest_record['risk_level']})")
        print(f"  • Recommendation:  '{latest_record['recommendation_text']}'")
        print(f"  • Action Plan:     '{latest_record['action_plan'][:80]}...'")

        print("\n==================================================")
        print("ALL FORM SUBMISSION TESTS PASSED WITH 100% SUCCESS!")
        print("==================================================")

    finally:
        driver.quit()

if __name__ == "__main__":
    test_submission()
