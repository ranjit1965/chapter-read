
import time
import pandas as pd
import os
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

EXCEL_PATH = r"C:\Users\vectra\Desktop\chapter\Redhat_Automation_Final\users.xlsx"

def extract_chapter_links(data):
    email = data["email"]
    password = data["password"]
    course_url = data["course_url"]

    print(f"[INFO] Extracting chapters for: {email}")

    driver = webdriver.Chrome()

    try:
        # Step 1: Login
        driver.get("https://sso.redhat.com/auth/realms/redhat-external/protocol/openid-connect/auth"
                   "?response_type=code&client_id=rha-webapp-prod"
                   "&redirect_uri=https%3A%2F%2Frha.ole.redhat.com%2Frha%2Fauth_idp%2F%40%40redirect"
                   "&scope=profile+openid+email")
        time.sleep(3)

        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.ID, "username-verification"))
        ).send_keys(email)

        WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.ID, "login-show-step2"))
        ).click()
        time.sleep(2)

        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.ID, "password"))
        ).send_keys(password)

        # Remove the blocking black bar (consent popup)
        try:
            driver.execute_script("""
            let bar = document.querySelector('#consent_blackbar');
            if (bar) { bar.style.display = 'none'; }
            """)
            time.sleep(1)
        except Exception as e:
            print(f"[WARN] Consent overlay not removed: {e}")


        WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.ID, "rh-password-verification-submit-button"))
        ).click()

        # Wait for login success
        WebDriverWait(driver, 15).until(
            EC.url_contains("rha.ole.redhat.com")
        )
        print("[INFO] ✅ Login successful.")

        # Step 2: Navigate to course page
        driver.get(course_url)
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.CLASS_NAME, "tab-content"))
        )
        time.sleep(3)
        print("[INFO] ✅ Course page loaded.")

        # Step 3: Extract chapter links
        container = driver.find_element(By.CLASS_NAME, "tab-content")

        # Scroll to load all content
        driver.execute_script("""
            arguments[0].scrollTop = 0;
            arguments[0].scrollTo({ top: arguments[0].scrollHeight, behavior: 'smooth' });
        """, container)
        time.sleep(3)

        all_links = driver.execute_script("""
            const container = arguments[0];
            return Array.from(container.querySelectorAll('a')).map(a => [a.innerText.trim(), a.href]);
        """, container)

        chapter_links = []
        seen = set()
        for text, link in all_links:
            if "/pages/ch" in link and link not in seen:
                seen.add(link)
                chapter_number = link.split("/pages/")[1].split("/")[0]
                if chapter_number.startswith("ch") and chapter_number[2:].isdigit():
                    chapter_links.append({
                        "chapter_title": text if text else chapter_number.upper(),
                        "chapter_link": link
                    })

        if not chapter_links:
            raise Exception("No chapter links found.")

        print(f"[INFO] ✅ Found {len(chapter_links)} unique chapter links.")

        # Step 4: Save to Excel
        df = pd.DataFrame(chapter_links)

        if not os.path.exists(EXCEL_PATH):
            print("[INFO] Excel file not found. Creating new file.")
            pd.DataFrame().to_excel(EXCEL_PATH, index=False, sheet_name="Sheet1")

        with pd.ExcelWriter(EXCEL_PATH, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            df.to_excel(writer, sheet_name="Sheet2", index=False)

        print("[INFO] ✅ Chapter links written to Excel.")
        return f" Extracted {len(chapter_links)} chapter links and ✅ saved to Excel."

    except Exception as e:
        print(f"[ERROR] {e}")
        return f"❌ Error: {e}"

    finally:
        driver.quit()

