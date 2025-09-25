import time
import traceback
import pandas as pd
from openpyxl import load_workbook
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

EXCEL_PATH =r"C:\Users\vectra\Desktop\chapter\Redhat_Automation_Final\users.xlsx"

def login_with_credentials(email, password, course_url, start_link, end_link):
    driver = webdriver.Chrome()

    try:
        driver.get("https://sso.redhat.com/auth/realms/redhat-external/protocol/openid-connect/auth?response_type=code&client_id=rha-webapp-prod&redirect_uri=https%3A%2F%2Frha.ole.redhat.com%2Frha%2Fauth_idp%2F%40%40redirect&scope=profile+openid+email")

        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.ID, "username-verification"))
        ).send_keys(email)

        WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.ID, "login-show-step2"))
        ).click()
        time.sleep(1)

        WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.ID, "password"))
        ).send_keys(password)
        time.sleep(1)

        button = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.ID, "rh-password-verification-submit-button"))
            )
        driver.execute_script("arguments[0].click();", button)
        print("🔐 Submitting login")

        # Remove overlay bar if exists
        driver.execute_script("""
            let bar = document.querySelector('#consent_blackbar');
            if (bar) { bar.style.display = 'none'; }
        """)
        time.sleep(2)

        driver.get(course_url)
        print("✅ Navigated to course page.")

        # Scroll & collect chapter links
        parent_div = WebDriverWait(driver, 15).until(
            EC.presence_of_element_located((By.CLASS_NAME, "tab-content"))
        )
        driver.execute_script("arguments[0].scrollTop = 0; arguments[0].scrollTo({ top: arguments[0].scrollHeight, behavior: 'smooth' });", parent_div)
        time.sleep(3)

        links = driver.execute_script("""
            const container = arguments[0];
            return Array.from(container.querySelectorAll('a')).map(a => a.href);
        """, parent_div)
        print(f"🔗 Found {len(links)} chapter links.")

        # Visit from start_link to end_link
        started = False
        for i, href in enumerate(links):
            if href == start_link:
                started = True
            if started:
                print(f"➡️ Visiting {i}: {href}")
                driver.get(href)
                WebDriverWait(driver, 10).until(
                    EC.presence_of_element_located((By.TAG_NAME, "body"))
                )
                time.sleep(5)
                driver.back()
                time.sleep(3)
                if href == end_link:
                    print("✅ End chapter reached. Stopping.")
                    break

        return "✅ Login successful and chapters visited."

    except Exception as e:
        print(f"[ERROR] {email}: {traceback.format_exc()}")
        return f"❌ Error: {str(e)}"
    finally:
        driver.quit()

def run_main_with_chapter_range(start_ch, end_ch):
    try:
        df_users = pd.read_excel(EXCEL_PATH, sheet_name="Sheet1", engine="openpyxl")
        df_users.columns = df_users.columns.str.strip().str.lower()

        df_links = pd.read_excel(EXCEL_PATH, sheet_name="Sheet2", engine="openpyxl")
        df_links.columns = df_links.columns.str.strip().str.lower()

        # Clean chapter links
        chapter_links = df_links["chapter_link"].dropna().tolist()
        if start_ch < 1 or end_ch > len(chapter_links):
            print("❌ Invalid chapter range.")
            return

        start_link = chapter_links[start_ch - 1]
        end_link = chapter_links[end_ch - 1]

        # Add missing columns
        if "status" not in df_users.columns:
            df_users["status"] = ""
        df_users["start_link"] = start_link
        df_users["end_link"] = end_link

        for index, row in df_users.iterrows():
            email = str(row.get("email", "")).strip()
            password = str(row.get("password", "")).strip()
            course_url = str(row.get("course_url", "")).strip()

            if not email or not password or not course_url:
                print(f"[SKIP] Missing credentials at row {index + 2}")
                continue

            print(f"🔐 Logging in as {email}")
            status = login_with_credentials(email, password, course_url, start_link, end_link)
            df_users.at[index, "status"] = status
            time.sleep(2)

            # Save updated statuses back
        with pd.ExcelWriter(EXCEL_PATH, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df_users.to_excel(writer, sheet_name="Sheet1", index=False)
            print("✅ All statuses updated in Excel.")


    except Exception as e:
        print(f"❌ Exception in run_main_with_chapter_range: {e}")

# Optional if still needed elsewhere
def run_main_from_flask():
    main()

def main():
    print("⚠️ This version is for API-based execution. Use run_main_with_chapter_range(start, end) instead.")

if __name__ == "__main__":
    main()


