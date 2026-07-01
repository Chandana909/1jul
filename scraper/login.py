import json
import logging
import os
import time
from pathlib import Path

from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

logger = logging.getLogger("screener_scraper")

LOGIN_URL = "https://www.screener.in/login/"
CREDS_FILE = Path(__file__).resolve().parent.parent / "screener_creds.json"


def _load_credentials():
    email = os.environ.get("SCREENER_EMAIL")
    password = os.environ.get("SCREENER_PASSWORD")
    if email and password:
        return email, password
    if CREDS_FILE.exists():
        try:
            data = json.loads(CREDS_FILE.read_text())
            return data.get("email"), data.get("password")
        except Exception:
            pass
    return None, None


def login_if_configured(driver) -> bool:
    email, password = _load_credentials()
    if not email or not password:
        logger.info("No credentials found - scraping public data only.")
        return False

    try:
        driver.get(LOGIN_URL)
        wait = WebDriverWait(driver, 15)
        username_field = wait.until(EC.presence_of_element_located((By.ID, "id_username")))
        password_field = driver.find_element(By.ID, "id_password")

        username_field.clear()
        username_field.send_keys(email)
        password_field.clear()
        password_field.send_keys(password)

        driver.find_element(By.CSS_SELECTOR, "form button[type='submit']").click()
        time.sleep(2)

        if "login" in driver.current_url:
            logger.warning("Login failed (still on login page). Continuing without login.")
            return False

        logger.info("Logged in to Screener.in as %s", email)
        return True
    except Exception as exc:
        logger.warning("Login attempt failed: %s. Continuing without login.", exc)
        return False
