import time
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait
from webdriver_manager.chrome import ChromeDriverManager

APP_URL = "https://siteradar-uk.streamlit.app/"


def wake_app():
    options = Options()
    options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1920,1080")

    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=options,
    )

    try:
        print(f"Opening {APP_URL}...")
        driver.get(APP_URL)
        time.sleep(5)

        # Look for Streamlit's wake-up button if the app is sleeping
        wake_buttons = driver.find_elements(
            By.XPATH,
            "//button[contains(., 'Yes, get this app back up')]",
        )

        if wake_buttons:
            print("App is sleeping. Clicking wake-up button...")
            wake_buttons[0].click()
        else:
            print("No sleep button detected — checking app container...")

        # Wait up to 90 seconds for the live Streamlit app to finish rendering
        WebDriverWait(driver, 90).until(
            EC.presence_of_element_located(
                (By.CSS_SELECTOR, "div[data-testid='stAppViewContainer']")
            )
        )
        time.sleep(5)
        print("SUCCESS: SiteRadar is awake and loaded.")

    except Exception as exc:
        print(f"ERROR waking SiteRadar: {exc}")
        raise
    finally:
        driver.quit()


if __name__ == "__main__":
    wake_app()
