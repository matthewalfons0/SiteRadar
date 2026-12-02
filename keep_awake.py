import time
from playwright.sync_api import sync_playwright

APP_URL = "https://siteradar-uk.streamlit.app/"


def wake_app():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(viewport={"width": 1920, "height": 1080})
        page = context.new_page()

        try:
            print(f"Opening {APP_URL}...")
            page.goto(APP_URL, wait_until="domcontentloaded", timeout=60000)
            page.wait_for_timeout(8000)

            # Check main page or nested iframe for Streamlit's wake-up button
            wake_btn = page.get_by_role("button", name="Yes, get this app back up!")
            if wake_btn.count() > 0:
                print("App was sleeping. Clicking wake-up button...")
                wake_btn.first.click()
                page.wait_for_timeout(15000)
            else:
                print("No sleep button on outer page — checking frames...")
                for frame in page.frames:
                    btn = frame.get_by_role("button", name="Yes, get this app back up!")
                    if btn.count() > 0:
                        print("Found wake-up button inside iframe. Clicking...")
                        btn.first.click()
                        page.wait_for_timeout(15000)
                        break

            # Wait up to 90s for Streamlit's app container on main page or inside iframe
            loaded = False
            for _ in range(18):
                if page.locator("[data-testid='stAppViewContainer'], .stApp").count() > 0:
                    loaded = True
                    break
                for frame in page.frames:
                    if frame.locator("[data-testid='stAppViewContainer'], .stApp").count() > 0:
                        loaded = True
                        break
                if loaded:
                    break
                time.sleep(5)

            print(f"Final page title: {page.title()}")
            if loaded:
                print("SUCCESS: SiteRadar is awake and rendered.")
            else:
                # If title/body loaded without timeout error, still verify page isn't an error page
                body_text = page.inner_text("body")[:300]
                print(f"Body snippet: {body_text}")
                if "SiteRadar" in body_text or "Streamlit" in page.title():
                    print("SUCCESS: SiteRadar responded.")
                else:
                    raise RuntimeError("SiteRadar container did not appear within 90s.")

        finally:
            browser.close()


if __name__ == "__main__":
    wake_app()
