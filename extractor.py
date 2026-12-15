import logging
import os
import re
import sys
from datetime import datetime
from pathlib import Path
from dotenv import load_dotenv

from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright

load_dotenv()

BASE_DIR = Path(__file__).parent
print(f"Base directory: {BASE_DIR}")
APP_URL = "https://app.hrone.cloud/app"
DOWNLOAD_DIR = BASE_DIR / os.getenv("HRONE_DOWNLOAD_DIR", r"policy_downloads")
HEADLESS = os.getenv("HRONE_HEADLESS", "true").lower() not in {"0", "false", "no"}
TIMEOUT_MS = 30_000

DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)
LOG_DIR = BASE_DIR / "logs"
LOG_DIR.mkdir(parents=True, exist_ok=True)
logging.basicConfig(
    filename=LOG_DIR / "hrone_it_policy_download.log",
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
)
logger = logging.getLogger("hrone_it_policy")


def first_visible(locator):
    for i in range(locator.count()):
        item = locator.nth(i)
        try:
            if item.is_visible():
                return item
        except Exception:
            pass
    return None


def click_text(page, text, exact=False):
    locator = page.get_by_text(text, exact=exact)
    item = first_visible(locator)
    if item is None:
        locator.first.wait_for(state="visible", timeout=TIMEOUT_MS)
        item = locator.first
    item.click(timeout=TIMEOUT_MS)


def login(page, email, password):
    page.goto(APP_URL, wait_until="domcontentloaded", timeout=TIMEOUT_MS)

    # Scope login-field detection to the login panel CSS selector supplied
    # from the HROne page's Inspect panel.
    login_panel = page.locator(
        "#login-register > div > div.col-lg-6.bg-primary-color.res-login-box > div > div"
    )
    login_panel.wait_for(state="visible", timeout=TIMEOUT_MS)

    email_box = page.locator("#hrone-username")
    email_box.wait_for(state="visible", timeout=TIMEOUT_MS)
    email_box.fill(email)

    next_button = first_visible(login_panel.get_by_role(
        "button", name=re.compile(r"^next$", re.I)
    ))
    if next_button is None:
        next_button = first_visible(page.get_by_role(
            "button", name=re.compile(r"^next$", re.I)
        ))
    if next_button is None:
        raise RuntimeError("Could not find the NEXT button.")
    next_button.click()

    password_box = page.locator("#hrone-password")
    password_box.wait_for(state="visible", timeout=TIMEOUT_MS)
    password_box.fill(password)

    submit = page.locator(
        "#login-register > div > div:nth-child(3) > "
        "div.form-group.d-flex.align-items-center.justify-content-end > "
        "button.loginform.btn.btn-success.btn-h-40.ladda-button"
    )
    submit.wait_for(state="visible", timeout=TIMEOUT_MS)
    submit.click()
    page.wait_for_load_state("domcontentloaded", timeout=TIMEOUT_MS)
    page.wait_for_timeout(2500)

    if page.locator(
        'input[autocomplete="one-time-code"], input[placeholder*="OTP" i]'
    ).count():
        raise RuntimeError("HROne requested OTP/MFA. Complete sign-in manually; automation stopped.")



def skip_product_tour_if_present(page):
    """Dismiss the HROne product-tour popup when it appears."""
    footer = page.locator(
        "body > app-root > app-main-dashboard > app-main > "
        "app-product-tour > div > div.product-tour-dialog.ng-star-inserted > "
        "div.product-tour-dialog-footer"
    )

    # The tutorial is optional and may not appear for every login.
    try:
        footer.wait_for(state="visible", timeout=4000)
    except PlaywrightTimeoutError:
        logger.info("Product tour popup did not appear.")
        return

    skip_button = first_visible(
        footer.get_by_role("button", name=re.compile(r"skip", re.I))
    )
    if skip_button is None:
        skip_button = first_visible(footer.get_by_text("Skip", exact=True))

    if skip_button is not None:
        skip_button.click(timeout=TIMEOUT_MS)
        page.wait_for_timeout(500)
        logger.info("Skipped the HROne product tour.")
    else:
        logger.warning("Product tour footer appeared, but its Skip button was not found.")

def open_it_policy(page):
    # Open My Space using the supplied HROne sidebar selector.
    # Navigate to the sidebar menu and make it visible
    my_space_label = page.locator(
    "xpath=/html/body/app-root/app-main-dashboard/app-main/div/"
    "app-sidebar/div/ul/li[6]/a/span"
)

    my_space_label.wait_for(state="attached", timeout=TIMEOUT_MS)

    my_space = my_space_label.locator(
        "xpath=.."
    )
    my_space.wait_for(state="visible", timeout=TIMEOUT_MS)
    my_space.click()
    page.wait_for_timeout(1000)

    # Open HR Handbook from the My Space submenu.
    hr_handbook = page.locator(
        "body > app-root > app-main-dashboard > app-main > div > "
        "app-sidebar > mat-sidenav-container > mat-sidenav > div > div > "
        "div > div.cls-fullscrollprofile.scrollbar > div > ul > "
        "li:nth-child(1) > ul > li:nth-child(5) > div > a"
    )
    hr_handbook.wait_for(state="visible", timeout=TIMEOUT_MS)
    hr_handbook.click()
    page.wait_for_timeout(1200)

    search_container = page.locator(
        "#mat-tab-nav-panel-0 > app-my-policy-home > "
        "app-my-policies > div > div.cls-feedsearch"
    )

    search_container.wait_for(state="visible", timeout=TIMEOUT_MS)
    # Search for IT Policy.
    search_box = search_container.locator("input").first
    search_box.wait_for(state="visible", timeout=TIMEOUT_MS)
    search_box.fill("it policy")
    page.wait_for_timeout(1000)

    # Select the matching IT Policy result/card.
    policy_card = page.locator(
        "#mat-tab-nav-panel-0 > app-my-policy-home > app-my-policies > "
        "div > div.ng-star-inserted > div:nth-child(3)"
    )
    policy_card.wait_for(state="visible", timeout=TIMEOUT_MS)
    policy_card.click()
    page.wait_for_timeout(1200)

def download_attachment(page):
    attachment = page.locator(
        "body > div.hrone-drawer-owned.p-component-overlay."
        "p-drawer-mask.p-drawer-mask--right.p-drawer-mask-active."
        "ng-star-inserted > div > div.p-drawer-content > "
        "div > app-policy-view > div > div > div > div > div."
        "col-md-8.p-0 > div > div > div > div > div > div."
        "second-heading.bg-accent-color.m-b-24 > div > div > "
        "div > div.col-lg-3 > div.font-14.primaryTxt.text-truncate > a"
    )

    attachment.wait_for(state="visible", timeout=TIMEOUT_MS)

    with page.expect_response(
        lambda response: "FileVirtualUrl" in response.url
        and response.status == 200,
        timeout=TIMEOUT_MS
    ) as response_info:
        attachment.click()

    api_response = response_info.value
    file_info = api_response.json()

    print("File API response:", file_info)

    # Find the actual file URL in the returned JSON
    file_url = next(
        (
            value for value in file_info.values()
            if isinstance(value, str)
            and value.startswith("https://")
        ),
        None
    )

    if not file_url:
        raise Exception(f"Actual PDF URL not found: {file_info}")

    # Fetch the actual PDF using the browser's authenticated context
    pdf_response = page.request.get(file_url)

    if not pdf_response.ok:
        raise Exception(f"PDF request failed: {pdf_response.status}")

    pdf_data = pdf_response.body()

    if not pdf_data.startswith(b"%PDF-"):
        raise Exception(
            f"Invalid PDF response. Content-Type: "
            f"{pdf_response.headers.get('content-type')}"
        )

    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)

    dated_file = DOWNLOAD_DIR / (
        f"JCPL_IT_Policy_{datetime.now():%Y%m%d_%H%M%S}.pdf"
    )

    latest_file = DOWNLOAD_DIR / "JCPL_IT_Policy.pdf"

    dated_file.write_bytes(pdf_data)
    latest_file.write_bytes(pdf_data)

    print(f"PDF downloaded: {dated_file}")

def main():
    email = os.getenv("HRONE_EMAIL", "").strip()
    password = os.getenv("HRONE_PASSWORD", "")
    if not email or not password:
        raise RuntimeError("Set HRONE_EMAIL and HRONE_PASSWORD environment variables.")

    logger.info("Starting IT Policy download.")
    with sync_playwright() as p:
        browser = p.chromium.launch(channel="chrome", headless=HEADLESS)
        context = browser.new_context(accept_downloads=True)
        page = context.new_page()
        page.set_default_timeout(TIMEOUT_MS)
        try:
            login(page, email, password)
            skip_product_tour_if_present(page)
            open_it_policy(page)
            download_attachment(page)
            logger.info("Download completed.")
        except PlaywrightTimeoutError as exc:
            logger.exception("HROne automation timed out.")
            raise RuntimeError("Automation timed out; inspect the log and page flow.") from exc
        except Exception:
            logger.exception("HROne download failed.")
            raise
        finally:
            context.close()
            browser.close()


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        sys.exit(1)
