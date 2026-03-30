# ============================================================
#   LOGIN AUTOMATION SCRIPT
#   Tool used: Playwright (Python)
#   Browser: Chrome
#   For beginners - every line is explained!
# ============================================================

# Import the sync_playwright tool (this lets us control the browser)
from playwright.sync_api import sync_playwright


# ============================================================
#   STEP 1: FILL IN YOUR DETAILS HERE
#   Change these values to match your website
# ============================================================

LOGIN_URL    = "https://your-website.com/login"   # <-- Paste your login page URL here
USERNAME     = "your_username@email.com"           # <-- Your username or email
PASSWORD     = "your_password"                     # <-- Your password

# These are the HTML field names/IDs on your login page
# (See the guide at the bottom to find these values)
USERNAME_FIELD_ID = "#username"    # <-- ID of the username input box (add # before the id)
PASSWORD_FIELD_ID = "#password"    # <-- ID of the password input box (add # before the id)
LOGIN_BUTTON_ID   = "#login-btn"   # <-- ID of the login button (add # before the id)

# After login, check if this text appears on the page
# e.g. "Dashboard", "Welcome", "Home" - something that only shows after login
SUCCESS_TEXT = "Dashboard"         # <-- Text that proves login worked


# ============================================================
#   STEP 2: THE AUTOMATION CODE (no need to change this part)
# ============================================================

def test_login():

    print("=" * 50)
    print("  LOGIN AUTOMATION STARTED")
    print("=" * 50)

    # Start Playwright
    with sync_playwright() as playwright:

        # Open Chrome browser (headless=False means you can SEE the browser open)
        print("\n[1] Opening Chrome browser...")
        browser = playwright.chromium.launch(headless=False)

        # Open a new tab/page
        page = browser.new_page()

        # Make the browser window bigger so its easy to see
        page.set_viewport_size({"width": 1280, "height": 720})

        # Go to the login page
        print(f"[2] Going to: {LOGIN_URL}")
        page.goto(LOGIN_URL)

        try:
            # Type the username into the username box
            print("[3] Entering username...")
            page.fill(USERNAME_FIELD_ID, USERNAME)

            # Type the password into the password box
            print("[4] Entering password...")
            page.fill(PASSWORD_FIELD_ID, PASSWORD)

            # Click the login button
            print("[5] Clicking Login button...")
            page.click(LOGIN_BUTTON_ID)

            # Wait for the page to fully load after login (max 10 seconds)
            page.wait_for_load_state("networkidle", timeout=10000)

            # Check if login was successful by looking for success text on the page
            print(f"[6] Checking if '{SUCCESS_TEXT}' appears on page...")

            if SUCCESS_TEXT in page.content():
                print("\n✅ LOGIN SUCCESSFUL! The test PASSED.")
            else:
                print("\n❌ LOGIN FAILED! The success text was not found.")
                print("   Tip: Check your credentials or SUCCESS_TEXT value.")

        except Exception as error:
            # If something went wrong, show the error
            print(f"\n❌ ERROR: Something went wrong - {error}")
            print("   Tip: Check if your field IDs are correct.")

        finally:
            # Always close the browser at the end
            print("\n[7] Closing browser...")
            browser.close()
            print("=" * 50)
            print("  TEST COMPLETE")
            print("=" * 50)


# Run the test
test_login()


# ============================================================
#   HOW TO FIND THE FIELD IDs ON YOUR LOGIN PAGE
# ============================================================
#
#   1. Open your login page in Chrome
#   2. Right-click on the Username input box
#   3. Click "Inspect" (DevTools will open)
#   4. Look for something like:
#        <input id="username" ...>   --> use "#username"
#        <input id="email" ...>      --> use "#email"
#        <input name="user" ...>     --> use "input[name='user']"
#   5. Do the same for the Password box and Login button
#
#   IMPORTANT: In Playwright, always add # before an id
#       id="username"  -->  "#username"
#       id="loginBtn"  -->  "#loginBtn"
#
# ============================================================
#   HOW TO INSTALL AND RUN
# ============================================================
#
#   1. Install Python from https://python.org
#
#   2. Open terminal/command prompt and run these commands:
#
#        pip install playwright
#        playwright install chromium
#
#   3. Run the script:
#        python login_test_playwright.py
#
# ============================================================