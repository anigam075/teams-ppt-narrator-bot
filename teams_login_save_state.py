from playwright.sync_api import sync_playwright

TEAMS_URL = "https://teams.microsoft.com/"

def main():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        context = browser.new_context()

        page = context.new_page()
        page.goto(TEAMS_URL)

        print("\n1) Login manually in the opened browser.")
        print("2) Wait until you see Teams home (chat/teams left sidebar).")
        print("3) Then come back here and press ENTER.\n")
        input("Press ENTER after login is complete...")

        # Save login session
        context.storage_state(path="storage_state.json")
        print("Saved session to storage_state.json")

        context.close()
        browser.close()

if __name__ == "__main__":
    main()