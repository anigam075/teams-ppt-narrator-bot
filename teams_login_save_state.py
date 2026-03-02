from playwright.sync_api import sync_playwright, TimeoutError as PWTimeoutError

TEAMS_URL = "https://teams.microsoft.com/"

# New code added v1.6
def try_select_vb_cable_microphone(page) -> bool:
    vb_patterns = ["CABLE Output", "VB-Audio", "VB CABLE", "VB-CABLE"]

    open_device_settings_selectors = [
        "button[aria-label*='Device settings']",
        "button:has-text('Device settings')",
        "button[aria-label*='settings']",
        "button:has-text('Settings')",
        "[data-tid='toggle-device-settings']",
        "[data-tid='prejoin-device-settings-button']",
    ]

    for sel in open_device_settings_selectors:
        try:
            loc = page.locator(sel).first
            if loc.is_visible(timeout=2000):
                loc.click()
                page.wait_for_timeout(800)
                break
        except Exception:
            continue

    mic_combo_selectors = [
        "label:has-text('Microphone') + div [role='combobox']",
        "div[aria-label*='Microphone'][role='combobox']",
        "[data-tid='microphone-selector']",
        "button[aria-label*='Microphone']",
    ]

    mic_opened = False
    for sel in mic_combo_selectors:
        try:
            loc = page.locator(sel).first
            if loc.is_visible(timeout=2000):
                loc.click()
                page.wait_for_timeout(600)
                mic_opened = True
                break
        except Exception:
            continue

    if not mic_opened:
        return False

    option_selectors = []
    for p in vb_patterns:
        option_selectors.extend(
            [
                f"div[role='option']:has-text('{p}')",
                f"li[role='option']:has-text('{p}')",
                f"button:has-text('{p}')",
                f"text={p}",
            ]
        )

    for sel in option_selectors:
        try:
            opt = page.locator(sel).first
            if opt.is_visible(timeout=2000):
                opt.click()
                page.wait_for_timeout(600)
                return True
        except Exception:
            continue

    return False
# new code added end v1.6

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

        # New code added v1.6
        meeting_url = input("Paste a Teams meeting URL to open pre-join and set VB-CABLE mic (or press ENTER to skip): ").strip()
        if meeting_url:
            try:
                page.goto(meeting_url, wait_until="domcontentloaded")
                page.wait_for_timeout(2500)

                continue_selectors = [
                    "button:has-text('Continue on this browser')",
                    "text=Continue on this browser",
                ]
                for sel in continue_selectors:
                    try:
                        loc = page.locator(sel).first
                        if loc.is_visible(timeout=1500):
                            loc.click()
                            page.wait_for_timeout(1500)
                            break
                    except Exception:
                        pass

                join_selectors = [
                    "[data-tid='prejoin-join-button']",
                    "button:has-text('Join now')",
                    "button[aria-label*='Join']",
                ]
                prejoin_visible = False
                for sel in join_selectors:
                    try:
                        if page.locator(sel).first.is_visible(timeout=2000):
                            prejoin_visible = True
                            break
                    except PWTimeoutError:
                        continue
                    except Exception:
                        continue

                if prejoin_visible:
                    changed = try_select_vb_cable_microphone(page)
                    if changed:
                        print("VB-CABLE microphone selection attempted in pre-join.")
                    else:
                        print("Could not auto-select VB-CABLE. Select it manually in Device settings now.")
                        input("After selecting VB-CABLE microphone manually, press ENTER to continue...")
                else:
                    print("Pre-join screen not detected. If needed, set VB-CABLE manually once in Teams web.")
            except Exception as e:
                print(f"Pre-join VB-CABLE setup step failed: {e}")
                print("You can still set VB-CABLE manually once and continue.")
        # new code added end v1.6

        # Save login session
        context.storage_state(path="storage_state.json")
        print("Saved session to storage_state.json")

        context.close()
        browser.close()

if __name__ == "__main__":
    main()
