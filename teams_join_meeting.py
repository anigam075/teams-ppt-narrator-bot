from playwright.sync_api import sync_playwright, TimeoutError as PWTimeoutError
import urllib.parse
import time
import re
import os
import json

def _normalize_msg(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").strip().lower())

def load_config():
    with open("config.json", "r", encoding="utf-8") as f:
        return json.load(f)

def download_uploaded_attachment_via_menu(page, save_as: str = "input.pptx"):
    """
    Clicks: More attachment options -> Download
    and SAVES the browser download to `save_as`.
    """
    more_btn_sel = "button[title='More attachment options']"

    # Prefer role=menuitem clicks; Teams often uses menuitem for download action
    download_item_selectors = [
        "div[role='menuitem']:has-text('Download')",
        "button[role='menuitem']:has-text('Download')",
        "span:has-text('Download')",
        "button:has-text('Download')",
        "text=Download",
    ]

    # New code added v1.1
    # 1) Open the attachment menu (scoped to last message if possible)
    # new code added end v1.1
    try:
        # New code added v1.1
        try:
            page.locator("div[data-testid='message-wrapper']").last.hover(timeout=3000)
            page.wait_for_timeout(300)
        except Exception:
            pass
        last_msg = page.locator("div[data-testid='message-wrapper']").last
        btn = last_msg.locator(more_btn_sel).first
        if btn.count() == 0:
            btn = page.locator(more_btn_sel).last
        # new code added end v1.1
        btn.wait_for(state="visible", timeout=20000)
        try:
            btn.click(timeout=4000)
        except Exception:
            btn.click(timeout=4000, force=True)
        page.wait_for_timeout(500)
        print("Clicked: More attachment options")
    except Exception as e:
        raise RuntimeError(f"Could not click 'More attachment options'. Details: {e}")

    # 2) Click download while expecting a browser download event
    clicked = False
    last_err = None

    for sel in download_item_selectors:
        try:
            item = page.locator(sel).first
            item.wait_for(state="visible", timeout=8000)

            print(f"Trying download selector: {sel}")
            with page.expect_download(timeout=30000) as dlinfo:
                try:
                    item.click(timeout=4000)
                except Exception:
                    item.click(timeout=4000, force=True)

            download = dlinfo.value

            # Keep original filename if present; otherwise use save_as
            suggested = None
            try:
                suggested = download.suggested_filename
            except Exception:
                suggested = None

            final_name = save_as
            if suggested and (suggested.lower().endswith(".pptx") or suggested.lower().endswith(".ppt")):
                final_name = suggested

            # New code added v1.2
            try:
                cfg = load_config()
                attachments_dir = cfg.get("attachments_dir", "attachments")
            except Exception:
                attachments_dir = "attachments"
            os.makedirs(attachments_dir, exist_ok=True)
            final_path = os.path.join(attachments_dir, final_name)
            download.save_as(final_path)
            print(f"Downloaded attachment -> {final_path}")
            # new code added end v1.2

            clicked = True
            break
        except Exception as e:
            last_err = e
            continue

    if not clicked:
        raise RuntimeError(f"Could not trigger download from menu. Last error: {last_err}")

def wait_for_ppt_upload(page, timeout_seconds=600):
    start = time.time()
    print("\nWaiting for PPT upload in chat (link OR direct attachment)...\n")

    wrapper_sel = "div[data-testid='message-wrapper']"
    try:
        page.locator(wrapper_sel).first.wait_for(timeout=20000)
    except Exception:
        raise TimeoutError("No chat messages found (message-wrapper missing). Is meeting chat open?")

    last_fingerprint = None  # prevents repeated prints on the same last message

    while time.time() - start < timeout_seconds:
        wrappers = page.locator(wrapper_sel)
        cnt = wrappers.count()
        if cnt == 0:
            page.wait_for_timeout(1200)
            continue

        last = wrappers.nth(cnt - 1)
        try:
            raw = (last.inner_text(timeout=1500) or "").strip()
        except Exception:
            raw = ""
        fingerprint = _normalize_msg(raw)[:200]

        if fingerprint and fingerprint != last_fingerprint:
            last_fingerprint = fingerprint
            print(f"[ppt-watch] last bubble: {raw.replace(chr(10), ' ')[:160]}")
        try:
            links = last.locator("a[href]")
            link_count = links.count()
            for i in range(min(link_count, 12)):
                href = links.nth(i).get_attribute("href")
                if not href:
                    continue
                h = href.lower()
                if (".pptx" in h) or (".ppt" in h) or ("powerpoint" in h) or ("presentation" in h):
                    print("PPT link detected:", href)
                    return {"type": "link", "href": href}
        except Exception:
            pass
        lower_raw = raw.lower()
        if ".pptx" in lower_raw or ".ppt" in lower_raw:
            filename = None
            try:
                tokens = re.split(r"\s+", raw)
                for t in tokens:
                    tt = t.strip().strip("()[]{}:,;\"'")
                    if tt.lower().endswith(".pptx") or tt.lower().endswith(".ppt"):
                        filename = tt
                        break
            except Exception:
                filename = None
            # New code added v1.1
            # Teams often hides the file actions until hover; return attachment as soon as the file card is detected.
            try:
                last.hover(timeout=1500)
                page.wait_for_timeout(300)
            except Exception:
                pass
            has_attachment_hint = ("has an attachment" in lower_raw) or bool(filename)
            if has_attachment_hint:
                try:
                    more_btn = last.locator("button[title='More attachment options']").first
                    if more_btn.count():
                        print("PPT attachment bubble detected (menu path). Returning attachment for menu download.")
                        return {"type": "attachment", "href": None, "filename": filename}
                except Exception:
                    pass
                # Even if the menu button is not visible yet, proceed and let the menu-download helper retry after hover.
                print("PPT attachment bubble detected (text/file card). Returning attachment for menu download.")
                return {"type": "attachment", "href": None, "filename": filename}
            # new code added end v1.1
            try:
                anchors = last.locator("a[href]")
                a_cnt = anchors.count()
                for i in range(min(a_cnt, 12)):
                    href = anchors.nth(i).get_attribute("href")
                    if not href:
                        continue
                    h = href.lower()
                    if ("sharepoint" in h) or ("onedrive" in h) or ("download" in h) or (".ppt" in h):
                        print("PPT attachment href detected:", href)
                        return {"type": "attachment", "href": href, "filename": filename}
            except Exception:
                pass
            download_btn_selectors = [
                "button:has-text('Download')",
                "a:has-text('Download')",
                "[aria-label*='Download']",
                "[title*='Download']",
            ]
            for sel in download_btn_selectors:
                try:
                    btn = last.locator(sel).first
                    if btn.count() and btn.is_visible(timeout=800):
                        print("PPT attachment download button detected (no href):", sel)
                        return {"type": "attachment_button", "selector": sel, "filename": filename}
                except Exception:
                    continue
            print("PPT upload bubble detected but download control not visible yet. Retrying...")
        page.wait_for_timeout(1200)
    raise TimeoutError("No PPT uploaded (link/attachment not detected).")



def wait_for_start_ppt(page, timeout_seconds: int = 600):
    start = time.time()
    last_seen = None
    wrapper_sel = "div[data-testid='message-wrapper']"
    inner_text_selectors = [
        "[data-tid='messageBodyContent']",
        "[data-tid='messageBody']",
        "div[dir='auto']",
        "span",
    ]
    try:
        page.locator(wrapper_sel).first.wait_for(timeout=15000)
    except Exception:
        raise TimeoutError("No chat messages found (message-wrapper not present). Is meeting chat open?")

    while time.time() - start < timeout_seconds:
        msg_text = None

        try:
            wrappers = page.locator(wrapper_sel)
            cnt = wrappers.count()
            if cnt > 0:
                last = wrappers.nth(cnt - 1)
                for inner in inner_text_selectors:
                    try:
                        loc = last.locator(inner).last
                        if loc.count() == 0:
                            continue
                        t = loc.inner_text(timeout=1500).strip()
                        if t:
                            msg_text = t
                            break
                    except Exception:
                        continue
                if not msg_text:
                    msg_text = last.inner_text(timeout=2000).strip()

        except Exception:
            msg_text = None

        if msg_text:
            norm = _normalize_msg(msg_text)
            if norm != last_seen:
                last_seen = norm
                print(f"[chat] last message: {msg_text.replace('\\n',' ')[:160]}")
            if norm == "start ppt":
                print("Detected command: start ppt")
                ppt_info = wait_for_ppt_upload(page, timeout_seconds=900)
                print("PPT info:", ppt_info)
                # For uploads, always try the menu-download approach first (your proven UI path)
                if ppt_info.get("type") in ("attachment", "attachment_button", "attachment_click"):
                    download_uploaded_attachment_via_menu(page, save_as="input.pptx")
                print("Attachment download flow triggered. Now we will detect the downloaded file next step.")
                input("Press ENTER to proceed...")
                return True
            lines = [l.strip() for l in msg_text.splitlines() if l.strip()]
            if lines:
                last_line_norm = _normalize_msg(lines[-1])
                if last_line_norm == "start ppt":
                    print("Detected command: start ppt")
                    ppt_info = wait_for_ppt_upload(page, timeout_seconds=900)
                    print("PPT info:", ppt_info)
# For uploads, always try the menu-download approach first (your proven UI path)
                    if ppt_info.get("type") in ("attachment", "attachment_button", "attachment_click"):
                        download_uploaded_attachment_via_menu(page, save_as="input.pptx")
                    print("Attachment download flow triggered. Now we will detect the downloaded file next step.")
                    input("Press ENTER to proceed...")
                    return True
        page.wait_for_timeout(1200)
    raise TimeoutError("Timed out waiting for 'start ppt' in meeting chat.")

def join_teams_meeting(meeting_url: str):
    with sync_playwright() as p:
        browser = p.chromium.launch(
            headless=False,
            args=[
                "--use-fake-ui-for-media-stream",
            ],
        )
        context = browser.new_context(
            storage_state="storage_state.json",
            permissions=["microphone", "camera"],
            accept_downloads=True, 
        )
        context.grant_permissions(["microphone", "camera"], origin="https://teams.microsoft.com")
        context.grant_permissions(["microphone", "camera"], origin="https://teams.live.com")

        page = context.new_page()
        def normalize_meeting_url(url: str) -> str:
            if "teams.live.com/dl/launcher/launcher.html" in url and "url=" in url:
                parsed = urllib.parse.urlparse(url)
                qs = urllib.parse.parse_qs(parsed.query)
                inner = qs.get("url", [""])[0]  # e.g. "/_#/meet/...."
                inner = urllib.parse.unquote(inner)
                return f"https://teams.live.com{inner}"
            return url
        meeting_url = normalize_meeting_url(meeting_url)
        page.goto(meeting_url, wait_until="domcontentloaded")
        page.wait_for_timeout(1500)
        continue_selectors = [
            "button:has-text('Continue on this browser')",
            "text=Continue on this browser",
        ]
        for sel in continue_selectors:
            try:
                if page.locator(sel).first.is_visible(timeout=1500):
                    page.locator(sel).first.click()
                    break
            except Exception:
                pass
        page.wait_for_timeout(2000)
        join_selectors = [
            "button:has-text('Join now')",
            "button:has-text('Join')",
            "[data-tid='prejoin-join-button']",
            "button[aria-label*='Join']",
        ]
        joined = False
        for sel in join_selectors:
            try:
                page.locator(sel).first.wait_for(timeout=8000)
                page.locator(sel).first.click()
                joined = True
                break
            except PWTimeoutError:
                continue
        if not joined:
            print("Could not find Join button. The UI likely changed or you are not on pre-join screen.")
            print("Next: we’ll use Playwright codegen to capture correct selectors.")
            return

        print("Clicked Join. Waiting inside meeting...")
        page.wait_for_timeout(12000)
        page.mouse.move(500, 10)
        page.wait_for_timeout(300)
        page.mouse.move(500, 300)
        page.wait_for_timeout(300)

        meeting_chat_selectors = [
            "button[data-track-action-scenario='callShowConversation']",
            "button[data-inp='chat-button']",
            "button[aria-label*='Show conversation']",
            "button[aria-label*='Conversation']",
            "button:has-text('Conversation')",
            "button:has-text('Show conversation')",
        ]

        opened = False
        for sel in meeting_chat_selectors:
            try:
                loc = page.locator(sel).first
                loc.wait_for(state="attached", timeout=12000)
                try:
                    loc.wait_for(state="visible", timeout=6000)
                except Exception:
                    page.mouse.move(500, 10)
                    page.wait_for_timeout(300)
                    loc.wait_for(state="visible", timeout=6000)
                try:
                    loc.click(timeout=4000)
                except Exception:
                    loc.click(timeout=4000, force=True)
                opened = True
                print("Meeting chat opened")
                chat_input_selectors = [
                    "div[contenteditable='true'][role='textbox']",
                    "textarea",
                    "[data-tid='ckeditor']",
                ]
                for csel in chat_input_selectors:
                    try:
                        if page.locator(csel).first.is_visible(timeout=3000):
                            print("Meeting chat input detected")
                            break
                    except Exception:
                        pass
                break
            except Exception:
                continue

        if not opened:
            more_selectors = [
                "button[aria-label*='More actions']",
                "button[aria-label*='More']",
                "[data-tid='callingMoreButton']",
                "button[data-track-action-scenario*='callMoreActions']",
            ]
            for sel in more_selectors:
                try:
                    loc = page.locator(sel).first
                    loc.wait_for(timeout=3000)
                    loc.click()
                    page.wait_for_timeout(800)

                    more_chat_selectors = [
                        "button[aria-label*='Show conversation']",
                        "button:has-text('Show conversation')",
                        "button:has-text('Conversation')",
                        "text=Conversation",
                    ]
                    for csel in more_chat_selectors:
                        try:
                            cloc = page.locator(csel).first
                            cloc.wait_for(timeout=2500)
                            cloc.click()
                            opened = True
                            print("Meeting chat opened (via More actions)")
                            break
                        except Exception:
                            continue

                    if opened:
                        break
                except Exception:
                    continue

        page.wait_for_timeout(1500)

        if not opened:
            print("Could not open meeting chat. We'll capture the exact selector using Playwright codegen.")

        print("\nBot is now waiting for meeting chat command: start ppt")
        print("Type 'start ppt' in the MEETING chat to continue.\n")
        wait_for_start_ppt(page, timeout_seconds=900)

        leave_selectors = [
            "button:has-text('Leave')",
            "[data-tid='call-hangup']",
            "[aria-label*='Leave']",
        ]
        for sel in leave_selectors:
            try:
                if page.locator(sel).first.is_visible(timeout=2000):
                    page.locator(sel).first.click()
                    break
            except Exception:
                pass

        context.close()
        browser.close()

if __name__ == "__main__":
    meeting_url = input("Paste Teams meeting URL (full link from invite): ").strip()

    print("\nNOTE: If you see the browser prompt 'Open Microsoft Teams?',")
    print("Playwright cannot click 'Cancel' because it is a browser external-protocol dialog.")
    print("Fix it by uninstalling Teams desktop OR disabling the msteams protocol handler.\n")

    try:
        join_teams_meeting(meeting_url)
    except TimeoutError as e:
        print(str(e))
