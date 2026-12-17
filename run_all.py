import shutil
import subprocess
import sys
from playwright.sync_api import sync_playwright

REG_DIR = r"C:\MIGRAMS_Reg"
DL_DIR = r"C:\MIGRAMS_Auto"

REG_SCRIPT = rf"{REG_DIR}\migrams_register.py"
DL_SCRIPT = rf"{DL_DIR}\migrams_download.py"

REG_EXCEL = rf"{REG_DIR}\passports.xlsx"
DL_EXCEL = rf"{DL_DIR}\passports.xlsx"

REG_PAGE_URL = "https://migrams.fwcms.com.my/ram/worker-profile?create"
SEARCH_WORKER_URL = "https://migrams.fwcms.com.my/ram/worker-search"


def get_active_page(context):
    for pg in context.pages:
        if "migrams" in (pg.url or "").lower():
            return pg
    if len(context.pages) > 0:
        return context.pages[0]
    return context.new_page()


def go_to_url(target_url, label):
    try:
        with sync_playwright() as p:
            browser = p.chromium.connect_over_cdp("http://localhost:9222")
            context = browser.contexts[0]
            page = get_active_page(context)

            page.bring_to_front()
            page.wait_for_timeout(500)

            current_url = page.url or ""
            if target_url not in current_url:
                page.goto(target_url, wait_until="domcontentloaded", timeout=20000)

            page.wait_for_load_state("domcontentloaded", timeout=20000)
            page.wait_for_timeout(1000)
            print(f" -> {label} পেজ লোড হয়েছে।")
    except Exception as e:
        print(f" -> {label} পেজে যেতে সমস্যা হয়েছে: {e}")


def run_cmd(script_path, work_dir, title):
    print(f"\n===============================")
    print(f"শুরু হচ্ছে: {title}")
    print(f"===============================\n")
    res = subprocess.run([sys.executable, script_path], cwd=work_dir, check=False)
    print(f" -> {title} শেষ হয়েছে (exit code: {res.returncode})")
    return res.returncode


if __name__ == "__main__":
    # ১. যে পেজই খোলা থাকুক, আগে Create Worker Profile পেজে নিয়ে যাওয়া
    go_to_url(REG_PAGE_URL, "Registration")
    run_cmd(REG_SCRIPT, REG_DIR, "Worker Registration")

    # ২. আপডেট হওয়া passports.xlsx ডাউনলোড ফোল্ডারে কপি করা
    try:
        shutil.copy2(REG_EXCEL, DL_EXCEL)
        print(" -> আপডেট হওয়া passports.xlsx ফাইল MIGRAMS_Auto-তে কপি হয়েছে।")
    except Exception as e:
        print(f" -> Excel কপি করতে সমস্যা হয়েছে: {e}")

    # ৩. Registration শেষ হলে Search Worker পেজে গিয়ে Download চালানো
    go_to_url(SEARCH_WORKER_URL, "Search Worker")
    run_cmd(DL_SCRIPT, DL_DIR, "Worker Download")

    print("\nপ্রক্রিয়া সম্পন্ন হয়েছে!")