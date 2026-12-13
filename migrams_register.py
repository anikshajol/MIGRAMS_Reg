import pandas as pd
from playwright.sync_api import sync_playwright

EXCEL_FILE = "passports.xlsx"
AUTO_SUBMIT = False  # প্রথমে False রেখে ১টি দেখে নিন; ঠিক থাকলে True করে দেবেন

REQUIRED_FIELDS = [
    "Name",
    "Gender",
    "Date of Birth",
    "Contact Number",
    "Passport No",
    "Passport Issue Date",
    "Passport Expiry Date",
    "Father's Name",
]

df = pd.read_excel(EXCEL_FILE, dtype=str).fillna("")
if "Reg Status" not in df.columns:
    df["Reg Status"] = ""


def get_missing_required_fields(row):
    missing = []
    for col in REQUIRED_FIELDS:
        val = str(row.get(col, "")).strip()
        if not val or val.lower() == "nan":
            missing.append(col)
    return missing


def fill_text(locator, value):
    val = str(value).strip()
    if not val:
        return
    try:
        if locator.count() > 0:
            box = locator.first
            box.click(force=True, timeout=5000)
            box.press("Control+a")
            box.fill(val)
    except Exception:
        pass


def fill_date(locator, value):
    val = str(value).strip()
    if not val:
        return
    try:
        if locator.count() > 0:
            box = locator.first
            box.click(force=True, timeout=5000)
            box.press("Control+a")
            box.type(val, delay=30)
    except Exception:
        pass


def select_relationship_father(select_locator):
    if select_locator.count() == 0:
        return
    sel = select_locator.first
    for mode in ["label", "value"]:
        try:
            sel.select_option(**{mode: "FATHER"})
            return
        except Exception:
            pass
    try:
        options = sel.locator("option")
        for i in range(options.count()):
            opt_text = (options.nth(i).inner_text() or "").strip().upper()
            opt_val = (options.nth(i).get_attribute("value") or "").strip().upper()
            if opt_text == "FATHER" or opt_val == "FATHER":
                sel.select_option(index=i)
                return
    except Exception:
        pass


def copy_address_to_nok(page, addr1, addr2, addr3):
    lines = [addr1, addr2, addr3]
    try:
        nok_heading = page.get_by_text("Next of Kin Details", exact=False).first
        if nok_heading.count() > 0:
            nok_box = nok_heading.locator(
                "xpath=ancestor::div[contains(@class,'panel') or contains(@class,'card') or contains(@class,'box') or contains(@class,'well')][1]"
            )
            if nok_box.count() > 0:
                nok_text_inputs = nok_box.locator("input[type='text']:visible")
                total = nok_text_inputs.count()
                if total >= 3:
                    for i in range(3):
                        fill_text(nok_text_inputs.nth(total - 3 + i), lines[i])
                    return
    except Exception:
        pass

    try:
        visible_texts = page.locator("input[type='text']:visible")
        if visible_texts.count() >= 3:
            for i in range(3):
                fill_text(visible_texts.nth(visible_texts.count() - 3 + i), lines[i])
    except Exception:
        pass


def has_registration_error(page):
    try:
        body_text = (page.locator("body").inner_text() or "").lower()
        alerts = page.locator(
            ".alert, .alert-danger, .text-danger, .error, .help-block, [class*='error' i], [class*='invalid' i]"
        )
        for i in range(alerts.count()):
            txt = (alerts.nth(i).inner_text() or "").strip()
            if txt and len(txt) > 2:
                return True, txt
        for key in ["19 months", "invalid", "already exist", "already registered", "expired", "must be"]:
            if key in body_text:
                return True, key
    except Exception:
        pass
    return False, ""


with sync_playwright() as p:
    browser = p.chromium.connect_over_cdp("http://localhost:9222")
    context = browser.contexts[0]
    page = context.pages[0]

    for idx, row in df.iterrows():
        passport = str(row.get("Passport No", "")).strip()
        reg_status = str(row.get("Reg Status", "")).strip()

        if reg_status.startswith("REGISTERED") or reg_status.startswith("FAILED") or reg_status.startswith("SKIPPED"):
            continue

        missing_fields = get_missing_required_fields(row)
        if missing_fields:
            label_id = passport if passport else f"Row {idx + 1}"
            missing_str = ", ".join(missing_fields)
            print(f"[{idx + 1}] ({label_id}) Registration stopped for this record. Missing required data: {missing_str}")
            df.at[idx, "Reg Status"] = f"SKIPPED: Missing {missing_str}"
            df.to_excel(EXCEL_FILE, index=False)
            continue

        print(f"[{idx + 1}] রেজিস্ট্রেশন শুরু: {passport} ...")

        try:
            father_name = str(row.get("Father's Name", "")).strip()
            contact_no = str(row.get("Contact Number", "")).strip()
            addr1 = str(row.get("Address 1", "")).strip()
            addr2 = str(row.get("Address 2", "")).strip()
            addr3 = str(row.get("Address 3", "")).strip()

            # ১. Worker Details (Document Country Issue ও ZIP Code ছোঁয়া হবে না)
            fill_text(page.locator("input[name*='name' i], input[id*='name' i]").first, row.get("Name", ""))

            gender = str(row.get("Gender", "")).strip().lower()
            if gender in ["male", "female"]:
                try:
                    page.get_by_label(gender.capitalize(), exact=True).check(force=True, timeout=5000)
                except Exception:
                    pass

            date_inputs = page.locator("input[placeholder='dd/MM/yyyy']")
            if date_inputs.count() >= 3:
                fill_date(date_inputs.nth(0), row.get("Date of Birth", ""))
                fill_date(date_inputs.nth(1), row.get("Passport Issue Date", ""))
                fill_date(date_inputs.nth(2), row.get("Passport Expiry Date", ""))

            contact_inputs = page.locator("input[placeholder*='60122' i], input[name*='contact' i]")
            if contact_inputs.count() >= 1:
                fill_text(contact_inputs.nth(0), contact_no)

            reenter_input = page.locator("input[placeholder='RE-ENTER PASSPORT NO.']")
            if reenter_input.count() > 0:
                passport_main_input = reenter_input.locator("..").locator("..").locator("input").nth(0)
                fill_text(passport_main_input, passport)
                fill_text(reenter_input, passport)

            fill_text(page.locator("input[name*='father' i], input[id*='father' i]").first, father_name)

            addr_inputs = page.locator("input[name*='address' i], input[id*='address' i]")
            if addr_inputs.count() >= 3:
                fill_text(addr_inputs.nth(0), addr1)
                fill_text(addr_inputs.nth(1), addr2)
                fill_text(addr_inputs.nth(2), addr3)

            # ২. Next of Kin Details (Excel ছাড়াই ওপরের ডেটা ও FATHER সিলেক্ট)
            nok_name_input = page.locator("input[name*='kin' i][name*='name' i], input[id*='kin' i][id*='name' i]")
            if nok_name_input.count() > 0:
                fill_text(nok_name_input, father_name)
            else:
                try:
                    nok_heading = page.get_by_text("Next of Kin Details", exact=False).first
                    if nok_heading.count() > 0:
                        fill_text(
                            nok_heading.locator("..").locator("..").locator("input[type='text']").nth(0),
                            father_name,
                        )
                except Exception:
                    pass

            select_inputs = page.locator("select")
            if select_inputs.count() >= 1:
                rel_select = select_inputs.nth(1) if select_inputs.count() >= 2 else select_inputs.nth(0)
                select_relationship_father(rel_select)

            if contact_inputs.count() >= 2:
                fill_text(contact_inputs.nth(1), contact_no)

            copy_address_to_nok(page, addr1, addr2, addr3)

            # ৩. সাবমিট ও এরর হ্যান্ডলিং
            if AUTO_SUBMIT:
                page.get_by_role("button", name="Create & Next").click(timeout=10000)
                page.wait_for_timeout(1800)

                err_found, err_msg = has_registration_error(page)
                if err_found:
                    print(f" -> রেজিস্ট্রেশন হয়নি ({passport}): {err_msg} — পরেরটিতে যাচ্ছে।")
                    df.at[idx, "Reg Status"] = f"FAILED: {err_msg[:40]}"
                    df.to_excel(EXCEL_FILE, index=False)
                    reset_btn = page.get_by_role("button", name="Reset")
                    if reset_btn.count() > 0:
                        reset_btn.first.click(force=True, timeout=5000)
                        page.wait_for_timeout(800)
                    continue

                df.at[idx, "Reg Status"] = "REGISTERED"
                df.to_excel(EXCEL_FILE, index=False)
                print(f" -> সম্পন্ন হয়েছে: {passport}")
            else:
                print(" -> ফর্ম পূরণ হয়েছে (AUTO_SUBMIT=False থাকায় সাবমিট করা হয়নি)।")
                break

        except Exception as e:
            print(f" -> এরর ({passport}): {e} — পরেরটিতে যাচ্ছে।")
            df.at[idx, "Reg Status"] = "FAILED"
            df.to_excel(EXCEL_FILE, index=False)
            try:
                reset_btn = page.get_by_role("button", name="Reset")
                if reset_btn.count() > 0:
                    reset_btn.first.click(force=True, timeout=5000)
                    page.wait_for_timeout(800)
            except Exception:
                pass

print("রেজিস্ট্রেশন স্ক্রিপ্ট শেষ!")