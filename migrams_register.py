import re
import pandas as pd
from playwright.sync_api import sync_playwright

EXCEL_FILE = "passports.xlsx"
AUTO_SUBMIT = True  # প্রয়োজনে যাচাইয়ের সময় False করে দেখতে পারেন
RETRY_FAILED = True  # True থাকলে FAILED থাকা রো-গুলোও আবার চেষ্টা করবে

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


def save_excel_safe(dataframe):
    try:
        dataframe.to_excel(EXCEL_FILE, index=False)
    except PermissionError:
        print(" -> WARNING: 'passports.xlsx' Excel-এ খোলা আছে! ফাইলটি বন্ধ করুন, কাজ চলতে থাকবে...")
        dataframe.to_excel("passports_backup.xlsx", index=False)


def normalize_dd_mm_yyyy(date_val):
    s = str(date_val).strip()
    if not s or s.lower() == "nan":
        return ""
    m_iso = re.match(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:\s.*)?$", s)
    if m_iso:
        yyyy, mm, dd = m_iso.groups()
        return f"{int(dd):02d}/{int(mm):02d}/{yyyy}"

    parts = re.findall(r"\d+", s)
    if len(parts) == 3:
        p0, p1, p2 = parts
        if len(p0) == 4:
            return f"{int(p2):02d}/{int(p1):02d}/{p0}"
        yyyy = p2 if len(p2) == 4 else (f"20{p2}" if int(p2) <= 50 else f"19{p2}")
        return f"{int(p0):02d}/{int(p1):02d}/{yyyy}"
    return s


def normalize_phone_number(phone_val):
    digits = re.sub(r"\D", "", str(phone_val or "").strip())
    if not digits:
        return ""
    if len(digits) == 10 and not digits.startswith("0"):
        return "0" + digits
    return digits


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
            box.scroll_into_view_if_needed(timeout=5000)
            box.click(force=True, timeout=5000)
            box.press("Control+a")
            box.press("Backspace")
            box.fill(val)
    except Exception:
        pass


def fill_date_box(box, raw_date):
    formatted = normalize_dd_mm_yyyy(raw_date)
    if not formatted:
        return
    try:
        box.scroll_into_view_if_needed(timeout=5000)
        box.click(force=True, timeout=5000)
        box.press("Control+a")
        box.press("Backspace")
        box.type(formatted, delay=40)
        box.press("Tab")
    except Exception:
        pass


def fill_passport_twice(page, passport_no):
    p_val = str(passport_no).strip()
    if not p_val:
        return

    reenter = page.locator(
        "input[placeholder*='RE-ENTER' i], input[placeholder*='CONFIRM' i], input[name*='reenter' i], input[name*='confirm' i], input[id*='reenter' i], input[id*='confirm' i]"
    )
    passport_inputs = page.locator(
        "input[name*='passport' i], input[id*='passport' i], input[placeholder*='Passport' i]"
    )

    first_filled = False
    for i in range(passport_inputs.count()):
        cand = passport_inputs.nth(i)
        ph = (cand.get_attribute("placeholder") or "").lower()
        nm = (cand.get_attribute("name") or "").lower()
        iid = (cand.get_attribute("id") or "").lower()
        if (
            "re-enter" not in ph
            and "reenter" not in nm
            and "reenter" not in iid
            and "confirm" not in ph
            and "confirm" not in nm
        ):
            if cand.is_visible():
                fill_text(cand, p_val)
                first_filled = True
                break

    if not first_filled and reenter.count() > 0:
        all_texts = page.locator("input[type='text']:visible")
        for idx_t in range(all_texts.count()):
            ph_t = (all_texts.nth(idx_t).get_attribute("placeholder") or "").lower()
            if ("re-enter" in ph_t or "confirm" in ph_t) and idx_t > 0:
                fill_text(all_texts.nth(idx_t - 1), p_val)
                break

    if reenter.count() > 0:
        fill_text(reenter.first, p_val)
    else:
        for i in range(passport_inputs.count()):
            cand = passport_inputs.nth(i)
            ph = (cand.get_attribute("placeholder") or "").lower()
            nm = (cand.get_attribute("name") or "").lower()
            iid = (cand.get_attribute("id") or "").lower()
            if ("re-enter" in ph or "reenter" in nm or "reenter" in iid or "confirm" in ph) and cand.is_visible():
                fill_text(cand, p_val)
                break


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


def auto_close_all_modals(page):
    closed_any = False
    try:
        page.wait_for_timeout(500)
        try:
            page.keyboard.press("Escape")
            page.wait_for_timeout(200)
        except Exception:
            pass

        close_candidates = [
            page.locator("button:visible, span:visible, a:visible, i:visible").filter(
                has_text=re.compile(r"^\s*(×|x|close|ok)\s*$", re.I)
            ),
            page.locator(
                ".modal:visible .close, .modal:visible [data-dismiss='modal'], .modal:visible [data-bs-dismiss='modal']"
            ),
            page.locator("[role='dialog']:visible button, [class*='modal' i]:visible button, [class*='popup' i]:visible button"),
            page.locator(".swal2-container:visible button"),
        ]

        for loc in close_candidates:
            count = loc.count()
            for i in range(count):
                el = loc.nth(i)
                try:
                    if el.is_visible():
                        el.click(force=True, timeout=2000)
                        closed_any = True
                        page.wait_for_timeout(300)
                except Exception:
                    pass

        page.evaluate(
            """() => {
                document.querySelectorAll('.modal.in, .modal.show, [role="dialog"]').forEach(m => {
                    const btn = m.querySelector('.close, [data-dismiss="modal"], [data-bs-dismiss="modal"], button');
                    if (btn) btn.click();
                    m.style.display = 'none';
                    m.classList.remove('in', 'show');
                });
                document.querySelectorAll('.modal-backdrop').forEach(b => b.remove());
                document.body.classList.remove('modal-open');
                document.body.style.overflow = 'auto';
            }"""
        )
    except Exception:
        pass
    return closed_any


def evaluate_submit_result(page, passport_no):
    """
    শুধুমাত্র সত্যিকারের সাকসেস হলেই 'DONE' দেয়; কোনো এরর/ভ্যালিডেশন থাকলে বা
    সাকসেসের স্পষ্ট প্রমাণ না পেলে 'FAILED' দেয়।
    """
    try:
        page.wait_for_timeout(900)

        # ১. দৃশ্যমান সব এরর/ভ্যালিডেশন মেসেজ চেক করা
        modal_texts = []
        modals = page.locator(".modal:visible, [role='dialog']:visible, .swal2-popup:visible, [class*='toast' i]:visible")
        for i in range(modals.count()):
            t = (modals.nth(i).inner_text() or "").strip()
            if t:
                modal_texts.append(t)
        combined_modal = " ".join(modal_texts).lower()

        if "already exists" in combined_modal or "already exist" in combined_modal:
            auto_close_all_modals(page)
            return False, "FAILED: Passport already exists"

        if "already registered" in combined_modal:
            auto_close_all_modals(page)
            return False, "FAILED: Already registered"

        # পেজে থাকা লাল/ভ্যালিডেশন টেক্সট (যেমন: "Worker cannot apply less than 3 months from Date of Birth")
        red_or_err = page.locator(
            ".alert-danger:visible, .text-danger:visible, .help-block:visible, .error:visible, .invalid-feedback:visible, [style*='color: red' i], [style*='color:#' i]"
        )
        for i in range(red_or_err.count()):
            err_txt = (red_or_err.nth(i).inner_text() or "").strip()
            if err_txt and len(err_txt) > 3:
                low = err_txt.lower()
                if "passport validity must be at least 19 months" in low and len(err_txt) < 95:
                    continue
                if "cannot apply" in low or "invalid" in low or "required" in low or "already" in low or "expired" in low or "error" in low:
                    auto_close_all_modals(page)
                    return False, f"FAILED: {err_txt.replace(chr(10), ' ')[:45]}"

        # ২. স্পষ্ট সাকসেস মেসেজ বা সাকসেস মোডাল আছে কি না দেখা
        has_success_modal = any(
            k in combined_modal for k in ["success", "successfully", "created", "registered", "saved"]
        )
        auto_close_all_modals(page)

        # সাকসেস মোডাল থাকলে বা পাসপোর্ট বক্স খালি হয়ে পরবর্তী ফর্মে গেলে সফল
        passport_box = page.locator("input[name*='passport' i], input[id*='passport' i]").first
        current_passport_val = ""
        try:
            if passport_box.count() > 0 and passport_box.is_visible():
                current_passport_val = (passport_box.input_value() or "").strip()
        except Exception:
            pass

        if has_success_modal or current_passport_val != str(passport_no).strip():
            return True, "DONE"

        # সাকসেসের কোনো স্পষ্ট প্রমাণ না পেলে ভুলেও DONE দেওয়া হবে না
        return False, "FAILED: Not submitted / validation error"

    except Exception as e:
        auto_close_all_modals(page)
        return False, f"FAILED: {str(e)[:40]}"


def should_skip_row(reg_status):
    st = str(reg_status).strip().upper()
    if not st or st == "NAN":
        return False
    if st in ["DONE", "REGISTERED"] or st.startswith("DONE") or st.startswith("REGISTERED"):
        return True
    if st.startswith("SKIPPED"):
        return True
    if st.startswith("FAILED"):
        return not RETRY_FAILED
    return False


with sync_playwright() as p:
    browser = p.chromium.connect_over_cdp("http://localhost:9222")
    context = browser.contexts[0]
    page = context.pages[0]

    for idx, row in df.iterrows():
        passport = str(row.get("Passport No", "")).strip()
        reg_status = str(row.get("Reg Status", "")).strip()

        if should_skip_row(reg_status):
            if passport:
                print(f"[{idx + 1}] ({passport}) Already {reg_status} — skipping.")
            continue

        missing_fields = get_missing_required_fields(row)
        if missing_fields:
            label_id = passport if passport else f"Row {idx + 1}"
            missing_str = ", ".join(missing_fields)
            print(f"[{idx + 1}] ({label_id}) Registration stopped for this record. Missing required data: {missing_str}")
            df.at[idx, "Reg Status"] = f"SKIPPED: Missing {missing_str}"
            save_excel_safe(df)
            continue

        print(f"[{idx + 1}] রেজিস্ট্রেশন শুরু: {passport} ...")

        try:
            auto_close_all_modals(page)

            father_name = str(row.get("Father's Name", "")).strip()
            contact_no = normalize_phone_number(row.get("Contact Number", ""))
            addr1 = str(row.get("Address 1", "")).strip()
            addr2 = str(row.get("Address 2", "")).strip()
            addr3 = str(row.get("Address 3", "")).strip()

            # ১. Worker Details
            fill_text(page.locator("input[name*='name' i], input[id*='name' i]").first, row.get("Name", ""))

            gender = str(row.get("Gender", "")).strip().lower()
            if gender in ["male", "female"]:
                try:
                    page.get_by_label(gender.capitalize(), exact=True).check(force=True, timeout=5000)
                except Exception:
                    pass

            date_inputs = page.locator("input[placeholder='dd/MM/yyyy']:visible")
            if date_inputs.count() >= 3:
                fill_date_box(date_inputs.nth(0), row.get("Date of Birth", ""))
                fill_date_box(date_inputs.nth(1), row.get("Passport Issue Date", ""))
                fill_date_box(date_inputs.nth(2), row.get("Passport Expiry Date", ""))

            contact_inputs = page.locator("input[placeholder*='60122' i], input[name*='contact' i]")
            if contact_inputs.count() >= 1:
                fill_text(contact_inputs.nth(0), contact_no)

            fill_passport_twice(page, passport)

            fill_text(page.locator("input[name*='father' i], input[id*='father' i]").first, father_name)

            addr_inputs = page.locator("input[name*='address' i], input[id*='address' i]")
            if addr_inputs.count() >= 3:
                fill_text(addr_inputs.nth(0), addr1)
                fill_text(addr_inputs.nth(1), addr2)
                fill_text(addr_inputs.nth(2), addr3)

            # ২. Next of Kin Details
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

            # ৩. সাবমিট, অটো-ক্লোজ ও স্ট্যাটাস আপডেট
            if AUTO_SUBMIT:
                page.get_by_role("button", name="Create & Next").click(timeout=10000)
                is_ok, final_status = evaluate_submit_result(page, passport)

                df.at[idx, "Reg Status"] = final_status
                save_excel_safe(df)

                if is_ok:
                    print(f" -> সম্পন্ন হয়েছে (DONE): {passport}")
                else:
                    print(f" -> রেজিস্ট্রেশন হয়নি ({passport}): {final_status} — পরেরটিতে যাচ্ছে।")
                    reset_btn = page.get_by_role("button", name="Reset")
                    if reset_btn.count() > 0:
                        reset_btn.first.click(force=True, timeout=5000)
                        page.wait_for_timeout(800)
            else:
                print(" -> ফর্ম পূরণ হয়েছে (AUTO_SUBMIT=False থাকায় সাবমিট করা হয়নি)।")
                break

        except Exception as e:
            print(f" -> এরর ({passport}): {e} — পরেরটিতে যাচ্ছে।")
            df.at[idx, "Reg Status"] = "FAILED"
            save_excel_safe(df)
            try:
                auto_close_all_modals(page)
                reset_btn = page.get_by_role("button", name="Reset")
                if reset_btn.count() > 0:
                    reset_btn.first.click(force=True, timeout=5000)
                    page.wait_for_timeout(800)
            except Exception:
                pass

print("রেজিস্ট্রেশন স্ক্রিপ্ট শেষ!")