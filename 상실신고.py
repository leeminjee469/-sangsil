import os
import re
import time
import glob
import shutil
from pathlib import Path

import gspread
from oauth2client.service_account import ServiceAccountCredentials

from selenium import webdriver
from selenium.common.exceptions import (
    NoSuchElementException,
    TimeoutException,
    UnexpectedAlertPresentException,
    ElementClickInterceptedException,
    ElementNotInteractableException,
)
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
from gspread.exceptions import APIError


# =========================
# 사용자 설정
# =========================
WORKSHEET_NAME = "상실"
SPREADSHEET_ID = "1RvGD_h9una1fjrHuOLSm1TrEBRdJEm8gk10Q85TsxF4"

BASE_DIR = Path(__file__).resolve().parent
JSON_FILE_NAME = str(BASE_DIR / "apps-script-pdf-export-dfbd5e7683fd.json")

DOWNLOAD_DIR = str(Path.home() / "Downloads")
SITE_URL = "https://total.comwel.or.kr/"
READY_KEYWORD = "이직확인"

DATA_START_ROW = 4
OVERLAY_IDS = ["___processbar2", "processMsgLayer"]


# =========================
# 페이지 요소 ID
# =========================
# 사업장
ID_BIZ_NO = "mf_wfm_content_maeGwanriNo"
ID_BIZ_SEARCH_BTN = "mf_wfm_content_btnGybSaeopjangSearch"
ID_POP_SEARCH = "mf_wfm_content_WZ0101_P06_wframe_btnSearch"
ID_POP_SELECT = "mf_wfm_content_WZ0101_P06_wframe_grdSamuSaeopjangInfo_button_0_0"

# 근로자 검증
ID_RRNO = "mf_wfm_content_maeRgno"
ID_RRNO_VERIFY = "mf_wfm_content_btnGeunrojaSearch"
ID_NAME = "mf_wfm_content_edtNm"

# 근로자조회 팝업
ID_MULTI_POPUP = "mf_wfm_content_WP0401_P01"
ID_MULTI_POPUP_CLOSE = "mf_wfm_content_WP0401_P01_close"

# 입력 필드
ID_LOSS_DATE = "mf_wfm_content_carGybSangsilDt_input"
ID_GYB_CURR_PAY = "mf_wfm_content_edtGybDyBosuChongak"
ID_GYB_PREV_PAY = "mf_wfm_content_edtGybJyBosuChongak"

ID_REASON_MAIN = "mf_wfm_content_comGybSangsilSayuFgCd_input_0"
ID_REASON_DETAIL = "mf_wfm_content_comGybSangsilSayuFgDetail_input_0"

ID_NPS_CODE = "mf_wfm_content_comNpsSangsilBuhoCd_input_0"
ID_NHIS_CODE = "mf_wfm_content_comNhicSangsilBuhoCd_input_0"

ID_NHIS_CURR_PAY = "mf_wfm_content_edtNhicDyBosuChongak"
ID_NHIS_CURR_MONTH = "mf_wfm_content_edtNhicDySanjengMmCnt"
ID_NHIS_PREV_PAY = "mf_wfm_content_edtNhicBef1BosuChongak"
ID_NHIS_PREV_MONTH = "mf_wfm_content_edtNhicBef1SanjengMmCnt"

# 출력
ID_PRINT_FORM = "mf_wfm_content_grdMokrok_button_0_3"
ID_BACK_TO_LOSS_PAGE = "mf_gen_firstGenerator_side_3_gen_SecondGenerator_side_1_subtitle"
PDF_BUTTON_ID = "report_menu_pdf_download_button"


# =========================
# 시트 컬럼
# =========================
COL_BIZ_NO = "C"
COL_NAME = "D"
COL_RRNO = "E"
COL_MAIN_REASON = "H"
COL_DETAIL_REASON = "I"
COL_CURR_PAY = "J"
COL_PREV_PAY = "K"
COL_LOSS_DATE = "L"
COL_CURR_MONTH = "M"
COL_PREV_MONTH = "N"
COL_ERROR = "P"
COL_REPORT_NAME = "Q"


# =========================
# 셀레니움 기본
# =========================
options = webdriver.ChromeOptions()
prefs = {
    "download.default_directory": DOWNLOAD_DIR,
    "download.prompt_for_download": False,
    "download.directory_upgrade": True,
}
options.add_experimental_option("prefs", prefs)
options.add_argument("--disable-popup-blocking")
options.add_argument("--disable-notifications")
options.add_argument("--start-maximized")

driver = webdriver.Chrome(options=options)
driver.set_page_load_timeout(60)
wait = WebDriverWait(driver, 20)


# =========================
# 유틸
# =========================
def clean_text(x):
    if x is None:
        return ""
    s = str(x).strip()
    return "" if s.lower() == "none" else s


def normalize_name(x):
    return re.sub(r"\s+", "", clean_text(x))


def only_digits(x):
    return re.sub(r"[^0-9]", "", clean_text(x))


def is_real_name_text(x):
    s = clean_text(x)
    if not s:
        return False

    blocked = [
        "근로자 성명 필수",
        "성명 필수",
        "성명",
        "이름",
    ]
    return s not in blocked


def get_gsheet():
    scope = [
        "https://spreadsheets.google.com/feeds",
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = ServiceAccountCredentials.from_json_keyfile_name(JSON_FILE_NAME, scope)
    client = gspread.authorize(creds)
    sh = client.open_by_key(SPREADSHEET_ID)
    ws = sh.worksheet(WORKSHEET_NAME)
    return ws


def col_letter_to_index(col_letter):
    col_letter = col_letter.upper()
    result = 0
    for ch in col_letter:
        result = result * 26 + (ord(ch) - ord("A") + 1)
    return result - 1


def write_error(ws, row_idx, msg, retries=5):
    cell = f"{COL_ERROR}{row_idx}"
    value = clean_text(msg)

    for attempt in range(retries):
        try:
            ws.update_acell(cell, value)
            time.sleep(0.3)
            return
        except APIError as e:
            if "429" in str(e):
                wait_sec = 2 + attempt * 2
                print(f"구글시트 쓰기 제한, {wait_sec}초 대기 후 재시도...")
                time.sleep(wait_sec)
            else:
                raise


def wait_overlay_gone(timeout=20):
    end_time = time.time() + timeout
    while time.time() < end_time:
        all_gone = True
        for oid in OVERLAY_IDS:
            try:
                el = driver.find_element(By.ID, oid)
                if el.is_displayed():
                    all_gone = False
                    break
            except NoSuchElementException:
                pass
        if all_gone:
            return True
        time.sleep(0.25)
    return False


def wait_page_ready(keyword=READY_KEYWORD, timeout=30):
    end_time = time.time() + timeout
    while time.time() < end_time:
        wait_overlay_gone(3)
        if keyword in driver.page_source:
            return True
        time.sleep(0.5)
    return False


def click_safe(by, value, timeout=15):
    wait_overlay_gone()
    elem = WebDriverWait(driver, timeout).until(EC.element_to_be_clickable((by, value)))
    driver.execute_script("arguments[0].click();", elem)
    time.sleep(1.0)
    return elem


def real_click(elem):
    try:
        elem.click()
        return True
    except Exception:
        pass

    try:
        ActionChains(driver).move_to_element(elem).pause(0.2).click().perform()
        return True
    except Exception:
        pass

    try:
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", elem)
        time.sleep(0.2)
        elem.click()
        return True
    except Exception:
        pass

    driver.execute_script("arguments[0].click();", elem)
    return True


def type_safe(by, value, text, timeout=15, clear=True):
    wait_overlay_gone()
    elem = WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((by, value))
    )

    if clear:
        try:
            elem.clear()
        except Exception:
            pass
        try:
            driver.execute_script("arguments[0].value='';", elem)
        except Exception:
            pass

    elem.send_keys(str(text))
    time.sleep(1.0)
    return elem


def clear_and_type_like_user(elem, text):
    try:
        elem.click()
        time.sleep(0.2)
    except Exception:
        pass

    try:
        elem.send_keys(Keys.CONTROL, "a")
        time.sleep(0.1)
        elem.send_keys(Keys.DELETE)
        time.sleep(0.1)
    except Exception:
        try:
            elem.clear()
        except Exception:
            pass
        try:
            driver.execute_script("arguments[0].value='';", elem)
        except Exception:
            pass

    elem.send_keys(str(text))
    time.sleep(0.4)


def select_by_visible_text(select_id, text):
    wait_overlay_gone()
    sel = Select(driver.find_element(By.ID, select_id))
    sel.select_by_visible_text(text)
    time.sleep(1.0)
    wait_overlay_gone()


def wait_business_selected(biz_no, timeout=10):
    biz_no_digits = only_digits(biz_no)
    end_time = time.time() + timeout

    while time.time() < end_time:
        wait_overlay_gone(2)

        try:
            biz_elem = driver.find_element(By.ID, ID_BIZ_NO)
            biz_val = only_digits(biz_elem.get_attribute("value"))
        except Exception:
            biz_val = ""

        try:
            rrno_elem = driver.find_element(By.ID, ID_RRNO)
            rrno_enabled = rrno_elem.is_enabled()
        except Exception:
            rrno_enabled = False

        if biz_val == biz_no_digits and rrno_enabled:
            return True

        time.sleep(0.3)

    return False


def wait_input_value(input_id, expected_digits=None, timeout=5):
    end_time = time.time() + timeout
    while time.time() < end_time:
        try:
            elem = driver.find_element(By.ID, input_id)
            value = clean_text(elem.get_attribute("value"))
            if expected_digits is None:
                if value:
                    return True
            else:
                if only_digits(value) == only_digits(expected_digits):
                    return True
        except Exception:
            pass
        time.sleep(0.2)
    return False


# =========================
# 버튼 찾기 (uuid 변경 대응)
# =========================
def click_action_button(button_text, timeout=10):
    wait_overlay_gone()

    xpaths = [
        f"//input[@value='{button_text}' and @title='{button_text}']",
        f"//input[@value='{button_text}']",
        f"//input[@title='{button_text}']",
        f"//button[normalize-space()='{button_text}']",
        f"//*[@title='{button_text}' and (self::input or self::button or self::a)]",
    ]

    last_err = None
    for xp in xpaths:
        try:
            elem = WebDriverWait(driver, timeout).until(
                EC.element_to_be_clickable((By.XPATH, xp))
            )
            real_click(elem)
            time.sleep(1.0)
            return True
        except Exception as e:
            last_err = e

    raise Exception(f"'{button_text}' 버튼을 찾지 못했습니다. last_err={last_err}")


def click_add_target():
    return click_action_button("대상자추가", timeout=10)


def click_verify_report():
    return click_action_button("신고자료 검증", timeout=10)


def click_reset_button():
    return click_action_button("초기화", timeout=10)


def click_receive_and_handle_alert():
    click_action_button("접수", timeout=10)

    msg = handle_js_alert_if_any(timeout=5)
    if msg:
        print(f"[접수] JS alert: {msg}")
        return msg

    msg = handle_any_popup(auto_accept=True, timeout=3)
    if msg:
        print(f"[접수] popup: {msg}")
        return msg

    msg = handle_js_alert_if_any(timeout=3)
    if msg:
        print(f"[접수] delayed JS alert: {msg}")
        return msg

    wait_overlay_gone()
    return ""


def wait_pdf_button_and_click(timeout=30):
    end_time = time.time() + timeout
    last_err = None

    while time.time() < end_time:
        try:
            elems = driver.find_elements(By.ID, PDF_BUTTON_ID)
            for e in elems:
                if e.is_displayed() and e.is_enabled():
                    real_click(e)
                    time.sleep(1.0)
                    return True
        except Exception as e:
            last_err = e

        try:
            xpaths = [
                "//button[@id='report_menu_pdf_download_button']",
                "//button[@title='PDF 저장']",
                "//*[contains(@class,'report_menu_pdf_download_button')]",
            ]
            for xp in xpaths:
                elems = driver.find_elements(By.XPATH, xp)
                for e in elems:
                    if e.is_displayed() and e.is_enabled():
                        real_click(e)
                        time.sleep(1.0)
                        return True
        except Exception as e:
            last_err = e

        try:
            driver.switch_to.default_content()
            iframes = driver.find_elements(By.TAG_NAME, "iframe")
            for frame in iframes:
                try:
                    driver.switch_to.default_content()
                    driver.switch_to.frame(frame)

                    elems = driver.find_elements(By.ID, PDF_BUTTON_ID)
                    for e in elems:
                        if e.is_displayed() and e.is_enabled():
                            real_click(e)
                            time.sleep(1.0)
                            driver.switch_to.default_content()
                            return True

                    xpaths = [
                        "//button[@title='PDF 저장']",
                        "//*[contains(@class,'report_menu_pdf_download_button')]",
                    ]
                    for xp in xpaths:
                        elems = driver.find_elements(By.XPATH, xp)
                        for e in elems:
                            if e.is_displayed() and e.is_enabled():
                                real_click(e)
                                time.sleep(1.0)
                                driver.switch_to.default_content()
                                return True
                except Exception:
                    pass
        except Exception as e:
            last_err = e
        finally:
            try:
                driver.switch_to.default_content()
            except Exception:
                pass

        time.sleep(0.5)

    raise Exception(f"PDF 저장 버튼을 찾지 못했습니다. last_err={last_err}")


# =========================
# 팝업 공통 처리
# =========================
def handle_js_alert_if_any(timeout=2):
    end_time = time.time() + timeout
    while time.time() < end_time:
        try:
            alert = driver.switch_to.alert
            msg = alert.text.strip()
            alert.accept()
            time.sleep(0.3)
            return msg
        except Exception:
            time.sleep(0.15)
    return ""


def find_popup_message():
    candidates = [
        "//*[starts-with(@id,'mf_wfm_content_alert') and contains(@id,'_wframe')]//*[self::div or self::td or self::span or self::p]",
        "//*[starts-with(@id,'mf_wfm_content_confirm') and contains(@id,'_wframe')]//*[self::div or self::td or self::span or self::p]",
        "//body//*[contains(text(),'검증을 완료했습니다')]",
        "//body//*[contains(text(),'신고자료 검증이 완료되었습니다')]",
        "//body//*[contains(text(),'취득 정보가 존재하지 않거나 이미 자격상실된 근로자입니다')]",
    ]

    found = []
    for xp in candidates:
        try:
            elems = driver.find_elements(By.XPATH, xp)
            for e in elems:
                t = e.text.strip()
                if t and len(t) >= 2:
                    found.append(t)
        except Exception:
            pass

    uniq = []
    for t in found:
        if t not in uniq:
            uniq.append(t)

    if not uniq:
        return ""

    priority_keywords = [
        "취득 정보가 존재하지 않거나 이미 자격상실된 근로자입니다",
        "신고자료 검증이 완료되었습니다",
        "검증을 완료했습니다",
        "다수",
        "선택",
        "오류",
        "완료",
    ]

    for kw in priority_keywords:
        for txt in uniq:
            if kw in txt:
                return txt

    return uniq[0]


def click_popup_confirm(timeout=5):
    xpaths = [
        "//input[starts-with(@id,'mf_wfm_content_alert') and contains(@id,'_wframe_btn_confirm')]",
        "//input[starts-with(@id,'mf_wfm_content_confirm') and contains(@id,'_wframe_btn_confirm')]",
    ]

    end_time = time.time() + timeout
    while time.time() < end_time:
        for xp in xpaths:
            try:
                elems = driver.find_elements(By.XPATH, xp)
                for e in elems:
                    if e.is_displayed() and e.is_enabled():
                        real_click(e)
                        time.sleep(0.5)
                        wait_overlay_gone()
                        return True
            except Exception:
                pass
        time.sleep(0.2)
    return False


def handle_any_popup(auto_accept=True, timeout=5):
    wait_overlay_gone()

    js_msg = handle_js_alert_if_any(timeout=1.0)
    if js_msg:
        return js_msg

    end_time = time.time() + timeout
    while time.time() < end_time:
        msg = find_popup_message()
        if msg:
            if auto_accept:
                clicked = click_popup_confirm(timeout=2)
                if not clicked:
                    print("[팝업] confirm 버튼을 못 찾아서 아무 것도 누르지 않음")
            return msg
        time.sleep(0.2)

    return ""


def close_multi_popup():
    try:
        close_btn = driver.find_element(By.ID, ID_MULTI_POPUP_CLOSE)
        real_click(close_btn)
        time.sleep(0.5)
        wait_overlay_gone()
    except Exception:
        pass


# =========================
# 성명 확인 관련
# =========================
def get_auto_filled_name():
    try:
        elem = driver.find_element(By.ID, ID_NAME)

        value_val = clean_text(elem.get_attribute("value"))
        if is_real_name_text(value_val):
            return value_val

        js_val = clean_text(driver.execute_script("""
            var el = document.getElementById(arguments[0]);
            if (!el) return '';
            return (el.value || '').trim();
        """, ID_NAME))
        if is_real_name_text(js_val):
            return js_val

        return ""
    except Exception:
        return ""


def wait_name_filled(timeout=5):
    end_time = time.time() + timeout
    while time.time() < end_time:
        wait_overlay_gone(2)
        name_val = get_auto_filled_name()
        if is_real_name_text(name_val):
            return clean_text(name_val)
        time.sleep(0.2)
    return ""


def debug_name_field():
    try:
        elem = driver.find_element(By.ID, ID_NAME)
        print("[성명디버그] value =", repr(elem.get_attribute("value")))
        print("[성명디버그] title =", repr(elem.get_attribute("title")))
        print("[성명디버그] placeholder =", repr(elem.get_attribute("placeholder")))
        print("[성명디버그] text =", repr(elem.text))
        js_dump = driver.execute_script("""
            var el = document.getElementById(arguments[0]);
            if (!el) return {};
            return {
                value: el.value || '',
                title: el.getAttribute('title') || '',
                placeholder: el.getAttribute('placeholder') || '',
                textContent: el.textContent || '',
                innerText: el.innerText || '',
                outerHTML: el.outerHTML || ''
            };
        """, ID_NAME)
        print("[성명디버그] js =", js_dump)
    except Exception as e:
        print("[성명디버그] 실패:", e)


def validate_screen_name_or_raise(sheet_name):
    screen_name = wait_name_filled(timeout=3)

    if not is_real_name_text(screen_name):
        raise Exception("주민등록번호 검증 후 성명 미표기")

    if normalize_name(screen_name) != normalize_name(sheet_name):
        raise Exception(f"취득되어있는 성명과 상이 (화면:'{screen_name}' / 시트:'{sheet_name}')")

    return screen_name


# =========================
# 다건 팝업 처리
# =========================
def handle_multi_worker_popup():
    try:
        popup = driver.find_element(By.ID, ID_MULTI_POPUP)
        if not popup.is_displayed():
            return ("not_found", "")
    except Exception:
        return ("not_found", "")

    time.sleep(0.5)
    wait_overlay_gone()

    employed_rows = []

    for i in range(20):
        try:
            driver.find_element(By.ID, f"mf_wfm_content_WP0401_P01_wframe_GridMain_button_{i}_0")
        except Exception:
            break

        try:
            status_cell = driver.find_element(
                By.ID,
                f"mf_wfm_content_WP0401_P01_wframe_GridMain_cell_{i}_8"
            )
            status_text = status_cell.text.strip()
            print(f"[다건팝업] row={i}, 상태={status_text}")

            if status_text == "고용":
                employed_rows.append(i)
        except Exception:
            continue

    if len(employed_rows) >= 2:
        close_multi_popup()
        return ("multiple_workers", "근로자 취득정보 다수")

    if len(employed_rows) == 1:
        i = employed_rows[0]

        btn = driver.find_element(
            By.ID,
            f"mf_wfm_content_WP0401_P01_wframe_GridMain_button_{i}_0"
        )

        print(f"[다건팝업] 선택 row={i}")
        real_click(btn)

        msg = handle_js_alert_if_any(timeout=3)
        if msg:
            print(f"[다건팝업] 선택 후 alert: {msg}")

        wait_overlay_gone()
        debug_name_field()

        filled_name = wait_name_filled(timeout=5)
        if filled_name:
            return ("selected", filled_name)

        return ("name_not_filled", "다건 선택 후 성명 미표기")

    close_multi_popup()
    return ("no_employed_worker", "고용 상태 근로자 없음")


# =========================
# 메시지 분류
# =========================
def classify_rrno_verify_message(msg):
    m = clean_text(msg)

    if "검증을 완료했습니다" in m:
        return "success"

    if "취득 정보가 존재하지 않거나 이미 자격상실된 근로자입니다" in m:
        return "no_acquisition_or_already_lost"

    if "선택" in m or "다수" in m:
        return "multiple_workers"

    if m:
        return "error"

    return "unknown"


def classify_report_verify_message(msg):
    m = clean_text(msg)

    if "신고자료 검증이 완료되었습니다" in m:
        return "success"

    if m:
        return "error"

    return "unknown"


# =========================
# 리셋 / 팝업 닫기
# =========================
def click_reset():
    try:
        click_reset_button()
        time.sleep(0.8)
        handle_any_popup(auto_accept=True, timeout=3)
        wait_overlay_gone()
    except Exception:
        pass


def close_report_popup():
    driver.switch_to.default_content()

    xpaths = [
        "//a[@id='mf_wfm_content_WZ0202_close']",
        "//a[@title='닫기' and contains(@class,'w2window_close')]",
        "//*[contains(@class,'w2window_close')]",
    ]

    for xp in xpaths:
        try:
            elem = WebDriverWait(driver, 5).until(
                EC.element_to_be_clickable((By.XPATH, xp))
            )
            real_click(elem)
            time.sleep(0.7)
            wait_overlay_gone()
            return True
        except Exception:
            pass

    return False


# =========================
# 사유 매핑
# =========================
MAIN_REASON_MAP = {
    "개인사유": "11. 개인사정으로 인한 자진퇴사",
    "사업장 이전": "12. 사업장 이전, 근로조건변동, 임금체불 등으로 자진퇴사",
    "폐업 도산": "22. 폐업·도산(예정포함), 공사 중단",
    "권고사직 해고": "23. 경영상 필요 또는 회사불황으로 인원감축 등에 의한 퇴사(해고·권고사직·계약파기 포함)",
    "근로자 귀책 해고": "26. 피보험자의 귀책사유에 의한 징계해고,권고사직 또는 계약 파기",
    "계약기간 만료": "32. 계약기간 만료, 공사 종료",
}

DETAIL_REASON_MAP = {
    ("개인사유", ""): "01다른 직장으로 옮기기 위해 이직한 경우",
    ("개인사유", "11 결혼출산육아"): "03결혼·출산·육아를 이유로 이직한 경우",
    ("개인사유", "11 개인 이사"): "06사업장 이전·전근은 없지만 개인사정(거주지 이전 등)으로 인해 사업장의 출퇴근이 곤란하여 이직한 경우",
    ("개인사유", "11 질병"): "07본인이나 동거인·친족의 질병·부상으로 업무수행이 곤란하여 이직한 경우",
    ("개인사유", "11 학업"): "10본인의 학업 또는 시험 대비를 위하여 이직한 경우",
    ("개인사유", "11 병역"): "11병역의무를 이행하기 위해서 이직한 경우(*수급자격 있음)",

    ("사업장 이전", ""): "01회사사정으로 인한 휴업·휴직이 계속되어 이직한 경우",
    ("사업장 이전", "12 사업장 이전"): "03사업장(노무제공장소) 이전으로 출·퇴근이 곤란하여 이직한 경우",

    ("폐업 도산", ""): "01사업장의 도산·폐업이 확정·실현되어 이직한 경우",

    ("권고사직 해고", ""): "01경영상 필요에 의한 인원 감축으로 인한 해고에 의해 이직한 경우",
    ("권고사직 해고", "23 경영 악화"): "06회사의 주문량·작업량 감소 등과 같은 경영의 악화로 인해 이직한 경우",
    ("권고사직 해고", "23 근로자 귀책 없는 권고사직"): "08근로자의 귀책사유 없는 해고(예술인 또는 노무제공자의 귀책사유는 없지만 사업주의 요구에 따라 계약이 파기·해지된 경우)",

    ("근로자 귀책 해고", ""): "03근로자의 업무상 과실(업무능력 미달 포함) 등 귀책 사유가 징계해고 정도는 아니지만 사업주가 퇴직을 권유하여 이직한 경우",
    ("근로자 귀책 해고", "26 근로자 귀책 중대 권고사직"): "02근로자가 업무상 중대한 과실로 징계해고에 해당하나 사업주가 권유해서 스스로 사직한 경우",

    ("계약기간 만료", ""): "01근로계약 또는 문화예술용역 관련 계약 및 노무제공계약의 기간만료",
}


def get_main_reason(sheet_val):
    return MAIN_REASON_MAP.get(clean_text(sheet_val), "")


def get_detail_reason(main_reason, detail_reason):
    mk = clean_text(main_reason)
    dk = clean_text(detail_reason)
    return DETAIL_REASON_MAP.get((mk, dk), DETAIL_REASON_MAP.get((mk, ""), ""))


# =========================
# PDF 처리
# =========================
def wait_for_report_pdf(download_dir, timeout=40):
    end_time = time.time() + timeout
    pdf_path = os.path.join(download_dir, "report.pdf")

    while time.time() < end_time:
        if os.path.exists(pdf_path):
            temp_files = glob.glob(os.path.join(download_dir, "*.crdownload"))
            if not temp_files:
                return pdf_path
        time.sleep(0.5)

    return None


def rename_report_pdf(download_dir, new_name):
    src = wait_for_report_pdf(download_dir, timeout=40)
    if not src:
        raise FileNotFoundError("report.pdf 다운로드 파일을 찾지 못했습니다.")

    safe_name = clean_text(new_name)
    if not safe_name:
        safe_name = f"상실신고_{int(time.time())}.pdf"

    if not safe_name.lower().endswith(".pdf"):
        safe_name += ".pdf"

    safe_name = re.sub(r'[\\/:*?"<>|]', "_", safe_name)
    dst = os.path.join(download_dir, safe_name)

    if os.path.exists(dst):
        stem = Path(safe_name).stem
        suffix = Path(safe_name).suffix
        i = 1
        while True:
            alt = os.path.join(download_dir, f"{stem}_{i}{suffix}")
            if not os.path.exists(alt):
                dst = alt
                break
            i += 1

    shutil.move(src, dst)
    return dst


# =========================
# 업무 단계
# =========================
def input_business_and_select(biz_no):
    type_safe(By.ID, ID_BIZ_NO, biz_no)
    click_safe(By.ID, ID_BIZ_SEARCH_BTN)
    click_safe(By.ID, ID_POP_SEARCH)
    click_safe(By.ID, ID_POP_SELECT)

    wait_overlay_gone()

    ok = wait_business_selected(biz_no, timeout=10)
    if not ok:
        raise Exception("사업장 선택 완료 반영 대기 실패")

    time.sleep(2)


def verify_rrno(rrno):
    wait_overlay_gone()

    rrno_input = WebDriverWait(driver, 10).until(
        EC.presence_of_element_located((By.ID, ID_RRNO))
    )
    verify_btn = WebDriverWait(driver, 10).until(
        EC.element_to_be_clickable((By.ID, ID_RRNO_VERIFY))
    )

    clear_and_type_like_user(rrno_input, rrno)
    wait_input_value(ID_RRNO, rrno, timeout=5)

    # blur / change 이벤트 유도
    try:
        rrno_input.send_keys(Keys.TAB)
    except Exception:
        pass

    time.sleep(0.5)
    wait_overlay_gone(3)

    # 검증 버튼 실제 클릭
    real_click(verify_btn)
    time.sleep(0.5)

    # 1차: JS alert
    msg = handle_js_alert_if_any(timeout=3)
    if msg:
        print(f"[주민검증] JS alert 1차: {msg}")

    wait_overlay_gone(5)
    debug_name_field()

    filled_name = wait_name_filled(timeout=3)
    if filled_name:
        return ("selected", filled_name)

    # 2차: 다건 팝업
    popup_result, popup_msg = handle_multi_worker_popup()
    if popup_result != "not_found":
        return (popup_result, popup_msg)

    # 3차: 웹스퀘어 팝업
    msg2 = handle_any_popup(auto_accept=True, timeout=3)
    if msg2:
        print(f"[주민검증] popup: {msg2}")

        msg_type = classify_rrno_verify_message(msg2)
        if msg_type == "no_acquisition_or_already_lost":
            return ("message", msg2)

        if msg_type == "multiple_workers":
            return ("multiple_workers", msg2)

    wait_overlay_gone(5)
    debug_name_field()

    filled_name = wait_name_filled(timeout=5)
    if filled_name:
        return ("selected", filled_name)

    # 4차: 메시지는 성공인데 이름 미반영
    if classify_rrno_verify_message(msg) == "success" or classify_rrno_verify_message(msg2) == "success":
        return ("name_not_filled", "검증완료 후 성명 미표기")

    return ("name_not_filled", "주민등록번호 검증 후 성명 미표기")


def fill_loss_form(row_data):
    loss_date = only_digits(row_data["상실일"])
    curr_pay = only_digits(row_data["해당년도보수총액"])
    prev_pay = only_digits(row_data["전년도보수총액"])
    main_reason_raw = clean_text(row_data["상실사유"])
    detail_reason_raw = clean_text(row_data["상세사유"])
    curr_month = only_digits(row_data["해당년도근무개월수"])
    prev_month = only_digits(row_data["전년도근무개월수"])

    main_reason = get_main_reason(main_reason_raw)
    detail_reason = get_detail_reason(main_reason_raw, detail_reason_raw)

    type_safe(By.ID, ID_LOSS_DATE, loss_date)
    wait_input_value(ID_LOSS_DATE, loss_date, timeout=5)

    type_safe(By.ID, ID_GYB_CURR_PAY, curr_pay)
    wait_input_value(ID_GYB_CURR_PAY, curr_pay, timeout=5)

    # 고용보험 전년도보수총액: 비어있으면 0
    if prev_pay:
        type_safe(By.ID, ID_GYB_PREV_PAY, prev_pay)
        wait_input_value(ID_GYB_PREV_PAY, prev_pay, timeout=5)
    else:
        type_safe(By.ID, ID_GYB_PREV_PAY, "0")
        wait_input_value(ID_GYB_PREV_PAY, "0", timeout=5)

    if main_reason:
        select_by_visible_text(ID_REASON_MAIN, main_reason)

    if detail_reason:
        select_by_visible_text(ID_REASON_DETAIL, detail_reason)

    select_by_visible_text(ID_NPS_CODE, "사용관계 종료")
    select_by_visible_text(ID_NHIS_CODE, "퇴직")

    type_safe(By.ID, ID_NHIS_CURR_PAY, curr_pay)
    wait_input_value(ID_NHIS_CURR_PAY, curr_pay, timeout=5)

    type_safe(By.ID, ID_NHIS_CURR_MONTH, curr_month)
    wait_input_value(ID_NHIS_CURR_MONTH, curr_month, timeout=5)

    # 건강보험 전년도보수총액 / 전년도근무개월수: 비어있으면 둘 다 0
    if prev_pay:
        type_safe(By.ID, ID_NHIS_PREV_PAY, prev_pay)
        wait_input_value(ID_NHIS_PREV_PAY, prev_pay, timeout=5)

        type_safe(By.ID, ID_NHIS_PREV_MONTH, prev_month)
        wait_input_value(ID_NHIS_PREV_MONTH, prev_month, timeout=5)
    else:
        type_safe(By.ID, ID_NHIS_PREV_PAY, "0")
        wait_input_value(ID_NHIS_PREV_PAY, "0", timeout=5)

        type_safe(By.ID, ID_NHIS_PREV_MONTH, "0")
        wait_input_value(ID_NHIS_PREV_MONTH, "0", timeout=5)

    time.sleep(1.0)
    wait_overlay_gone()


def click_verify_and_handle_alert():
    click_action_button("신고자료 검증", timeout=10)

    msg = handle_js_alert_if_any(timeout=5)
    if msg:
        print(f"[검증] JS alert: {msg}")
        return msg

    msg = handle_any_popup(auto_accept=True, timeout=3)
    if msg:
        print(f"[검증] popup: {msg}")
        return msg

    msg = handle_js_alert_if_any(timeout=3)
    if msg:
        print(f"[검증] delayed JS alert: {msg}")
        return msg

    wait_overlay_gone()
    return ""


def add_target_and_verify():
    click_add_target()
    time.sleep(1.0)
    wait_overlay_gone()

    msg = click_verify_and_handle_alert()
    return msg


def wait_print_button_ready(timeout=20):
    end_time = time.time() + timeout
    while time.time() < end_time:
        wait_overlay_gone(2)
        try:
            btn = driver.find_element(By.ID, ID_PRINT_FORM)
            if btn.is_displayed() and btn.is_enabled():
                return True
        except Exception:
            pass
        time.sleep(0.5)
    return False


def wait_report_popup_ready(timeout=20):
    end_time = time.time() + timeout
    while time.time() < end_time:
        wait_overlay_gone(2)
        try:
            if "레포트조회" in driver.page_source:
                return True
        except Exception:
            pass
        time.sleep(0.5)
    return False


def receive_and_print(report_name):
    receive_msg = click_receive_and_handle_alert()
    print(f"[접수] 결과: {receive_msg}")

    ok = wait_print_button_ready(timeout=20)
    if not ok:
        raise Exception("서식출력 버튼이 생성되지 않았습니다. 접수가 완료되지 않았을 수 있습니다.")

    click_safe(By.ID, ID_PRINT_FORM)
    time.sleep(2)

    ok = wait_report_popup_ready(timeout=20)
    if not ok:
        raise Exception("레포트조회 팝업이 뜨지 않았습니다.")

    print("[서식출력] current title:", driver.title)
    print("[서식출력] current url:", driver.current_url)
    print("[서식출력] iframe 개수:", len(driver.find_elements(By.TAG_NAME, "iframe")))

    wait_pdf_button_and_click(timeout=30)
    time.sleep(2)

    saved_path = rename_report_pdf(DOWNLOAD_DIR, report_name)

    close_report_popup()
    time.sleep(1)

    click_safe(By.ID, ID_BACK_TO_LOSS_PAGE)
    wait_page_ready()

    return saved_path


# =========================
# 시트 데이터 로드
# =========================
def load_rows_from_gsheet(ws):
    all_values = ws.get_all_values()

    rows = []

    idx_biz_no = col_letter_to_index(COL_BIZ_NO)
    idx_name = col_letter_to_index(COL_NAME)
    idx_rrno = col_letter_to_index(COL_RRNO)
    idx_main_reason = col_letter_to_index(COL_MAIN_REASON)
    idx_detail_reason = col_letter_to_index(COL_DETAIL_REASON)
    idx_curr_pay = col_letter_to_index(COL_CURR_PAY)
    idx_prev_pay = col_letter_to_index(COL_PREV_PAY)
    idx_loss_date = col_letter_to_index(COL_LOSS_DATE)
    idx_curr_month = col_letter_to_index(COL_CURR_MONTH)
    idx_prev_month = col_letter_to_index(COL_PREV_MONTH)
    idx_report_name = col_letter_to_index(COL_REPORT_NAME)

    for sheet_row in range(DATA_START_ROW, len(all_values) + 1):
        row = all_values[sheet_row - 1]

        def safe_get(idx):
            return clean_text(row[idx]) if idx < len(row) else ""

        biz_no = safe_get(idx_biz_no)
        name = safe_get(idx_name)
        rrno = safe_get(idx_rrno)
        main_reason = safe_get(idx_main_reason)
        detail_reason = safe_get(idx_detail_reason)
        curr_pay = safe_get(idx_curr_pay)
        prev_pay = safe_get(idx_prev_pay)
        loss_date = safe_get(idx_loss_date)
        curr_month = safe_get(idx_curr_month)
        prev_month = safe_get(idx_prev_month)
        report_name = safe_get(idx_report_name)

        if not any([
            biz_no, name, rrno, main_reason, detail_reason,
            curr_pay, prev_pay, loss_date, curr_month, prev_month, report_name
        ]):
            break

        rows.append({
            "sheet_row": sheet_row,
            "사업장관리번호": biz_no,
            "성명": name,
            "주민번호": rrno,
            "상실사유": main_reason,
            "상세사유": detail_reason,
            "해당년도보수총액": curr_pay,
            "전년도보수총액": prev_pay,
            "상실일": loss_date,
            "해당년도근무개월수": curr_month,
            "전년도근무개월수": prev_month,
            "신고서명": report_name,
        })

    return rows


# =========================
# 메인 실행
# =========================
def main():
    ws = get_gsheet()
    rows = load_rows_from_gsheet(ws)

    driver.get(SITE_URL)
    input("로그인 후 '근로자 자격상실신고(10502)' 화면까지 이동한 뒤 Enter 누르세요: ")

    if not wait_page_ready():
        print("상실신고 페이지 확인 실패")
        return

    for row in rows:
        sheet_row = row["sheet_row"]
        biz_no = clean_text(row["사업장관리번호"])
        name = clean_text(row["성명"])
        rrno = clean_text(row["주민번호"])
        report_name = clean_text(row["신고서명"])

        if not name or not rrno:
            continue

        print(f"[{sheet_row}행] 처리 시작 - {name}")

        try:
            wait_page_ready()
            handle_any_popup(auto_accept=True, timeout=1.5)
            wait_overlay_gone()

            # 1. 사업장 조회
            input_business_and_select(biz_no)

            # 2. 주민등록번호 검증
            verify_kind, verify_msg = verify_rrno(rrno)

            if verify_kind == "selected":
                pass

            elif verify_kind == "multiple_workers":
                write_error(ws, sheet_row, "근로자 취득정보 다수")
                click_reset()
                print(f"[{sheet_row}행] 오류 - 근로자 취득정보 다수")
                continue

            elif verify_kind == "no_employed_worker":
                write_error(ws, sheet_row, verify_msg if verify_msg else "고용 상태 근로자 없음")
                click_reset()
                print(f"[{sheet_row}행] 오류 - {verify_msg if verify_msg else '고용 상태 근로자 없음'}")
                continue

            elif verify_kind == "name_not_filled":
                write_error(ws, sheet_row, verify_msg if verify_msg else "주민등록번호 검증 후 성명 미표기")
                click_reset()
                print(f"[{sheet_row}행] 오류 - {verify_msg if verify_msg else '주민등록번호 검증 후 성명 미표기'}")
                continue

            elif verify_kind == "message":
                verify_type = classify_rrno_verify_message(verify_msg)

                if verify_type == "success":
                    try:
                        actual_name = validate_screen_name_or_raise(name)
                        print(f"[{sheet_row}행] 성명 확인 완료 - 화면:{actual_name} / 시트:{name}")
                    except Exception as e:
                        write_error(ws, sheet_row, str(e))
                        click_reset()
                        print(f"[{sheet_row}행] 오류 - {str(e)}")
                        continue

                elif verify_type == "no_acquisition_or_already_lost":
                    write_error(ws, sheet_row, verify_msg)
                    click_reset()
                    print(f"[{sheet_row}행] 오류 - {verify_msg}")
                    continue

                elif verify_type == "multiple_workers":
                    write_error(ws, sheet_row, "근로자 취득정보 다수")
                    click_reset()
                    print(f"[{sheet_row}행] 오류 - 근로자 취득정보 다수")
                    continue

                else:
                    write_error(ws, sheet_row, verify_msg if verify_msg else "주민등록번호 검증 오류")
                    click_reset()
                    print(f"[{sheet_row}행] 오류 - {verify_msg if verify_msg else '주민등록번호 검증 오류'}")
                    continue

            else:
                write_error(ws, sheet_row, "주민등록번호 검증 결과 확인 불가")
                click_reset()
                print(f"[{sheet_row}행] 오류 - 주민등록번호 검증 결과 확인 불가")
                continue

            # 3. 성명 비교
            try:
                actual_name = validate_screen_name_or_raise(name)
                print(f"[{sheet_row}행] 성명 확인 완료 - 화면:{actual_name} / 시트:{name}")
            except Exception as e:
                write_error(ws, sheet_row, str(e))
                click_reset()
                print(f"[{sheet_row}행] 오류 - {str(e)}")
                continue

            # 4. 상실 정보 입력
            fill_loss_form(row)

            # 5. 대상자 추가 + 신고자료 검증
            report_verify_msg = add_target_and_verify()
            report_verify_type = classify_report_verify_message(report_verify_msg)

            if report_verify_type != "success":
                write_error(ws, sheet_row, report_verify_msg if report_verify_msg else "신고자료 검증 오류")
                click_reset()
                print(f"[{sheet_row}행] 오류 - {report_verify_msg if report_verify_msg else '신고자료 검증 오류'}")
                continue

            # 6. 접수 + 출력 + PDF 저장
            saved_pdf = receive_and_print(report_name)

            write_error(ws, sheet_row, "")
            print(f"[{sheet_row}행] 완료 - PDF 저장: {saved_pdf}")

        except Exception as e:
            err_msg = f"실행오류: {str(e)}"
            write_error(ws, sheet_row, err_msg)
            print(f"[{sheet_row}행] 예외 - {err_msg}")

            try:
                click_reset()
            except Exception:
                pass

            continue

    print("전체 작업 완료")


if __name__ == "__main__":
    main()