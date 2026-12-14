"""알뜰폰 사업자 요금제 통합 크롤러 (Microsoft Edge 전용)."""

import re
import html
import json
import argparse
import os
import time
import traceback
from mvno_easy import crawl_easy
from mvno_shake import crawl_shake
from mvno_price_analysis import failed_providers, normalized
from collections import Counter, defaultdict
from copy import copy
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.styles import PatternFill
from openpyxl.utils.cell import range_boundaries
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError, Error as PlaywrightError

FREET_URL = "https://www.freet.co.kr/plan/ratePlan"
MOBING_URL = "https://www.mobing.co.kr/product/plan"
ASIA_URL = "https://asiamobile.kr/view/price/pricePlan.aspx"
SUGAR_URLS = [
    "https://www.sugarmobile.co.kr/rate_plan.do?type=T012",
    "https://www.sugarmobile.co.kr/rate_plan.do?type=T016",
    "https://www.sugarmobile.co.kr/rate_plan.do?type=T006",
    "https://www.sugarmobile.co.kr/rate_plan.do?type=T005",
]
SIWOL_URLS = [
    "https://siwolmobile.com/rate_plan.do?type=T006",
    "https://siwolmobile.com/rate_plan.do?type=T002",
    "https://siwolmobile.com/rate_plan.do?type=T005",
]
KG_URL = "https://www.kgmobile.co.kr/plan/all"
EYAGI_URL = "https://www.eyagi.co.kr/shop/plan/list.php?tag=pick"
EYES_URL = "https://www.eyes.co.kr/payplan/all_plan"
CHANCE_URL = "https://chancemobile.co.kr/view/plan/phone_plan.aspx"
MONA_URL = "https://mobilemona.co.kr/view/plan/rate_plan.aspx"
AJD_URLS = [f"https://www.ajdmobile.co.kr/rate_plan.do?type={type_code}"
            for type_code in ("T010", "T012", "T006", "T011")]
INS_URLS = [f"https://www.insmobile.co.kr/rate_plan.do?type={type_code}"
            for type_code in ("T007", "T003", "T002", "T004", "T011")]
TYPE_CODES = [f"T{i:03d}" for i in range(1, 31)]
TPLUS_URL = "https://www.tplusmobile.com/main/rate/join"
TOSS_URLS = {"SKT": "https://tossmobile.co.kr/pricing?carrier=SKT",
             "KT": "https://tossmobile.co.kr/pricing?carrier=KT",
             "LG U+": "https://tossmobile.co.kr/pricing?carrier=LGU"}
AMOBILE_URL = "https://amobile.co.kr/plannew"
TEMPLATE_FILE = Path(__file__).with_name("mvno_combined_plans_reference.xlsx")
COLLECTION_FAILURES = {}
COLUMNS = ["사업자", "요금제", "통화 제공량", "문자 제공량", "데이터 제공량",
           "망구분", "LTE/5G 구분", "월 요금", "할인 기간", "기간 이후 요금",
           "요금구분", "홈페이지"]


def clean(s):
    return re.sub(r"\s+", " ", s or "").strip()


def is_prepaid(row):
    return any(re.search(r"선불|prepaid", str(row.get(field) or ""), re.I)
               for field in ("요금제", "요금구분"))


def type_pages(page, label, existing_urls, selector, *, stop_on_outage=False):
    """Check T001–T030; removed/empty codes may legitimately disappear."""
    base = existing_urls[0].split("?type=")[0]
    known = {url.split("?type=")[-1] for url in existing_urls}
    seen = set()
    active = 0
    consecutive_unreachable = 0
    seed_codes = [url.split("?type=")[-1] for url in existing_urls]
    codes = list(dict.fromkeys(seed_codes + TYPE_CODES)) if stop_on_outage else TYPE_CODES
    for code in codes:
        url = f"{base}?type={code}"
        for attempt in range(1, 4):
            status = None
            try:
                response = page.goto(url, wait_until="domcontentloaded", timeout=30000)
                status = response.status if response else 0
                if status in (200, 404, 410):
                    consecutive_unreachable = 0
                if status in (404, 410):
                    if code in known:
                        print(f"{label} {code}: 페이지 종료 (HTTP {status})")
                    break
                if status != 200:
                    raise RuntimeError(f"{label} {code} HTTP {status}")
                try:
                    page.wait_for_selector(selector, timeout=12000 if code in known else 8000)
                except PlaywrightTimeoutError:
                    pass
                cards = page.locator(selector)
                if not cards.count():
                    if code in known:
                        print(f"{label} {code}: 요금제 없음")
                    break
                # 없는 코드가 기본 요금제로 리다이렉트/대체되는 사이트의 중복 목록 방지.
                fingerprint = tuple(clean(card.inner_text()) for card in cards.all())
                if fingerprint in seen:
                    print(f"{label} {code}: 다른 코드와 동일한 목록, 제외")
                    break
                seen.add(fingerprint)
                active += 1
                yield url
                break
            except (PlaywrightError, RuntimeError) as exc:
                if not stop_on_outage and not isinstance(exc, PlaywrightError):
                    raise
                transient = (stop_on_outage and status in (500, 502, 503, 504)) or any(x in str(exc) for x in (
                    "ERR_CONNECTION_RESET", "ERR_CONNECTION_TIMED_OUT",
                    "ERR_TIMED_OUT", "ERR_NETWORK_CHANGED", "Timeout 30000ms exceeded",
                    "chrome-error://chromewebdata/", "Navigation to",
                ))
                if not transient:
                    raise
                if attempt == 3:
                    # 누락된 코드가 삭제된 요금제로 집계되지 않도록 사업자 전체를 비교에서 제외.
                    detail = f"{code} 접속 3회 실패: {type(exc).__name__}: {str(exc).splitlines()[0]}"
                    COLLECTION_FAILURES.setdefault(label, detail)
                    print(f"⚠️ {label} {detail}")
                    consecutive_unreachable += 1
                    if stop_on_outage and consecutive_unreachable >= 2:
                        raise RuntimeError(
                            f"연속 2개 유형 접속 실패, 나머지 유형 조회 중단: {detail}"
                        ) from exc
                    break
                print(f"{label} {code} 접속 재시도 {attempt}/3")
                page.wait_for_timeout(2000 * attempt)
                try:
                    page.goto("about:blank", wait_until="commit", timeout=10000)
                except PlaywrightError:
                    pass
    if not active:
        if label in COLLECTION_FAILURES:
            print(f"⚠️ {label}: 접속 실패한 코드가 있어 수집 결과 및 변동 비교에서 제외")
            return
        raise RuntimeError(f"{label}: T001~T030에서 표시된 요금제가 전혀 없습니다. 사이트 상태 확인 필요")


def num(s):
    m = re.search(r"[0-9][0-9,]*", s or "")
    return m.group(0).replace(",", "") if m else ""


def normalize_units(s):
    """필터링을 위해 숫자와 단위 사이 불필요한 공백을 제거."""
    s = clean(s)
    s = re.sub(r"(?<=\d)\s+(?=(?:분|건|GB|MB|Mbps|원)\b)", "", s)
    return s


def after_price(s):
    m = re.search(r"(\d+)\s*개월(?:차부터|\s*후)\s*([\d,]+)\s*원", s)
    return (m.group(1), m.group(2).replace(",", "")) if m else ("", "")


def edge_path():
    paths = [Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
             Path(r"C:\Program Files\Microsoft\Edge\Application\msedge.exe")]
    path = next((p for p in paths if p.exists()), None)
    if not path:
        raise RuntimeError("Microsoft Edge 실행 파일을 찾지 못했습니다.")
    return path


def click_more(page):
    """더보기 버튼이 있는 사이트에서 목록이 늘지 않을 때까지 클릭."""
    selectors = ["#moreBtn a", "text=더보기", "a:has-text('더보기')", "button:has-text('더보기')"]
    for selector in selectors:
        loc = page.locator(selector).first
        if not loc.count() or not loc.is_visible():
            continue
        old = -1
        while loc.is_visible():
            count = page.locator(".plan-item, .callplan-list__listbox_v2").count()
            if count == old:
                break
            old = count
            loc.click()
            page.wait_for_timeout(800)
            loc = page.locator(selector).first
        return


def crawl_freet(page):
    page.goto(FREET_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_selector(".plan-item", timeout=30000)
    click_more(page)
    rows = []
    cards = page.locator(".plan-item")
    for i in range(cards.count()):
        card = cards.nth(i)
        text = clean(card.inner_text())
        def first(sel):
            x = card.locator(sel)
            return clean(x.first.inner_text()) if x.count() else ""
        icons = card.locator(".plan-icon-list li")
        months, price_after = after_price(text)
        rows.append({
            "사업자": "프리티", "요금제": first(".plan-top .name"),
            "통화 제공량": clean(icons.nth(0).inner_text()) if icons.count() > 0 else "",
            "문자 제공량": clean(icons.nth(1).inner_text()) if icons.count() > 1 else "",
            "데이터 제공량": first(".plan-title .title"), "망구분": first(".flag-type"),
            "LTE/5G 구분": "5G" if "5G" in text else "LTE",
            "월 요금": num(first(".plan-price .price")), "할인 기간": months,
            "기간 이후 요금": price_after, "요금구분": "후불", "홈페이지": "홈페이지",
        })
    print(f"프리티: {len(rows)}건")
    return rows


def crawl_mobing(page):
    """한 번의 페이지 API 지연으로 전체 수집을 중단하지 않도록 새로 시작."""
    errors = []
    for attempt in range(1, 4):
        try:
            return crawl_mobing_once(page)
        except (RuntimeError, PlaywrightTimeoutError) as exc:
            if isinstance(exc, RuntimeError) and not any(
                marker in str(exc) for marker in ("카드 로딩", "화살표 클릭 후 페이지가 바뀌지", "화살표를 찾지")
            ):
                raise
            errors.append(str(exc).splitlines()[0])
            if attempt == 3:
                break
            print(f"모빙 수집 {attempt}/3 실패: {errors[-1]}. 처음부터 다시 시도합니다.")
            page.wait_for_timeout(1500)
    raise RuntimeError("모빙 3회 수집 실패: " + " | ".join(errors))


def crawl_mobing_once(page):
    page.goto(MOBING_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_selector(".callplan-list__listbox_v2", timeout=30000)
    # 모빙은 20개 단위의 '더보기 페이지네이션'이다. 총 페이지 수는 수시로 바뀐다.
    # 버튼을 누르면 Vue가 다음 페이지를 받아 기존 목록에 누적한다.
    rows = []
    previous_card_count = 0
    for page_no in range(1, 51):
        more = page.locator(".page-more__btn")
        page_label = clean(page.locator(".page-more__num").inner_text()) if page.locator(".page-more__num").count() else ""
        pagination = re.search(r"(\d+)\s*/\s*(\d+)", page_label)
        if not pagination:
            raise RuntimeError(f"모빙 페이지 수를 읽지 못했습니다: {page_label!r}")
        current_page, total_pages = map(int, pagination.groups())
        if current_page != page_no or total_pages < 1 or total_pages > 50:
            raise RuntimeError(f"모빙 페이지 표시 불일치: 예상 {page_no}, 화면 {page_label}")
        cards_now = page.locator(".callplan-list__listbox_v2")
        print(f"모빙 현재 페이지 {page_no}/{total_pages} ({page_label}): {cards_now.count()}건")
        current_card_count = cards_now.count()
        # 모빙은 다음 페이지 카드가 기존 목록 뒤에 누적되므로 신규 카드만 추출한다.
        for i in range(previous_card_count, current_card_count):
            card = cards_now.nth(i)
            text = clean(card.inner_text())

            def first(selector):
                loc = card.locator(selector)
                return clean(loc.first.inner_text()) if loc.count() else ""

            months, price_after = after_price(text)
            price_text = first(".price__area .price")
            rows.append({
                "사업자": "모빙",
                "요금제": first(".top__area .name"),
                "통화 제공량": first(".item__list.voice .ttx"),
                "문자 제공량": first(".item__list.sms .ttx"),
                "데이터 제공량": first(".item__list.data .ttx"),
                "망구분": "SKT" if "SKT" in text else ("KT" if "KT" in text else "LGU+"),
                "LTE/5G 구분": "5G" if "5G" in text else "LTE",
                "월 요금": num(price_text),
                "할인 기간": months,
                "기간 이후 요금": price_after,
                "요금구분": "후불",
                "홈페이지": "홈페이지",
            })
        previous_card_count = current_card_count
        if page_no == total_pages:
            break
        if not more.count():
            try:
                more.first.wait_for(state="visible", timeout=10000)
            except PlaywrightTimeoutError:
                raise RuntimeError(f"모빙 {page_no}페이지에서 다음 페이지 화살표를 찾지 못했습니다.") from None
        # 현재 카드 수가 늘어날 때까지 같은 페이지에서 재시도한다.
        for click_attempt in range(1, 4):
            if page.locator(".callplan-list__listbox_v2").count() > current_card_count:
                break
            try:
                more.last.scroll_into_view_if_needed(timeout=10000)
                arrow = more.last.locator(".i-btn-more")
                (arrow if arrow.count() else more.last).click(force=True, timeout=10000)
                page.wait_for_function(
                    "before => document.querySelectorAll('.callplan-list__listbox_v2').length > before",
                    arg=current_card_count, timeout=20000,
                )
                break
            except (PlaywrightTimeoutError, PlaywrightError):
                if click_attempt == 3:
                    raise RuntimeError(
                        f"모빙 {page_no + 1}페이지 카드 로딩이 완료되지 않았습니다. "
                        f"현재 카드 수: {page.locator('.callplan-list__listbox_v2').count()}"
                    ) from None
                print(f"모빙 {page_no}페이지 더보기 재시도 {click_attempt}/3")
                page.wait_for_timeout(1200 * click_attempt)
        new_label = clean(page.locator(".page-more__num").inner_text()) if page.locator(".page-more__num").count() else ""
        if new_label == page_label:
            page.wait_for_timeout(1200)
            new_label = clean(page.locator(".page-more__num").inner_text()) if page.locator(".page-more__num").count() else ""
        if new_label == page_label:
            raise RuntimeError(f"모빙 {page_no}페이지의 아래 화살표 클릭 후 페이지가 바뀌지 않았습니다. 현재 표시: {page_label}")
    print(f"모빙: {len(rows)}건")
    return rows


def crawl_asia(page):
    page.goto(ASIA_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_selector(".plan", timeout=30000)
    rows = []
    # 선불은 제외하고 후불요금제만 수집한다.
    for pay_button in ["#btnPostpay"]:
        button = page.locator(pay_button)
        if button.count():
            button.click()
            page.wait_for_timeout(900)
        all_button = page.locator("#btnAll")
        if all_button.count():
            all_button.click()
            page.wait_for_timeout(900)
        cards = page.locator("#planList .plan")
        for i in range(cards.count()):
            card = cards.nth(i)
            text = clean(card.inner_text())
            def first(selector):
                loc = card.locator(selector)
                return clean(loc.first.inner_text()) if loc.count() else ""
            def text_value(pattern):
                match = re.search(pattern, text, re.IGNORECASE)
                return clean(match.group(1)) if match else ""
            months, price_after = after_price(text)
            pay_type = first(".tag_postpay") or "후불"
            network = first(".plan_tag p")
            # 아시아모바일은 아이콘 옆의 plan_summary 값으로도 제공량을 표시한다.
            voice = first(".plan_detail_call") or first(".plan_summary .plan_call") or text_value(r"(?:음성|통화)\s*([^\n]+)")
            sms = first(".plan_detail_sms") or first(".plan_summary .plan_sms") or text_value(r"문자\s*([^\n]+)")
            data = first(".plan_detail_data") or first(".plan_summary .plan_data") or text_value(r"데이터\s*([^\n]+)")
            rows.append({
                "사업자": "아시아모바일",
                "요금제": first(".plan_tit"),
                "통화 제공량": voice,
                "문자 제공량": sms,
                "데이터 제공량": data,
                "망구분": network,
                "LTE/5G 구분": "5G" if "5G" in text else "LTE",
                "월 요금": num(first(".price_now")),
                "할인 기간": months,
                "기간 이후 요금": price_after,
                "요금구분": pay_type,
                "홈페이지": "홈페이지",
            })
    print(f"아시아모바일: {len(rows)}건")
    return rows


def crawl_sugar(page):
    rows = []
    for url in type_pages(page, "슈가모바일", SUGAR_URLS, ".card_list_item", stop_on_outage=True):
        cards = page.locator(".card_list_item")
        for i in range(cards.count()):
            card = cards.nth(i)
            text = clean(card.inner_text())
            def first(selector):
                loc = card.locator(selector)
                return clean(loc.first.inner_text()) if loc.count() else ""
            title = first(".title")
            network = first(".title .text_light_color")
            plan_name = clean(re.sub(r"^" + re.escape(network), "", title).strip()) if network else title
            if re.search(r"선불|prepaid", plan_name, re.I):
                continue
            badge = first(".badge")
            months_match = re.search(r"(\d+)개월", badge + " " + text)
            months = months_match.group(1) if months_match else ""
            monthly_match = re.search(r"월\s*([\d,]+)\s*원", text)
            later_match = re.search(r"(?:이후|후)\s*([\d,]+)\s*원", text)
            voice = normalize_units(re.sub(r"^음성통화\s*", "", first(".desc li:nth-child(2)")))
            sms = normalize_units(re.sub(r"^문자\s*", "", first(".desc li:nth-child(3)")))
            data = normalize_units(re.sub(r"^월\s*데이터\s*", "", first(".desc li:nth-child(1)")))
            if not plan_name or not network or not voice or not sms or not data or not monthly_match:
                print(f"슈가모바일 {url.split('=')[-1]} {i+1}번째 카드 필수 항목 누락, 제외: {plan_name or text[:70]}")
                continue
            rows.append({
                "사업자": "슈가모바일",
                "요금제": plan_name,
                "통화 제공량": voice,
                "문자 제공량": sms,
                "데이터 제공량": data,
                "망구분": network,
                "LTE/5G 구분": "5G" if "5G" in text or "T005" in url or "T016" in url else "LTE",
                "월 요금": monthly_match.group(1).replace(",", "") if monthly_match else "",
                "할인 기간": months,
                "기간 이후 요금": later_match.group(1).replace(",", "") if later_match else "",
                "요금구분": "후불",
                "홈페이지": "홈페이지",
            })
        print(f"슈가모바일 {url.split('=')[-1]}: {cards.count()}개 카드 확인")
    print(f"슈가모바일 합계: {len(rows)}건")
    if not rows:
        raise RuntimeError("슈가모바일: 추출 가능한 요금제가 없습니다")
    return rows


def crawl_siwol(page):
    rows = []
    for url in type_pages(page, "시월모바일", SIWOL_URLS, ".rate_list .card_list_item"):
        cards = page.locator(".rate_list .card_list_item")
        before = len(rows)
        for i in range(cards.count()):
            card = cards.nth(i)

            def first(selector):
                loc = card.locator(selector)
                return clean(loc.first.inner_text()) if loc.count() else ""

            title = first(".title")
            network = first(".title .text_light_color")
            plan_name = clean(title.removeprefix(network)) if network else title
            data = normalize_units(first(".desc .ico_data"))
            voice = normalize_units(re.sub(r"^통화\s*", "", first(".desc .ico_voice")))
            sms = normalize_units(re.sub(r"^문자\s*", "", first(".desc .ico_mms")))
            monthly = num(first(".price > span"))
            later = first(".price .ref")
            match = re.search(r"(\d+)\s*개월\s*이후\s*([\d,]+)\s*원", later)
            if not plan_name or not monthly or not data or not voice or not sms or not network:
                print(f"시월모바일 {url.split('=')[-1]} {i+1}번째 카드 필수 항목 누락, 제외: {plan_name or title or '(제목 없음)'}")
                continue
            rows.append({
                "사업자": "시월모바일", "요금제": plan_name,
                "통화 제공량": voice, "문자 제공량": sms,
                "데이터 제공량": data, "망구분": network,
                "LTE/5G 구분": "5G" if "5G" in plan_name or "T005" in url else "LTE",
                "월 요금": monthly,
                "할인 기간": match.group(1) if match else "",
                "기간 이후 요금": match.group(2).replace(",", "") if match else "",
                "요금구분": "후불", "홈페이지": "홈페이지",
            })
        print(f"시월모바일 {url.split('=')[-1]}: {len(rows)-before}건 (카드 {cards.count()}개)")
    print(f"시월모바일 합계: {len(rows)}건")
    if not rows:
        raise RuntimeError("시월모바일: 추출 가능한 요금제가 없습니다")
    return rows


def kg_text(value):
    """상세 설명의 HTML을 공백 구분 텍스트로 변환한다."""
    return clean(html.unescape(re.sub(r"<[^>]+>", " ", value or "")))


def kg_allowance(value, unit):
    value = str(value or "").strip()
    if value == "-1":
        return "기본제공"
    if value in ("", "-"):
        return ""
    return normalize_units(f"{value}{unit}")


def kg_diagnostic_path():
    """현재 GitHub Actions 실행별 KG 진단 로그 경로를 반환한다."""
    stamp = os.environ.get("RUN_STAMP") or datetime.now().strftime("%Y%m%d_%H%M%S")
    run_id = os.environ.get("GITHUB_RUN_ID", "local")
    attempt = os.environ.get("GITHUB_RUN_ATTEMPT", "1")
    return Path(__file__).with_name(f"mvno_kg_diagnostics_{stamp}_{run_id}_{attempt}.jsonl")


def log_kg_diagnostic(plan_no, stage, error, summary=None, detail=None):
    """문제가 발생한 KG 요금제의 원본 응답과 오류를 JSONL 파일로 보존한다."""
    path = kg_diagnostic_path()
    record = {
        "timestamp": datetime.now().astimezone().isoformat(timespec="seconds"),
        "planNo": plan_no,
        "stage": stage,
        "error_type": type(error).__name__ if isinstance(error, Exception) else "Error",
        "error": str(error),
        "summary": summary,
        "detail": detail,
    }
    try:
        with path.open("a", encoding="utf-8") as file:
            file.write(json.dumps(record, ensure_ascii=False, default=str) + "\n")
        print(f"KG 진단 로그 저장: {path.name}")
    except Exception as log_error:
        # 진단 파일 저장 실패가 크롤링 전체를 중단시키지는 않게 한다.
        print(f"⚠️ KG 진단 로그 파일 저장 실패: {log_error}")
        print("KG 진단 정보:", json.dumps(record, ensure_ascii=False, default=str))


def kg_row(plan):
    description = kg_text(plan.get("contents"))
    lifetime = "할인기간 제한이 없는 평생 할인 요금제" in description
    period = re.search(r"기본료 할인 프로모션은\s*가입월\s*포함\s*(\d+)\s*개월간", description)
    sales = plan.get("saleList") or []
    if len(sales) != 1:
        raise ValueError(f"KG {plan.get('planNo')}: 할인 항목 {len(sales)}개 (가격 확인 필요)")
    sale = sales[0]
    basic = int(plan["basicAmount"])
    forever_discount = int(sale.get("ltSaleAmount") or 0)
    limited_discount = int(sale.get("prSaleAmount") or 0)
    if limited_discount and not period:
        raise ValueError(f"KG {plan.get('planNo')}: 기간 할인 문구를 찾지 못했습니다")
    if lifetime and period:
        raise ValueError(f"KG {plan.get('planNo')}: 평생/기간 할인 문구가 동시에 발견됨")
    monthly = basic - forever_discount - limited_discount
    after = basic - forever_discount
    if monthly < 0 or after < 0:
        raise ValueError(f"KG {plan.get('planNo')}: 할인 후 요금이 음수입니다")

    if plan.get("basicMonthDataInfinite") == 0:
        data = f"매일 {kg_allowance(plan.get('basicDayData'), plan.get('basicDayDataUnit') or 'GB')}"
    else:
        data = kg_allowance(plan.get("basicMonthData"), plan.get("basicMonthDataUnit") or "GB")
        data = f"월 {data}"
    if plan.get("exhaustion"):
        data += f" (소진시 {clean(plan['exhaustion'])})"

    network = {"LGT": "LG U+", "KT": "KT", "SKT": "SKT"}.get(plan.get("telco"), "")
    return {
        "사업자": "KG모바일", "요금제": clean(plan.get("planName")),
        "통화 제공량": kg_allowance(plan.get("basicVoice"), "분"),
        "문자 제공량": kg_allowance(plan.get("basicSms"), "건"),
        "데이터 제공량": normalize_units(data),
        "망구분": network,
        "LTE/5G 구분": "5G" if plan.get("network") == "5G" else "LTE",
        "월 요금": str(monthly),
        "할인 기간": period.group(1) if period and not lifetime else "",
        "기간 이후 요금": str(after) if period and not lifetime else "",
        "요금구분": "후불", "홈페이지": "홈페이지",
    }


def kg_browser_json(page, path):
    """Windows 인증서를 사용하는 Edge 탭에서 동일 출처 API를 호출한다."""
    result = page.evaluate("""async (path) => {
        const controller = new AbortController();
        const timer = setTimeout(() => controller.abort(), 30000);
        try {
            const response = await fetch(path, {
                credentials: 'same-origin', signal: controller.signal,
                headers: { 'Accept': 'application/json' }
            });
            if (!response.ok) throw new Error(`HTTP ${response.status}: ${path}`);
            return await response.json();
        } finally {
            clearTimeout(timer);
        }
    }""", path)
    if result.get("code") != 1:
        raise RuntimeError(f"KG API 응답 오류: {path}, {result.get('message')}")
    return result


def crawl_kg(page):
    # 목록 API 자체가 실패하면 호출부에서 KG 사업자만 제외하고 나머지 사업자는 계속 수집한다.
    # 개별 요금제 상세/API/가격 검증 오류는 해당 요금제만 제외하고 다음 요금제로 진행한다.
    page.goto(KG_URL, wait_until="domcontentloaded", timeout=60000)
    payload = kg_browser_json(
        page, "/api/product/plan?page=1&limit=-1&block=5&isUser=true&useFlag=Y"
    )
    entity = payload.get("entity") or {}
    plans = entity.get("list") or []
    expected = (entity.get("pageInfo") or {}).get("totalRow")
    if not plans or expected is None or len(plans) != int(expected):
        raise RuntimeError(f"KG 목록 건수 불일치: 조회 {len(plans)}, 전체 {expected}")

    print(f"KG모바일 목록: {len(plans)}건 (상세 페이지별 조회 시작)")
    rows = []
    failed = 0

    for index, summary in enumerate(plans, 1):
        plan_no = summary.get("planNo")
        detail = None
        stage = "상세 API 조회"
        try:
            if plan_no in (None, ""):
                raise ValueError("목록 항목에 planNo가 없습니다")

            detail_payload = kg_browser_json(page, f"/api/product/plan/{plan_no}")
            detail = detail_payload.get("entity")
            if not detail:
                raise RuntimeError(f"KG 상세 응답에 entity가 없습니다: {plan_no}")
            if str(detail.get("planNo")) != str(plan_no):
                raise RuntimeError(
                    f"KG 상세 요금제 번호 불일치: 목록={plan_no}, 상세={detail.get('planNo')}"
                )

            stage = "요금/할인 데이터 검증"
            row = kg_row(detail)
            rows.append(row)

        except Exception as exc:
            failed += 1
            log_kg_diagnostic(
                plan_no=plan_no,
                stage=stage,
                error=exc,
                summary=summary,
                detail=detail,
            )
            print(
                f"⚠️ KG모바일 {index}/{len(plans)} 요금제 제외: "
                f"planNo={plan_no}, {type(exc).__name__}: {exc}"
            )
            # 가격을 안전하게 계산할 수 없는 요금제는 잘못된 가격으로 저장하지 않고 건너뛴다.
            continue

        if index % 15 == 0 or index == len(plans):
            print(
                f"KG모바일 진행: {index}/{len(plans)}건 확인, "
                f"정상 {len(rows)}건 / 제외 {failed}건"
            )

    print(f"KG모바일 상세 추출 완료: 정상 {len(rows)}건, 제외 {failed}건")
    if failed:
        COLLECTION_FAILURES["KG모바일"] = f"상세 검증 실패 {failed}/{len(plans)}건"
        print(f"⚠️ 제외된 KG 요금제의 상세 진단은 {kg_diagnostic_path().name} 파일에 저장했습니다.")
    return rows


def eyagi_rows(payload):
    if payload.get("result") != "SUCCESS":
        raise RuntimeError(f"이야기모바일 목록 응답 오류: {payload.get('result')}")
    data = payload.get("data") or {}
    count = int(payload.get("num") or 0)
    required = ("comm_name", "pay_type", "mno_gubun", "is_5g_yn",
                "free_data_str", "add_data", "qos", "call_str", "sms_str",
                "selling_price", "terms", "restoration_fee")
    if count == 0 or any(len(data.get(key) or []) != count for key in required):
        raise RuntimeError("이야기모바일 목록 필드 또는 전체 건수가 일치하지 않습니다")

    rows = []
    for i in range(count):
        # 사이트 응답의 1=선불, 2=후불. 선불과 유형 미지정은 제외한다.
        if str(data["pay_type"][i]) != "2":
            continue
        plan_name = clean(data["comm_name"][i])
        amount = num(str(data["selling_price"][i]))
        base_data = clean(data["free_data_str"][i])
        extra = clean(data["add_data"][i])
        qos = clean(str(data["qos"][i] or ""))
        data_parts = [base_data]
        if extra:
            data_parts.append(extra)
        allowance = "월 " + " + ".join(part for part in data_parts if part)
        if qos and qos not in ("999", "0"):
            allowance += f" (소진시 {qos}Mbps)" if qos.isdigit() else f" (소진시 {qos})"
        term = clean(str(data["terms"][i] or ""))
        after = num(str(data["restoration_fee"][i] or "")) if term not in ("", "99") else ""
        if not plan_name or not amount or not base_data or (term not in ("", "99") and not after):
            raise RuntimeError(f"이야기모바일 {i + 1}번째 요금제 필수 값 누락: {plan_name}")
        network = {"lgt": "LG U+", "skt": "SKT", "kt": "KT"}.get(
            str(data["mno_gubun"][i]).lower(), "")
        rows.append({
            "사업자": "큰사람", "요금제": plan_name,
            "통화 제공량": normalize_units(clean(data["call_str"][i])),
            "문자 제공량": normalize_units(clean(data["sms_str"][i])),
            "데이터 제공량": normalize_units(allowance),
            "망구분": network,
            "LTE/5G 구분": "5G" if clean(data["is_5g_yn"][i]).upper() == "5G" else "LTE",
            "월 요금": amount,
            "할인 기간": term if term not in ("", "99") else "",
            "기간 이후 요금": after,
            "요금구분": "후불", "홈페이지": "홈페이지",
        })
    return rows


def crawl_eyagi(page):
    failures = []
    for attempt in range(1, 4):
        try:
            page.goto(EYAGI_URL, wait_until="domcontentloaded", timeout=60000)
            payload = page.evaluate("""async () => {
        const form = new URLSearchParams({page_seq: '2', mode: 'comm_list_view'});
        const controller = new AbortController();
        const timer = setTimeout(() => controller.abort(), 60000);
        try {
            const response = await fetch('/shop/plan/json_proc.php', {
                method: 'POST', credentials: 'same-origin',
                headers: {'Content-Type': 'application/x-www-form-urlencoded'},
                body: form.toString(), signal: controller.signal
            });
            if (!response.ok) throw new Error(`HTTP ${response.status}`);
            return await response.json();
        } finally { clearTimeout(timer); }
    }""")
            break
        except (PlaywrightError, PlaywrightTimeoutError) as exc:
            failures.append(f"{attempt}차: {str(exc).splitlines()[0]}")
            print(f"큰사람 접속/목록 요청 재시도 {attempt}/3: {failures[-1]}")
            if attempt < 3:
                page.wait_for_timeout(1500 * attempt)
    else:
        raise RuntimeError("큰사람 접속/목록 요청 3회 실패: " + "; ".join(failures))
    rows = eyagi_rows(payload)
    print(f"큰사람: 후불 {len(rows)}건 (전체 {payload['num']}건)")
    return rows


def eyes_card(card):
    def first(selector):
        loc = card.locator(selector)
        return clean(loc.first.inner_text()) if loc.count() else ""

    name = first(".mid > div:first-child > p.body_medium.sb")
    data = first(".plan_tit")
    info = card.locator(".plan_info > p")
    voice = clean(info.nth(0).inner_text()) if info.count() > 0 else ""
    sms = clean(info.nth(1).inner_text()) if info.count() > 1 else ""
    network_label = first(".label_group .badge.skt, .label_group .badge.kt, .label_group .badge.lg")
    network = {"LGU+": "LG U+", "SKT": "SKT", "KT": "KT"}.get(network_label.upper(), "")
    monthly = num(first(".price .current_p"))
    period_text = first(".price .period")
    months = re.search(r"(?:첫\s*)?(\d+)\s*개월", period_text)
    period = months.group(1) if months else ""
    after = ""
    tooltip = card.locator(".price .tooltip_btn[data-discount]")
    if tooltip.count():
        stages = json.loads(tooltip.first.get_attribute("data-discount"))
        if period:
            if len(stages) < 2 or not isinstance(stages[1].get("price"), (int, float)):
                raise RuntimeError(f"아이즈모바일 {name}: 할인 이후 요금 단계 누락")
            after = str(int(stages[1]["price"]))
    if period and not after:
        after = num(first(".price .org_p"))
    if not name or not data or not monthly or not network or info.count() < 2 or (period and not after):
        raise RuntimeError(f"아이즈모바일 카드 필수 값 누락: {name} / {data} / {network}")
    if re.search(r"선불|prepaid", name, re.I):
        return None
    # 요금제명의 5G 또는 상세 URL 분류 코드가 명시된 경우를 사용한다.
    tech = "5G" if re.search(r"5G", name, re.I) or "/C05" in (card.get_attribute("href") or "") else "LTE"
    return {
        "사업자": "아이즈비전", "요금제": name,
        "통화 제공량": normalize_units(voice), "문자 제공량": normalize_units(sms),
        "데이터 제공량": normalize_units("월 " + re.sub(r"^월\s*", "", data)),
        "망구분": network, "LTE/5G 구분": tech,
        "월 요금": monthly, "할인 기간": period, "기간 이후 요금": after,
        "요금구분": "후불", "홈페이지": "홈페이지",
    }


def crawl_eyes(page, output_rows):
    page.goto(EYES_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_selector(".plancard_list a.plan_card.full", timeout=45000)
    expected = num(page.locator(".filter_apply_box .tot_cnt").first.inner_text())
    if not expected:
        raise RuntimeError("아이즈비전 전체 요금제 수를 읽지 못했습니다")
    total_pages = (int(expected) + 19) // 20
    seen, count = set(), 0
    for page_no in range(1, total_pages + 1):
        if page_no > 1:
            # 목록 API가 늦게 응답할 수 있어 같은 페이지를 다시 연다.
            # 최종 건수 검증은 유지하여 누락된 페이지가 정상 이력에 들어가지 않게 한다.
            errors = []
            for attempt in range(1, 4):
                try:
                    page.goto(f"https://www.eyes.co.kr//payplan/all_plan//?&page={page_no}",
                              wait_until="domcontentloaded", timeout=60000)
                    page.wait_for_selector(".plancard_list a.plan_card.full", timeout=45000)
                    active_page = clean(page.locator(".list_footer.paging button.pagenation.active").first.inner_text())
                    if active_page != str(page_no):
                        raise RuntimeError(f"요청 {page_no}페이지, 실제 표시 {active_page}페이지")
                    break
                except Exception as exc:
                    errors.append(f"{attempt}차: {str(exc).splitlines()[0]}")
                    print(f"아이즈비전 {page_no}페이지 로딩 재시도 {attempt}/3: {errors[-1]}")
                    if attempt < 3:
                        # 목록 API 응답 지연이 풀릴 시간을 주고 다음 시도를 한다.
                        page.wait_for_timeout(5000 * attempt)
            else:
                raise RuntimeError(
                    f"아이즈비전 {page_no}/{total_pages}페이지 로딩 실패 "
                    f"(화면 전체 {expected}건): {'; '.join(errors)}"
                )
        active = clean(page.locator(".list_footer.paging button.pagenation.active").first.inner_text())
        if active != str(page_no):
            raise RuntimeError(f"아이즈비전 요청 {page_no}페이지, 실제 표시 {active}페이지")
        cards = page.locator(".plancard_list a.plan_card.full")
        first_href = cards.first.get_attribute("href")
        if first_href in seen:
            raise RuntimeError(f"아이즈비전 {page_no}페이지: 동일한 첫 요금제 반복")
        seen.add(first_href)
        page_rows = [row for card in cards.all() if (row := eyes_card(card)) is not None]
        if not page_rows:
            raise RuntimeError(f"아이즈비전 {page_no}페이지: 후불 요금제 행 없음")
        output_rows.extend(page_rows)
        count += len(page_rows)
        print(f"아이즈비전 {page_no}페이지: {len(page_rows)}건 (누적 {count}건)")
    if expected and count != int(expected):
        raise RuntimeError(f"아이즈비전 건수 불일치: 수집 {count}건 / 화면 전체 {expected}건")
    print(f"아이즈비전 합계: {count}건")


def chance_rows(payload):
    if payload.get("RESULT") != "Y" or not isinstance(payload.get("DATA"), list):
        raise RuntimeError(f"찬스모바일 목록 응답 오류: {payload.get('RESULTMSG')}")
    plans = payload["DATA"]
    if not plans:
        raise RuntimeError("찬스모바일 목록이 비어 있습니다")
    rows = []
    for i, plan in enumerate(plans, 1):
        name = clean(plan.get("GDNM"))
        if re.search(r"선불|prepaid", name, re.I):
            continue
        period = num(clean(plan.get("LIMPERIOD")))
        base = num(str(plan.get("TT_AMT") or ""))
        discount = num(str(plan.get("DISCOUNT") or ""))
        monthly = discount if discount != "0" else base
        later = num(str(plan.get("ORGCHARGE") or "")) if period else ""
        network = {"LGU+": "LG U+", "KT": "KT", "SKT": "SKT"}.get(clean(plan.get("MNO_CD")).upper(), "")
        tech = clean(plan.get("NETDIV")).upper()
        base_data = clean(plan.get("DATAAMOUNT"))
        if not name or not base or monthly == "" or not base_data or not network or tech not in ("LTE", "5G") or (period and not later):
            raise RuntimeError(f"찬스모바일 {i}번째 요금제 필수 값 누락: {name}")
        data = base_data + clean(plan.get("ADD_DATA"))
        if clean(plan.get("QOSFG")) == "1":
            qos = clean(plan.get("QOSAMT"))
            if qos and qos != "0":
                data += f" (소진시 {qos.lstrip('+ ').strip()})"
        if clean(plan.get("BLOCKYN")) == "Y":
            data += " (소진후 데이터 차단)"
        voice = clean(plan.get("VOICEAMOUNT"))
        extra = clean(plan.get("VOICE_ADD_AMT"))
        if extra and extra != "0":
            voice += f" (부가 음성 {extra}분)"
        rows.append({
            "사업자": "찬스모바일", "요금제": name,
            "통화 제공량": normalize_units(voice),
            "문자 제공량": normalize_units(clean(plan.get("LETTERAMOUNT"))),
            "데이터 제공량": normalize_units("월 " + data),
            "망구분": network, "LTE/5G 구분": tech,
            "월 요금": monthly, "할인 기간": period, "기간 이후 요금": later,
            "요금구분": "후불", "홈페이지": "홈페이지",
        })
    return rows


def crawl_chance(page):
    page.goto(CHANCE_URL, wait_until="domcontentloaded", timeout=60000)
    # 페이지 자체에서 사용하는 AjaxPhone_plan.aspx의 type 02(전체 목록) 요청.
    payload = page.evaluate("""async () => {
        const order = document.querySelector('#selOrder')?.value || '';
        const [order_type = '', order_align = ''] = order.split('_');
        const body = JSON.stringify({
            header: [{type: '02'}],
            body: [{seq: '', order_type, order_align}]
        });
        const response = await fetch('/common/component/plan/AjaxPhone_plan.aspx', {
            method: 'POST', credentials: 'same-origin',
            headers: {'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8',
                      'X-Requested-With': 'XMLHttpRequest'},
            body
        });
        if (!response.ok) throw new Error(`찬스모바일 HTTP ${response.status}`);
        return await response.json();
    }""")
    rows = chance_rows(payload)
    print(f"찬스모바일: {len(rows)}건 (전체 {len(payload['DATA'])}건)")
    return rows


def mona_card(card):
    def first(selector):
        loc = card.locator(selector)
        return clean(loc.first.inner_text()) if loc.count() else ""

    name = first(".pb-plan-item_name")
    if re.search(r"선불|prepaid", name, re.I):
        return None
    tech = card.locator(".netdiv")
    tech_value = clean(tech.first.get_attribute("data-value")) if tech.count() else ""
    data = first(".pb-plan-data_name.data")
    voice = first(".pb-plan-data_name.voice")
    sms = first(".pb-plan-data_name.letter")
    price = card.locator(".discount")
    monthly = num(price.first.get_attribute("data-value") or price.first.inner_text()) if price.count() else ""
    period = card.locator(".event-period")
    period_label = first(".event-period")
    period_value = num(period.first.get_attribute("data-value") or period_label) if period.count() and re.search(r"\d+\s*개월", period_label) else ""
    later = num(first(".pb-is-linethrough")) if period_value else ""
    if not name or not data or not voice or not sms or not monthly or tech_value not in ("LTE", "5G") or (period_value and not later):
        raise RuntimeError(f"코나아이 요금제 필수 값 누락: {name}")
    return {
        "사업자": "코나아이", "요금제": name,
        "통화 제공량": normalize_units(voice), "문자 제공량": normalize_units(sms),
        "데이터 제공량": normalize_units("월 " + re.sub(r"^월\s*", "", data)),
        "망구분": "LG U+", "LTE/5G 구분": tech_value,
        "월 요금": monthly, "할인 기간": period_value, "기간 이후 요금": later,
        "요금구분": "후불", "홈페이지": "홈페이지",
    }


def crawl_mona(page):
    for attempt in range(1, 4):
        try:
            page.goto(MONA_URL, wait_until="domcontentloaded", timeout=60000)
            break
        except PlaywrightError as exc:
            # 연결 초기화/시간 초과는 러너나 사이트의 일시적인 접속 문제일 수 있다.
            transient = any(code in str(exc) for code in (
                "ERR_CONNECTION_RESET", "ERR_CONNECTION_TIMED_OUT", "ERR_TIMED_OUT",
                "ERR_NETWORK_CHANGED", "Timeout 60000ms exceeded",
            ))
            if not transient or attempt == 3:
                raise
            print(f"코나아이 접속 실패 ({attempt}/3): 잠시 후 재시도")
            page.wait_for_timeout(4000 * attempt)
    page.wait_for_function("document.querySelectorAll('.pb-plan-select_list > li.pb-plan-item').length > 0", timeout=45000)
    cards = page.locator(".pb-plan-select_list > li.pb-plan-item")
    displayed = num(page.locator("#totalCnt").inner_text())
    if not displayed or cards.count() != int(displayed):
        raise RuntimeError(f"코나아이 목록 수 불일치: 카드 {cards.count()} / 화면 {displayed}")
    rows = [row for card in cards.all() if (row := mona_card(card)) is not None]
    print(f"코나아이: 후불 {len(rows)}건 (전체 {displayed}건)")
    return rows


def crawl_toss(page):
    """토스모바일 공식 목록의 세 망을 조회한다. 평생 할인은 이후 가격을 비운다."""
    rows = []
    for network, url in TOSS_URLS.items():
        page.goto(url, wait_until="domcontentloaded", timeout=60000)
        selector = "div.plan_item[id^='plan_code_']"
        page.wait_for_selector(selector, timeout=45000)
        page.wait_for_timeout(1000)
        cards = page.locator(selector)
        count = cards.count()
        if not count:
            raise RuntimeError(f"토스모바일 {network}: 요금제 카드가 없습니다")
        page_rows = []
        for i in range(count):
            card = cards.nth(i)
            title = clean(card.locator(":scope > div:first-child > span:first-child").inner_text())
            period_loc = card.locator("[id$='_discountPeriod']")
            period_text = clean(period_loc.first.inner_text()) if period_loc.count() else ""
            period_match = re.fullmatch(r"(\d+)\s*개월\s*동안", period_text)
            if period_text and not period_match and period_text != "평생":
                raise RuntimeError(f"토스모바일 {network} 할인 기간 형식 변경: {title} / {period_text}")
            months = period_match.group(1) if period_match else ""
            monthly_loc = card.locator("[id$='_currentMonthlyFee']")
            later_loc = card.locator("[id$='_originalMonthlyFee']")
            monthly = num(monthly_loc.first.inner_text()) if monthly_loc.count() else ""
            later = num(later_loc.first.inner_text()) if later_loc.count() and months else ""
            specs = [clean(s) for s in card.locator(":scope > div:last-child > span").all_inner_texts()]
            if len(specs) != 3:
                raise RuntimeError(f"토스모바일 {network} 제공량 구조 변경: {title} / {specs}")
            tech, data, allowance = specs
            if re.search(r"통화\s*[·/]\s*문자\s*무제한", allowance):
                voice = sms = "기본제공"
            else:
                voice_match = re.search(r"통화\s*([\d,]+\s*분|기본제공|무제한)", allowance)
                sms_match = re.search(r"문자\s*([\d,]+\s*건|기본제공|무제한)", allowance)
                voice = normalize_units(voice_match.group(1)) if voice_match else ""
                sms = normalize_units(sms_match.group(1)) if sms_match else ""
            if not title or not monthly or tech not in ("LTE", "5G") or not data or not voice or not sms or (months and not later):
                raise RuntimeError(f"토스모바일 {network} 필수 항목 누락: {title}")
            page_rows.append({
                "사업자": "토스모바일", "요금제": title,
                "통화 제공량": voice, "문자 제공량": sms,
                "데이터 제공량": normalize_units("월 " + re.sub(r"^월\s*", "", data)),
                "망구분": network, "LTE/5G 구분": tech,
                "월 요금": monthly, "할인 기간": months, "기간 이후 요금": later,
                "요금구분": "후불", "홈페이지": "홈페이지",
            })
        rows.extend(page_rows)
        print(f"토스모바일 {network}: {len(page_rows)}건")
    print(f"토스모바일 합계: {len(rows)}건")
    return rows


def amobile_allowance(value, unit):
    value = clean(value)
    if value in ("기본", "기본제공", "무제한"):
        return "기본제공"
    if re.fullmatch(r"[\d,]+", value):
        return value.replace(",", "") + unit
    return normalize_units(value)


def crawl_amobile(page):
    """에넥스텔레콤 A모바일 전체보기 목록. N개월차부터 = N-1개월 할인."""
    page.goto(AMOBILE_URL, wait_until="domcontentloaded", timeout=60000)
    selector = ".plan-list > .plan-area"
    page.wait_for_selector(selector, timeout=45000)
    cards = page.locator(selector)
    displayed = cards.count()
    rows = []
    for i in range(displayed):
        card = cards.nth(i)
        def first(css):
            loc = card.locator(css)
            return clean(loc.first.inner_text()) if loc.count() else ""

        title = first(".plan-name")
        if re.search(r"선불|prepaid", title, re.I):
            continue
        badges = card.locator(".plan-head-content > span")
        network = clean(badges.nth(0).inner_text()) if badges.count() else ""
        tech = clean(badges.nth(1).inner_text()) if badges.count() > 1 else ""
        data = normalize_units(first(".basic-data") + first(".keep-data"))
        voice = amobile_allowance(first(".add-call-text"), "분")
        sms = amobile_allowance(first(".add-message-text"), "건")
        monthly = num(first(".real-price"))
        after_text = first(".period-text-price")
        after_match = re.search(r"(\d+)\s*개월차\s*부터\s*([\d,]+)\s*원", after_text)
        period = str(int(after_match.group(1)) - 1) if after_match else ""
        after = after_match.group(2).replace(",", "") if after_match else ""
        if after_text and (not after_match or int(after_match.group(1)) < 2):
            raise RuntimeError(f"에넥스텔레콤 할인 형식 확인 필요: {title} / {after_text}")
        if not title or network not in ("SKT", "KT", "LG U+") or tech not in ("LTE", "5G") or not data or not voice or not sms or not monthly:
            print(f"에넥스텔레콤 {i+1}번째 카드 제공량 누락, 제외: {title or '(제목 없음)'}")
            continue
        rows.append({
            "사업자": "에넥스텔레콤", "요금제": title,
            "통화 제공량": voice, "문자 제공량": sms,
            "데이터 제공량": normalize_units("월 " + re.sub(r"^월\s*", "", data)),
            "망구분": network, "LTE/5G 구분": tech,
            "월 요금": monthly, "할인 기간": period, "기간 이후 요금": after,
            "요금구분": "후불", "홈페이지": "홈페이지",
        })
    if not rows:
        raise RuntimeError("에넥스텔레콤: 추출 가능한 요금제가 없습니다")
    print(f"에넥스텔레콤: {len(rows)}건 (전체 카드 {displayed}개)")
    return rows


def joytel_pages(page):
    """요금제 있는 코드만 반환. 빈 페이지와 삭제 페이지는 정상 건너뜀."""
    seen = set()
    for code in TYPE_CODES:
        url = f"https://www.joytel.co.kr/rate_plan.do?type={code}"
        for attempt in range(1, 4):
            try:
                response = page.goto(url, wait_until="domcontentloaded", timeout=30000)
                status = response.status if response else 0
                if status in (404, 410):
                    print(f"조이텔 {code}: 없는 페이지, 건너뜀 (HTTP {status})")
                    break
                if status != 200:
                    raise RuntimeError(f"HTTP {status}")
                try:
                    page.wait_for_selector("#postLTE .card_list_item .title", timeout=8000)
                except PlaywrightTimeoutError:
                    pass
                cards = page.locator("#postLTE .card_list_item")
                names = [clean(card.locator(".title").first.inner_text())
                         for card in cards.all() if card.locator(".title").count()]
                if not any(names):
                    print(f"조이텔 {code}: 요금제 없음, 건너뜀")
                    break
                fingerprint = tuple(clean(card.inner_text()) for card in cards.all())
                if fingerprint in seen:
                    print(f"조이텔 {code}: 동일 목록, 건너뜀")
                    break
                seen.add(fingerprint)
                yield url
                break
            except (PlaywrightError, RuntimeError) as exc:
                if attempt < 3:
                    print(f"조이텔 {code}: 접속 재시도 {attempt}/3")
                    page.wait_for_timeout(1000 * attempt)
                else:
                    message = f"{code}: {str(exc).splitlines()[0]}"
                    COLLECTION_FAILURES["조이텔"] = COLLECTION_FAILURES.get("조이텔", "") + message + "; "
                    print(f"⚠️ 조이텔 {code}: 접속 실패, 다음 코드로 진행")


def crawl_joytel(page):
    rows = []
    for url in joytel_pages(page):
        cards = page.locator("#postLTE .card_list_item")
        page_rows = []
        for i in range(cards.count()):
            card = cards.nth(i)
            def first(selector):
                loc = card.locator(selector)
                return clean(loc.first.inner_text()) if loc.count() else ""

            name = first(".title")
            if not name or re.search(r"선불|prepaid", name, re.I):
                continue
            network_text = first(".badge_wrap > .badge:first-child").upper()
            network = {"LGU+": "LG U+", "KT": "KT", "SKT": "SKT"}.get(network_text, "")
            badges = first(".badge_wrap")
            desc = card.locator(".detail .desc > li")
            data = clean(desc.nth(0).inner_text()) if desc.count() > 0 else ""
            voice = clean(desc.nth(1).inner_text()) if desc.count() > 1 else ""
            sms = clean(desc.nth(2).inner_text()) if desc.count() > 2 else ""
            voice = re.sub(r"^통화\s*", "", voice)
            sms = re.sub(r"^문자\s*", "", sms)
            price = card.locator(".price")
            monthly = num(clean(price.first.evaluate("el => Array.from(el.childNodes).filter(n => n.nodeType === 3).map(n => n.textContent).join(' ')"))) if price.count() else ""
            later_text = first(".price .ref")
            discount = re.search(r"(\d+)\s*개월\s*(차부터|이후|후)\s*([\d,]+)\s*원", later_text)
            period = int(discount.group(1)) - (1 if discount.group(2) == "차부터" else 0) if discount else ""
            if not name or not network or not data or not voice or not sms or monthly == "" or (later_text and not discount and "평생" not in later_text):
                message = f"{url.split('=')[-1]} {i+1}번째 카드 필수 항목 누락: {name}"
                COLLECTION_FAILURES["조이텔"] = COLLECTION_FAILURES.get("조이텔", "") + message + "; "
                print(f"⚠️ 조이텔 {message}, 해당 카드만 건너뜀")
                continue
            page_rows.append({
                "사업자": "조이텔", "요금제": name,
                "통화 제공량": normalize_units(voice),
                "문자 제공량": normalize_units(sms),
                "데이터 제공량": normalize_units("월 " + re.sub(r"^월\s*", "", data)),
                "망구분": network,
                "LTE/5G 구분": "5G" if "5G" in badges or re.search(r"(?<!\w)5G(?!\w)", name, re.I) else "LTE",
                "월 요금": monthly,
                "할인 기간": period,
                "기간 이후 요금": discount.group(3).replace(",", "") if discount else "",
                "요금구분": "후불", "홈페이지": "홈페이지",
            })
        rows.extend(page_rows)
        print(f"조이텔 {url.split('=')[-1]}: {len(page_rows)}건")
    print(f"조이텔 합계: {len(rows)}건")
    if not rows:
        raise RuntimeError("조이텔: 추출 가능한 요금제가 없습니다")
    return rows


def crawl_ajd(page):
    rows = []
    for url in type_pages(page, "아정당", AJD_URLS, "#postLTE .card_list_item"):
        cards = page.locator("#postLTE .card_list_item")
        page_rows = []
        for i in range(cards.count()):
            card = cards.nth(i)
            def first(selector):
                loc = card.locator(selector)
                return clean(loc.first.inner_text()) if loc.count() else ""

            name = first(".title")
            if re.search(r"선불|prepaid", name, re.I):
                continue
            network_text = first(".badge_wrap > .badge:first-child").upper()
            network = {"LGU+": "LG U+", "KT": "KT", "SKT": "SKT"}.get(network_text, "")
            badges = first(".badge_wrap")
            desc = card.locator(".detail .desc > li")
            data = clean(desc.nth(0).inner_text()) if desc.count() > 0 else ""
            voice = clean(desc.nth(1).inner_text()) if desc.count() > 1 else ""
            sms = clean(desc.nth(2).inner_text()) if desc.count() > 2 else ""
            voice = re.sub(r"^통화\s*", "", voice)
            sms = re.sub(r"^문자\s*", "", sms)
            price = card.locator(".price")
            monthly = num(clean(price.first.evaluate("el => Array.from(el.childNodes).filter(n => n.nodeType === 3).map(n => n.textContent).join(' ')"))) if price.count() else ""
            later_text = first(".price .ref")
            discount = re.search(r"(\d+)\s*개월\s*이후\s*([\d,]+)\s*원", later_text)
            if not name or not network or not data or not voice or not sms or monthly == "" or (later_text and not discount):
                print(f"아정당 {url.split('=')[-1]} {i+1}번째 카드 필수 항목 누락, 제외: {name or '(제목 없음)'}")
                continue
            page_rows.append({
                "사업자": "아정당", "요금제": name,
                "통화 제공량": normalize_units(voice),
                "문자 제공량": normalize_units(sms),
                "데이터 제공량": normalize_units("월 " + re.sub(r"^월\s*", "", data)),
                "망구분": network,
                "LTE/5G 구분": "5G" if "5G" in badges or re.search(r"(?<!\w)5G(?!\w)", name, re.I) else "LTE",
                "월 요금": monthly,
                "할인 기간": discount.group(1) if discount else "",
                "기간 이후 요금": discount.group(2).replace(",", "") if discount else "",
                "요금구분": "후불", "홈페이지": "홈페이지",
            })
        rows.extend(page_rows)
        print(f"아정당 {url.split('=')[-1]}: {len(page_rows)}건")
    print(f"아정당 합계: {len(rows)}건")
    if not rows:
        raise RuntimeError("아정당: 추출 가능한 요금제가 없습니다")
    return rows


def ins_detail_prices(page, links):
    """목록에 없는 할인 종료 가격을 같은 출처의 상세 HTML에서 조회."""
    return page.evaluate("""async (links) => {
        const results = [];
        for (let i = 0; i < links.length; i += 5) {
            const batch = links.slice(i, i + 5);
            const values = await Promise.all(batch.map(async (href) => {
                const controller = new AbortController();
                const timer = setTimeout(() => controller.abort(), 20000);
                try {
                    const r = await fetch(href, {credentials: 'same-origin', signal: controller.signal});
                    if (!r.ok) throw new Error(`HTTP ${r.status}: ${href}`);
                    const doc = new DOMParser().parseFromString(await r.text(), 'text/html');
                    const label = doc.querySelector('.rate_info .price .ref')?.textContent?.trim() || '';
                    if (!doc.querySelector('.rate_info .header')) throw new Error(`상세 페이지 누락: ${href}`);
                    return label;
                } finally { clearTimeout(timer); }
            }));
            results.push(...values);
        }
        return results;
    }""", links)


def crawl_ins(page, output_rows):
    total = 0
    for url in type_pages(page, "인스모바일", INS_URLS, "#postLTE .card_list_item"):
        cards = page.locator("#postLTE .card_list_item")
        page_rows, detail_links, detail_indices = [], [], []
        for i in range(cards.count()):
            card = cards.nth(i)
            def first(selector):
                loc = card.locator(selector)
                return clean(loc.first.inner_text()) if loc.count() else ""

            title = first(".title")
            if re.search(r"선불|prepaid", title, re.I):
                continue
            network_label = first(".title .text_light_color")
            network = {"LGU+": "LG U+", "KT": "KT", "SKT": "SKT"}.get(network_label.upper(), "")
            name = clean(title.removeprefix(network_label)) if network_label else title
            badges = first(".badge_wrap")
            months = re.search(r"(\d+)\s*개월\s*할인", badges)
            period = months.group(1) if months else ""
            desc = card.locator(".detail .desc > li")
            data = clean(desc.nth(0).inner_text()) if desc.count() > 0 else ""
            voice = re.sub(r"^통화\s*", "", clean(desc.nth(1).inner_text())) if desc.count() > 1 else ""
            sms = re.sub(r"^문자\s*", "", clean(desc.nth(2).inner_text())) if desc.count() > 2 else ""
            monthly = num(first(".price"))
            if not name or not network or not data or not voice or not sms or monthly == "" or (not period and "평생" not in badges):
                print(f"인스모바일 {url.split('=')[-1]} {i+1}번째 카드 필수 항목 누락, 제외: {name or '(제목 없음)'}")
                continue
            row = {
                "사업자": "인스모바일", "요금제": name,
                "통화 제공량": normalize_units(voice), "문자 제공량": normalize_units(sms),
                "데이터 제공량": normalize_units("월 " + re.sub(r"^월\s*", "", data)),
                "망구분": network,
                "LTE/5G 구분": "5G" if "5G" in badges or "(5G)" in name else "LTE",
                "월 요금": monthly, "할인 기간": period, "기간 이후 요금": "",
                "요금구분": "후불", "홈페이지": "홈페이지",
            }
            if period:
                detail_link = card.locator("a.card_rate_link")
                link = detail_link.first.get_attribute("href") if detail_link.count() else ""
                if not link:
                    print(f"인스모바일 {url.split('=')[-1]} 상세 링크 누락, 제외: {name}")
                    continue
                detail_links.append(link)
                detail_indices.append(len(page_rows))
            page_rows.append(row)
        labels = ins_detail_prices(page, detail_links) if detail_links else []
        if len(labels) != len(detail_links):
            raise RuntimeError(f"인스모바일 {url.split('=')[-1]} 상세 조회 건수 불일치")
        invalid_indices = set()
        for index, label in zip(detail_indices, labels):
            m = re.search(r"(\d+)\s*개월\s*이후\s*([\d,]+)\s*원", label)
            if not m or m.group(1) != page_rows[index]["할인 기간"]:
                print(f"인스모바일 {url.split('=')[-1]} 할인 요금 확인 실패, 제외: {page_rows[index]['요금제']} / {label}")
                invalid_indices.add(index)
                continue
            page_rows[index]["기간 이후 요금"] = m.group(2).replace(",", "")
        page_rows = [row for index, row in enumerate(page_rows) if index not in invalid_indices]
        output_rows.extend(page_rows)
        total += len(page_rows)
        print(f"인스모바일 {url.split('=')[-1]}: {len(page_rows)}건 (누적 {total}건)")
    if not total:
        raise RuntimeError("인스모바일: 추출 가능한 요금제가 없습니다")
    print(f"인스모바일 합계: {total}건")


def tplus_card(card):
    def first(selector):
        loc = card.locator(selector)
        return clean(loc.first.inner_text()) if loc.count() else ""

    name = first(".cardBody .titleArea h4.title")
    if re.search(r"선불|prepaid", name, re.I):
        return None
    network_text = first(".cardHead .badgeArea i.badge:first-child").upper()
    network = {"LGU+": "LG U+", "KT": "KT", "SKT": "SKT"}.get(network_text, "")
    badge = first(".cardHead .badgeArea i.badge.custom")
    months = re.search(r"(\d+)\s*개월", badge)
    period = months.group(1) if months else ""
    data = first(".rateFoot .descArea p.desc20px700")
    voice = first(".rateFoot .descArea .ico.call")
    sms = first(".rateFoot .descArea .ico.message")
    monthly = num(first(".amountArea .textPoint"))
    # 접힌 혜택 설명은 inner_text()가 빈 문자열일 수 있다. 항상 표시되는 취소선 기본료를 사용한다.
    later = num(first(".amountArea .throthDesc")) if period else ""
    if period and later == "":
        raise RuntimeError(f"KCT 할인 이후 요금 확인 실패: {name}")
    if not name or not network or not data or not voice or not sms or monthly == "" or (not period and "평생" not in badge):
        raise RuntimeError(f"KCT 요금제 필수 값 누락: {name}")
    # '매일5G'와 같은 데이터 제공량 표기는 5G 통신망을 뜻하지 않는다.
    tech = "5G" if re.match(r"^5G(?:\s|_)", name, re.I) else "LTE"
    return {
        "사업자": "KCT", "요금제": name,
        "통화 제공량": normalize_units(voice), "문자 제공량": normalize_units(sms),
        "데이터 제공량": normalize_units("월 " + re.sub(r"^월\s*", "", data)),
        "망구분": network, "LTE/5G 구분": tech,
        "월 요금": monthly, "할인 기간": period,
        "기간 이후 요금": later,
        "요금구분": "후불", "홈페이지": "홈페이지",
    }


def _crawl_tplus_page(page):
    page.goto(TPLUS_URL, wait_until="domcontentloaded", timeout=60000)
    page.wait_for_selector("#result_area > .cardArea.accordionsType", timeout=45000)
    cards = page.locator("#result_area > .cardArea.accordionsType")
    total = num(page.locator("#moreTotal").inner_text())
    if not total:
        raise RuntimeError("KCT 전체 요금제 수를 읽지 못했습니다")
    for _ in range(40):
        count = cards.count()
        if count >= int(total):
            break
        more = page.locator("#board_paging button.moreView")
        if not more.count() or not more.is_visible():
            raise RuntimeError(f"KCT 더보기 버튼 없음: {count}/{total}건")
        more.click()
        page.wait_for_function(
            "old => document.querySelectorAll('#result_area > .cardArea.accordionsType').length > old",
            arg=count, timeout=20000)
        print(f"KCT 더보기: {cards.count()}/{total}건")
    if cards.count() != int(total):
        raise RuntimeError(f"KCT 전체 건수 불일치: 카드 {cards.count()} / 화면 {total}")
    rows = [row for card in cards.all() if (row := tplus_card(card)) is not None]
    print(f"KCT: 후불 {len(rows)}건 (화면 전체 {total}건)")
    return rows


def crawl_tplus(page):
    """티플러스 인증서 오류는 이 사이트 전용 컨텍스트에서만 허용합니다."""
    browser = page.context.browser
    if browser is None:
        raise RuntimeError("KCT 전용 브라우저 컨텍스트를 만들 수 없습니다")

    last_error = None
    for attempt in range(1, 4):
        context = browser.new_context(
            ignore_https_errors=True,
            locale="ko-KR",
            viewport={"width": 1440, "height": 1200},
        )
        try:
            tplus_page = context.new_page()
            rows = _crawl_tplus_page(tplus_page)
            return rows
        except (PlaywrightTimeoutError, PlaywrightError, RuntimeError) as exc:
            last_error = exc
            if attempt < 3:
                print(f"KCT 접속/목록 로딩 재시도 {attempt}/3: {type(exc).__name__}: {exc}")
                time.sleep(3 * attempt)
        finally:
            context.close()

    raise RuntimeError(f"KCT 접속/목록 로딩 실패 (3회 시도): {last_error}")


def numeric(value):
    """빈칸은 None, 정수 금액/개월은 int로 비교한다."""
    if value is None or isinstance(value, bool):
        return None
    s = str(value).strip().replace(",", "").replace("원", "").replace("개월", "")
    return int(s) if re.fullmatch(r"\d+", s) else None


def plan_key(row):
    """가격 세 칸(H:I:J)을 제외한 요금제 정체성."""
    def field(name):
        return clean(str(row.get(name) or ""))
    network = field("망구분").upper().replace(" ", "")
    return (field("사업자"), field("요금제"), network,
            field("LTE/5G 구분"), field("통화 제공량"),
            field("문자 제공량"), field("데이터 제공량"), field("요금구분"))


def price_key(row):
    return tuple(numeric(row.get(name)) for name in ("월 요금", "할인 기간", "기간 이후 요금"))


def compare_daily(previous, current):
    """동일 이름의 여러 요금제도 삭제하지 않고 정확히 일치하는 행부터 짝지음."""
    old_groups, new_groups = defaultdict(Counter), defaultdict(Counter)
    for row in previous:
        old_groups[plan_key(row)][price_key(row)] += 1
    for row in current:
        new_groups[plan_key(row)][price_key(row)] += 1
    changes = []
    for key in sorted(set(old_groups) | set(new_groups)):
        old, new = old_groups[key], new_groups[key]
        for price in set(old) & set(new):
            both = min(old[price], new[price])
            old[price] -= both
            new[price] -= both
        old_rest = sorted((p for p, qty in old.items() for _ in range(qty)), key=str)
        new_rest = sorted((p for p, qty in new.items() for _ in range(qty)), key=str)
        paired = min(len(old_rest), len(new_rest))
        for idx in range(paired):
            before, after = old_rest[idx], new_rest[idx]
            kind = ", ".join(label for i, label in enumerate(("월요금변경", "할인기간변경", "이후요금변경"))
                             if before[i] != after[i])
            changes.append((kind, *key[:2], key[2], key[3],
                            before[0], after[0], before[1], after[1], before[2], after[2]))
        for before in old_rest[paired:]:
            changes.append(("삭제", *key[:2], key[2], key[3], before[0], None, before[1], None, before[2], None))
        for after in new_rest[paired:]:
            changes.append(("추가", *key[:2], key[2], key[3], None, after[0], None, after[1], None, after[2]))
    return changes


def sheet_rows(path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if "부분수집" in book.sheetnames and "홈페이지" not in book.sheetnames:
            raise ValueError("부분수집 파일은 정상 보고서나 비교 기준으로 사용할 수 없습니다")
        sheet = book["홈페이지"] if "홈페이지" in book else book.active
        if tuple(sheet.cell(1, i).value for i in range(1, 13)) != tuple(COLUMNS):
            raise RuntimeError(f"{path}: 요금제 열 A:L 형식이 다릅니다")
        return [dict(zip(COLUMNS, values[:12])) for values in sheet.iter_rows(min_row=2, values_only=True)
                if values[0] is not None]
    finally:
        book.close()


def rule_for(row, rs):
    if clean(str(row.get("망구분") or "")).upper().replace(" ", "") not in ("LGU+", "LGT"):
        return ""
    period = numeric(row.get("할인 기간"))
    monthly = numeric(row.get("월 요금"))
    if rs:
        return "RS 할인기간 6개월 이하" if period is not None and period <= 6 else ""
    reasons = []
    if period is not None and period <= 5:
        reasons.append("RM 할인기간 5개월 이하")
    if monthly == 0:
        reasons.append("RM 월요금 0원")
    return ", ".join(reasons)


def capture_homepage_calculations(ws):
    """Remember formulas in O:R before the report writer clears old rows."""
    formulas = {}
    special_columns = set()
    tables = tuple(range_boundaries(table.ref) for table in ws.tables.values())
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=15, max_col=18):
        for cell in row:
            if cell.data_type != "f":
                continue
            formulas[cell.row, cell.column] = (copy(cell.value), copy(cell._style))
            # Array/data-table formulas own a range (potentially spilling across
            # another output column). Keep the anchor but never fill over it.
            if not isinstance(cell.value, str):
                special_columns.add(cell.column)
                if getattr(cell.value, "ref", None):
                    first, _, last, _ = range_boundaries(cell.value.ref)
                    special_columns.update(range(max(15, first), min(18, last) + 1))
    return formulas, special_columns, tables


def restore_homepage_calculations(ws, captured, last_row):
    """Restore existing rows exactly and extend ordinary formulas only at the end."""
    formulas, special_columns, tables = captured
    seeds = {}
    for (row, col), (formula, style) in formulas.items():
        seeds[col] = row
        if row <= last_row:
            cell = ws.cell(row, col)
            cell.value, cell._style = formula, style
    for col, seed_row in seeds.items():
        if col in special_columns or seed_row >= last_row:
            continue
        seed = ws.cell(seed_row, col)
        # Do not write a table's calculated-column formula outside its table.
        # In-table formulas are restored exactly; resizing tables is not needed
        # for ordinary O:R formulas and would alter existing workbook semantics.
        ceiling = last_row
        for left, top, right, bottom in tables:
            if left <= col <= right and top < seed.row <= bottom:
                ceiling = min(ceiling, bottom)
        translator = Translator(seed.value, origin=seed.coordinate)
        for row in range(seed.row + 1, ceiling + 1):
            cell = ws.cell(row, col)
            cell.value = translator.translate_formula(cell.coordinate)
            cell._style = copy(seed._style)


def write_report(rows, template, previous, output):
    unavailable = {normalized(provider) for provider in COLLECTION_FAILURES}
    rows = [row for row in rows if normalized(row.get("사업자")) not in unavailable]
    prepaid_count = sum(is_prepaid(row) for row in rows)
    if prepaid_count:
        print(f"선불 요금제 {prepaid_count}건 제외 (전체 사업자)")
        rows = [row for row in rows if not is_prepaid(row)]
    if not rows:
        raise RuntimeError("검증된 후불 요금제가 없어 보고서를 생성하지 않습니다")
    book = load_workbook(template)
    required = {"홈페이지", "참조", "가이드위반", "전일 대비 변동"}
    if not required.issubset(book.sheetnames):
        raise RuntimeError(f"템플릿 필수 시트 누락: {required - set(book.sheetnames)}")
    # Excel의 B열(=C&D&E)과 같은 방식으로 키를 구성한다. 수식 캐시가 없어도 동작한다.
    reference = {
        "".join(str(value or "") for value in (voice, message, data)): str(rs or "").strip()
        for _, _, voice, message, data, _, rs in book["참조"].iter_rows(min_row=3, max_col=7, values_only=True)
        if any(value is not None for value in (voice, message, data))
    }
    ws = book["홈페이지"]
    preserved_calculations = capture_homepage_calculations(ws)
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)
    for col, label in enumerate([*COLUMNS, "RS구분", "가이드위반"], 1):
        ws.cell(1, col, label)
    rs_violations, rm_violations = [], []
    highlight = PatternFill(fill_type="solid", fgColor="FFF2CC")
    for index, row in enumerate(rows, 2):
        for col, label in enumerate(COLUMNS, 1):
            value = row.get(label)
            ws.cell(index, col, numeric(value) if col in (8, 9, 10) and numeric(value) is not None else (value or None))
        key = "".join(str(row.get(label) or "") for label in
                      ("통화 제공량", "문자 제공량", "데이터 제공량"))
        is_rs = reference.get(key) == "RS"
        ws.cell(index, 13,
                f'=IFERROR(IF(EXACT(TRIM(VLOOKUP($C{index}&$D{index}&$E{index},참조!$B:$G,6,0)&""),"RS"),"RS","RM"),"RM")')
        violation = rule_for(row, is_rs)
        ws.cell(index, 14, violation)
        if violation:
            ws.cell(index, 14).fill = highlight
            (rs_violations if is_rs else rm_violations).append(row)
    restore_homepage_calculations(ws, preserved_calculations, len(rows) + 1)
    ws.auto_filter.ref = f"A1:N{max(1, len(rows) + 1)}"
    ws.freeze_panes = "A2"
    ws.column_dimensions["N"].width = 32

    guide = book["가이드위반"]
    rs_title, rs_rule = guide["B2"].value, guide["K2"].value
    rm_title, rm_rule = guide["B18"].value, guide["K18"].value
    labels = [guide.cell(3, col).value for col in range(2, 8)]
    for row in guide.iter_rows(min_row=2):
        for cell in row:
            cell.value = None
    guide["B2"] = rs_title
    guide["K2"] = rs_rule
    for col, label in enumerate(labels, 2):
        guide.cell(3, col, label)

    def put_violations(start, items):
        for offset, item in enumerate(items):
            for col, value in enumerate((offset + 1, item.get("사업자"), item.get("요금제"),
                                         numeric(item.get("월 요금")), numeric(item.get("할인 기간")),
                                         numeric(item.get("기간 이후 요금"))), 2):
                guide.cell(start + offset, col, value)

    put_violations(4, rs_violations)
    rm_header = max(18, 5 + len(rs_violations))
    guide.cell(rm_header, 2, rm_title)
    guide.cell(rm_header, 11, rm_rule)
    for col, label in enumerate(labels, 2):
        guide.cell(rm_header + 1, col, label)
    put_violations(rm_header + 2, rm_violations)

    diff = book["전일 대비 변동"]
    if diff.max_row > 1:
        diff.delete_rows(2, diff.max_row - 1)
    previous_rows = sheet_rows(previous) if previous else []
    previous_failed = set()
    if previous:
        prior = load_workbook(previous, read_only=True, data_only=True)
        try:
            previous_failed = failed_providers(prior)
        finally:
            prior.close()
    # 어느 한쪽에서라도 미확인인 사업자는 양쪽에서 빼서 가짜 추가/삭제를 막는다.
    observed = lambda items: {normalized(r.get("사업자")) for r in items if r.get("사업자")}
    comparable = (observed(previous_rows) & observed(rows)) - {
        normalized(name) for name in set(COLLECTION_FAILURES) | previous_failed
    }
    changes = compare_daily(
        [r for r in previous_rows if normalized(r.get("사업자")) in comparable],
        [r for r in rows if normalized(r.get("사업자")) in comparable],
    ) if previous else []
    if COLLECTION_FAILURES:
        status = book.create_sheet("수집 오류") if "수집 오류" not in book.sheetnames else book["수집 오류"]
        status.delete_rows(1, status.max_row)
        status.append(["사업자", "상태", "오류"])
        for provider, error in COLLECTION_FAILURES.items():
            status.append([provider, "수집 실패: 이번 결과 및 변동 비교에서 제외", error])
        status.freeze_panes = "A2"
        status.column_dimensions["A"].width = 20
        status.column_dimensions["B"].width = 45
        status.column_dimensions["C"].width = 85
        guide["K1"] = "일부 수집 실패: 정상 수집분 기준 (수집 오류 시트 참조)"
    elif "수집 오류" in book.sheetnames:
        del book["수집 오류"]
    for change in changes:
        diff.append(change)
    diff.auto_filter.ref = f"A1:K{max(1, len(changes) + 1)}"
    diff.freeze_panes = "A2"
    book.calculation.fullCalcOnLoad = True
    temp = output.with_name(output.stem + ".tmp.xlsx")
    book.save(temp)
    temp.replace(output)
    print(f"저장 완료: {len(rows)}건 → {output}")
    print(f"가이드위반: RS {len(rs_violations)}건, RM {len(rm_violations)}건")
    print(f"전일 대비: {len(changes)}건" if previous else "전일 파일이 없어 변동 내역은 비워 둡니다.")


def collect_provider(browser, provider, crawl, *, incremental=False, allow_site_cert=False):
    """A provider can publish its rows only after its entire collection succeeds."""
    batch = []
    try:
        with browser.new_context(
            locale="ko-KR", viewport={"width": 1440, "height": 1200},
            ignore_https_errors=allow_site_cert,
        ) as context:
            page = context.new_page()
            if incremental:
                crawl(page, batch)
            else:
                batch = crawl(page)
            if not batch:
                raise RuntimeError("정상 후불 요금제 0건")
    except Exception as exc:
        reason = str(exc).split("\n", 1)[0] or "상세 없음"
        COLLECTION_FAILURES.setdefault(provider, f"{type(exc).__name__}: {reason}")
        traceback.print_exc()
    if provider in COLLECTION_FAILURES:
        print(f"⚠️ {provider} 미집계: {COLLECTION_FAILURES[provider]} / 다음 사업자 진행")
        return []
    return batch


def crawl_all():
    COLLECTION_FAILURES.clear()
    rows = []
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True, executable_path=str(edge_path()))
            # '사업자' 값과 같은 이름을 써야 이력/최저가가 동일한 사업자를 제외한다.
            providers = (
                ("프리티", crawl_freet), ("모빙", crawl_mobing), ("아시아모바일", crawl_asia),
                ("슈가모바일", crawl_sugar), ("시월모바일", crawl_siwol), ("큰사람", crawl_eyagi),
                ("KG모바일", crawl_kg), ("이지모바일", crawl_easy), ("아이즈비전", crawl_eyes),
                ("찬스모바일", crawl_chance), ("코나아이", crawl_mona), ("아정당", crawl_ajd),
                ("인스모바일", crawl_ins), ("KCT", crawl_tplus), ("토스모바일", crawl_toss),
                ("에넥스텔레콤", crawl_amobile), ("조이텔", crawl_joytel), ("쉐이크모바일", crawl_shake),
            )
            try:
                for provider, crawl in providers:
                    rows.extend(collect_provider(
                        browser, provider, crawl, incremental=provider in {"아이즈비전", "인스모바일"},
                        allow_site_cert=provider == "아정당",
                    ))
            finally:
                browser.close()
            if not rows:
                raise RuntimeError("정상 수집 사업자가 없어 보고서와 알림을 생성하지 않습니다")
    except Exception as exc:
        if rows:
            partial = Path(__file__).with_name(f"mvno_partial_{date.today():%Y%m%d}.xlsx")
            book = Workbook()
            sheet = book.active
            sheet.title = "부분수집"
            sheet.append(COLUMNS)
            for row in rows:
                sheet.append([row.get(label) for label in COLUMNS])
            book.save(partial)
            print(f"부분 수집 {len(rows)}건 저장: {partial}")
        raise RuntimeError(f"크롤링 중 오류 발생 ({len(rows)}건까지 수집): {exc}") from exc
    return rows


def main():
    parser = argparse.ArgumentParser(description="MVNO 일일 요금제 및 가이드 위반 추적")
    parser.add_argument("--template", type=Path, default=TEMPLATE_FILE)
    parser.add_argument("--previous", type=Path, help="직전 정상 수집 파일 (기본값: 전일 날짜 파일)")
    parser.add_argument("--output", type=Path, help="결과 엑셀 경로 (하루 여러 번 실행 시 시각별 파일명 지정)")
    parser.add_argument("--from-xlsx", type=Path, help="브라우저 실행 없이 기존 파일로 보고서 작성")
    parser.add_argument("--date", type=date.fromisoformat, default=date.today())
    args = parser.parse_args()
    today = args.date.strftime("%Y%m%d")
    output = args.output or Path(__file__).with_name(f"mvno_combined_plans_{today}.xlsx")
    output.parent.mkdir(parents=True, exist_ok=True)
    previous = args.previous or output.with_name(f"mvno_combined_plans_{(args.date - timedelta(days=1)):%Y%m%d}.xlsx")
    if not previous.exists():
        if args.previous:
            raise FileNotFoundError(previous)
        previous = None
    if not args.template.exists():
        raise FileNotFoundError(f"템플릿 파일을 스크립트와 같은 폴더에 두세요: {args.template}")
    if args.from_xlsx:
        COLLECTION_FAILURES.clear()
        rows = sheet_rows(args.from_xlsx)
        source = load_workbook(args.from_xlsx, read_only=True, data_only=True)
        try:
            for provider in failed_providers(source):
                COLLECTION_FAILURES[provider] = "원본 보고서에서 수집 오류로 기록됨"
        finally:
            source.close()
    else:
        # 실패한 수집 결과로 날짜별 정상 스냅샷을 덮어쓰지 않는다.
        rows = crawl_all()
    write_report(rows, args.template, previous, output)


if __name__ == "__main__":
    main()
