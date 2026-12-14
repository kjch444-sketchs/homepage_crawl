"""가이드위반 시트를 메일 본문으로 보내고 위반 요금제를 텔레그램으로 알림."""

import argparse
import html
import json
import math
import os
import re
import smtplib
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage
from numbers import Real
from pathlib import Path

from openpyxl import load_workbook

from mvno_price_analysis import (
    MAIL_BLOCK, failed_providers, label as clean_label, read_mail_change,
    recorded_diagnostic_status, valid_price,
)


def guide_sections(report):
    wb = load_workbook(report, read_only=True, data_only=True)
    try:
        ws = wb["가이드위반"]
        sections = []
        current = None
        for cells in ws.iter_rows(min_col=2, max_col=11, values_only=True):
            number, carrier, plan, monthly, period, after = cells[:6]
            rule = cells[9]
            if isinstance(number, str) and "가이드 위반" in number:
                current = {"title": number, "rule": rule or "", "rows": []}
                sections.append(current)
            elif current is not None and isinstance(number, int) and carrier:
                current["rows"].append((number, carrier, plan, monthly, period, after))
        if len(sections) != 2:
            raise RuntimeError("가이드위반 시트에서 RS/RM 구역을 찾지 못했습니다")
        return sections
    finally:
        wb.close()


def _mail_table(title, headers, rows, empty_text="해당 없음"):
    def cell(value):
        if value is None:
            return "", "left"
        if isinstance(value, Real) and not isinstance(value, bool):
            if not math.isfinite(value):
                return "", "left"
            number = int(value) if float(value).is_integer() else value
            return html.escape(f"{number:,}"), "right"
        return html.escape(str(value)), "left"

    parts = [
        f'<h3 style="margin:24px 0 8px;color:#1F4E78;">{html.escape(title)}</h3>',
        '<table style="border-collapse:collapse;width:100%;font-family:Arial,Malgun Gothic,sans-serif;font-size:13px;">',
        '<tr>',
    ]
    for header in headers:
        parts.append(f'<th style="border:1px solid #cfd8e3;background:#D9EAF7;padding:7px;text-align:center;">{html.escape(header)}</th>')
    parts.append("</tr>")
    if not rows:
        parts.append(f'<tr><td colspan="{len(headers)}" style="border:1px solid #cfd8e3;padding:8px;text-align:center;color:#666;">{html.escape(empty_text)}</td></tr>')
    for row in rows:
        parts.append("<tr>")
        for value in row:
            escaped, align = cell(value)
            parts.append(f'<td style="border:1px solid #cfd8e3;padding:7px;text-align:{align};vertical-align:top;">{escaped}</td>')
        parts.append("</tr>")
    return "".join(parts) + "</table>"


def _render_daily_report(source, rs_rows, rm_rows, lowest_rows, attachment_name, lowest_note="",
                         change_note="", change_rows=(), coverage_note=""):
    guide_headers = ("사업자", "요금제 명", "월 요금", "할인 기간", "기간 이후 요금")
    intro = "자동 크롤링 및 가이드 점검 결과입니다."
    safe_name = html.escape(attachment_name)
    guide_empty = "수집 완료분에서 발견 없음 (누락 사업자는 미집계)" if coverage_note else "해당 없음"
    return "".join([
        '<!doctype html><html><body style="font-family:Arial,Malgun Gothic,sans-serif;color:#222;line-height:1.5;">',
        '<div style="max-width:1400px;margin:0 auto;">',
        f'<h2 style="color:#17365D;margin-bottom:4px;">{html.escape(source)} 요금제 Daily Report</h2>',
        f'<p style="color:#666;margin-top:0;">{intro}</p>',
        f'<p style="color:#8A4A12;">{html.escape(coverage_note)}</p>' if coverage_note else "",
        (_mail_table(MAIL_BLOCK, ("요금제군", "직전 최저가(원)", "직전 최저가 사업자·망",
                                   "이번 최저가(원)", "이번 최저가 사업자·망", "변화"), change_rows)
         if change_rows else f'<h3 style="margin:24px 0 8px;color:#1F4E78;">{MAIL_BLOCK}</h3>'),
        f'<p style="color:#666;font-size:12px;">{html.escape(change_note)}</p>' if change_note else "",
        _mail_table("RS 요금제 가이드 위반", guide_headers, rs_rows, guide_empty),
        _mail_table("RM 요금제 가이드 위반", guide_headers, rm_rows, guide_empty),
        _mail_table("요금제군별 최저가", ("요금제군", "사업자·망", "월 요금(원)"), lowest_rows),
        f'<p style="color:#666;font-size:12px;">{html.escape(lowest_note)}</p>' if lowest_note else "",
        f'<p style="margin-top:28px;color:#666;">상세 내용은 첨부된 <b>{safe_name}</b> 파일을 확인해 주세요.</p>',
        '<p style="color:#888;font-size:12px;">이 메일은 자동으로 생성되었습니다.</p>',
        '</div></body></html>',
    ])


HIGH_DATA_CAPACITIES = (95, 125, 150, 180)
_HIGH_DATA_RE = re.compile(
    r"^\s*(?:월\s*)?(95|125|150|180)\s*(?:GB|G|기가바이트|기가)"
    r"(?![a-z0-9]|\s*(?:/\s*일|매일))",
    re.IGNORECASE,
)


def _high_data_capacity(value):
    """Match the base monthly allowance, not a daily/add-on amount or plan name."""
    match = _HIGH_DATA_RE.match(str(value))
    return int(match.group(1)) if match else None


def _canonical_group(value):
    """Unify only G/GB and spacing, retaining user-defined qualifiers."""
    name = clean_label(value)
    match = re.fullmatch(r"(\d+)\s*G(?:B)?(?:\s*\+\s*(.+))?", name, re.IGNORECASE)
    if not match:
        return name
    capacity, qualifier = match.groups()
    return f"{capacity}GB" + (f" + {qualifier.strip()}" if qualifier else "")


def _reference_groups(wb):
    mapping = {}
    for _, _, voice, text, data, raw_group, category in wb["참조"].iter_rows(
        min_row=3, max_col=7, values_only=True
    ):
        if data not in (None, ""):
            # Excel VLOOKUP takes the first match. Retain explicit blanks/RM
            # so a capacity guess cannot override a reference entry.
            group = _canonical_group(raw_group) if clean_label(category) == "RS" else ""
            mapping.setdefault((voice, text, data), group)
    names = dict.fromkeys(group for group in mapping.values() if group)
    extras = {cap: f"{cap}GB" for cap in HIGH_DATA_CAPACITIES if f"{cap}GB" not in names}
    names.update(dict.fromkeys(extras.values()))
    return mapping, names, extras


def lowest_price_rows(report, *, quality=False, providers=None):
    # Use actual Excel source values and never the uncalculated formula cache.
    # Exact specifications select the reference label, but prices are ranked
    # across ALL specifications with the same reference group label.
    wb = load_workbook(report, read_only=True, data_only=True)
    try:
        mapping, names, extras = _reference_groups(wb)
        failures = failed_providers(wb)
        minimums = {}
        invalid, found_providers = set(), set()
        for carrier, plan, voice, text, data, network, _, monthly in wb["홈페이지"].iter_rows(
            min_row=2, max_col=8, values_only=True
        ):
            key = (voice, text, data)
            carrier, plan, network = map(clean_label, (carrier, plan, network))
            if quality and carrier and plan:
                found_providers.add(carrier)
            # A blank carrier cannot safely be excluded by coverage and still
            # blocks comparison for its otherwise identifiable group.
            if providers is not None and carrier and carrier not in providers:
                continue
            if carrier in failures:
                continue
            group = mapping[key] if key in mapping else extras.get(_high_data_capacity(data))
            if not group:
                continue
            if not carrier or not plan or not network or not valid_price(monthly):
                if quality:
                    invalid.add(group)
                continue
            previous_price, winners = minimums.get(group, (math.inf, set()))
            identity = (carrier, network)
            if monthly < previous_price:
                minimums[group] = monthly, {identity}
            elif monthly == previous_price:
                winners.add(identity)
        rows = []
        for group in names:
            if group not in minimums:
                rows.append((group, "해당 없음", "", None))
                continue
            amount, winners = minimums[group]
            rows.extend((group, carrier, network, amount) for carrier, network in sorted(winners))
        if not quality:
            return rows, bool(failures)
        definitions = {group: set() for group in names}
        for key, group in mapping.items():
            if group:
                definitions[group].add(key)
        for capacity, group in extras.items():
            definitions[group].add(("high-fallback", capacity))
        return (rows, failures, invalid, found_providers, recorded_diagnostic_status(wb),
                {group: frozenset(keys) for group, keys in definitions.items()})
    finally:
        wb.close()


def _compact_lowest_rows(rows):
    """Keep one visible mail row per group and retain each carrier/network pair."""
    groups = {}
    for group, carrier, network, amount in rows:
        price, winners = groups.setdefault(group, (amount, []))
        if network:
            winners.append(f"{carrier} ({network})")
    return [(group, ", ".join(winners) if winners else "해당 없음", price)
            for group, (price, winners) in groups.items()]


def report_coverage_note(report):
    wb = load_workbook(report, read_only=True, data_only=True)
    try:
        missing = sorted(failed_providers(wb))
    finally:
        wb.close()
    if not missing:
        return ""
    return "미집계 사업자: " + ", ".join(missing) + ". 아래는 정상 수집분 기준입니다."


def email_body(sections, report, attachment_name):
    guide_rows = {
        label: [row[1:] for section in sections if f" {label} " in section["title"]
                for row in section["rows"]]
        for label in ("RS", "RM")
    }
    lowest_rows, partial = lowest_price_rows(report)
    note = ("참조 시트에 지정한 이름으로 묶은 요금제군별 월 요금입니다. "
            "동률인 사업자와 망은 모두 표시합니다.")
    if partial:
        note += " 수집된 행의 잠정 최저가이며, 수집 누락으로 실제 최저가·동률이 다를 수 있습니다."
    change_note, change_rows = read_mail_change(report)
    return _render_daily_report(
        "홈페이지", guide_rows["RS"], guide_rows["RM"], _compact_lowest_rows(lowest_rows), attachment_name, note,
        change_note, change_rows, report_coverage_note(report)
    )


def telegram_messages(sections, report):
    lines = ["홈페이지 가이드 위반"]
    coverage_note = report_coverage_note(report)
    if coverage_note:
        lines.append(coverage_note)
    for label in ("RS", "RM"):
        section = next((s for s in sections if f" {label} " in s["title"]), None)
        if section is None:
            raise RuntimeError(f"가이드위반 시트에서 {label} 구역을 찾지 못했습니다")
        lines.append(f"\n[{label}]")
        if not section["rows"]:
            lines.append("수집 완료분에서 발견 없음." if coverage_note else "없음.")
        for _, carrier, plan, monthly, period, after in section["rows"]:
            lines.append(f"• {carrier} | {plan} | {monthly}원 / {period if period is not None else '-'}개월 / 이후 {after if after is not None else '-'}원")
    # 한 항목이 아주 길더라도 텔레그램의 메시지 제한을 넘지 않도록 분할.
    messages, chunk = [], ""
    for line in lines:
        for part in (line[i:i + 3000] for i in range(0, len(line), 3000)):
            if len(chunk) + len(part) + 1 > 3500:
                messages.append(chunk)
                chunk = ""
            chunk += ("\n" if chunk else "") + part
    if chunk:
        messages.append(chunk)
    return messages


def required(*names):
    missing = [name for name in names if not os.environ.get(name)]
    if missing:
        raise RuntimeError("GitHub Actions Secret 누락: " + ", ".join(missing))


def mail_subject():
    run_stamp = os.environ.get("RUN_STAMP", "")
    try:
        started_kst = datetime.strptime(run_stamp, "%Y%m%d_%H%M%S")
    except ValueError:
        started_kst = datetime.now(timezone(timedelta(hours=9)))
    return f"{started_kst:%Y%m%d}_{started_kst:%H}시{started_kst:%M}분_홈페이지_크롤링데이터"


def send_mail(report, sections):
    required("GMAIL_ADDRESS", "GMAIL_APP_PASSWORD", "MVNO_MAIL_TO")
    sender = os.environ["GMAIL_ADDRESS"]
    message = EmailMessage()
    message["From"] = sender
    message["To"] = os.environ["MVNO_MAIL_TO"]
    message["Subject"] = mail_subject()
    attachment_name = f"{message['Subject']}.xlsx"
    message.set_content("가이드 위반 및 요금제군별 최저가는 HTML 메일 본문과 첨부 엑셀을 확인하세요.")
    message.add_alternative(email_body(sections, report, attachment_name), subtype="html")
    message.add_attachment(report.read_bytes(), maintype="application",
                           subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           filename=attachment_name)
    with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=60) as smtp:
        smtp.login(sender, os.environ["GMAIL_APP_PASSWORD"].replace(" ", ""))
        smtp.send_message(message)
    print("메일 발송 완료")


def send_telegram(report, sections):
    required("MVNO_TELEGRAM_BOT_TOKEN", "MVNO_TELEGRAM_CHAT_ID")
    token = os.environ["MVNO_TELEGRAM_BOT_TOKEN"]
    for message in telegram_messages(sections, report):
        body = urllib.parse.urlencode({"chat_id": os.environ["MVNO_TELEGRAM_CHAT_ID"],
                                      "text": message}).encode("utf-8")
        request = urllib.request.Request(f"https://api.telegram.org/bot{token}/sendMessage",
                                         data=body, method="POST")
        try:
            with urllib.request.urlopen(request, timeout=60) as response:
                if not json.load(response).get("ok"):
                    raise RuntimeError("텔레그램 API가 요청을 거부했습니다")
        except Exception as exc:
            # HTTPError 등에 토큰이 포함된 URL이 찍히지 않도록 상세 오류는 숨긴다.
            raise RuntimeError("텔레그램 발송 실패: Bot token, Chat ID, 봇 대화 시작 여부를 확인하세요") from None
    print("텔레그램 발송 완료")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("report", type=Path)
    args = parser.parse_args()
    sections = guide_sections(args.report)
    send_mail(args.report, sections)
    send_telegram(args.report, sections)
