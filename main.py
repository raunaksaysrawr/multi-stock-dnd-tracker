import os
import re
import html
from datetime import date, datetime, timedelta, timezone

import pandas as pd
from playwright.sync_api import sync_playwright
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

URL = "https://gurukul.amanchughventures.com/#p/0"
RUN_GROUP = 1  # Set to 2 for the second run
START_DATE = date(2026, 6, 20)
INDIA_TIMEZONE = timezone(timedelta(hours=5, minutes=30))
END_DATE = datetime.now(INDIA_TIMEZONE).date()
OUTPUT_FILE = "multi_stock_data.xlsx"
USERNAME = os.getenv("GURUKUL_USERNAME")
PASSWORD = os.getenv("GURUKUL_PASSWORD")

STOCKS = [
    "ADANIENT", "ADANIPORTS", "APOLLOHOSP", "ASIANPAINT", "AXISBANK",
    "BAJAJ-AUTO", "BAJAJFINSV", "BAJFINANCE", "BEL", "BHARTIARTL",
    "BPCL", "BRITANNIA", "CIPLA", "COALINDIA", "DIVISLAB", "DRREDDY",
    "EICHERMOT", "GRASIM", "HCLTECH", "HDFCBANK", "HDFCLIFE",
    "HEROMOTOCO", "HINDALCO", "HINDUNILVR", "ICICIBANK", "INFY",
    "ITC", "JSWSTEEL", "KOTAKBANK", "LT", "MARUTI", "NESTLEIND",
    "NTPC", "ONGC", "POWERGRID", "RELIANCE", "SBILIFE", "SBIN",
    "SHRIRAMFIN", "SUNPHARMA", "TATACONSUM", "TMPV", "TATASTEEL",
    "TCS", "TECHM", "TITAN", "TRENT", "ULTRACEMCO", "WIPRO",
    "NIFTY", "BANKNIFTY", "ACC", "APLAPOLLO",
]

if RUN_GROUP == 1:
    SELECTED_STOCKS = STOCKS[:26]
elif RUN_GROUP == 2:
    SELECTED_STOCKS = STOCKS[26:]
else:
    raise ValueError("RUN_GROUP must be 1 or 2")

TARGET_PARAMETERS = [
    "RCANZ Cat-1 - Top Out",
    "FCANZ Cat-1 - Bottom Out",
    "FCANZ Cat-5",
]
COLUMNS = [
    "Date", "Day", "Stock", "Data Source", "Timeframe",
    "Event Number", "Time", "Event Description", "Additional Details",
    "Associated Value", "Referenced Level", "Event Category",
    "Market Session", "Session Timing", "Opening Meta",
    "Matched Target Parameter", "Target Parameter Hit", "Status",
    "Full Event Text", "Journey Notes",
]

def log(message):
    print(message, flush=True)

def is_weekend(day):
    return day.weekday() >= 5

def weekend_label(day):
    return "WEEKEND — No Trading Data Expected"

def all_dates():
    current = START_DATE
    while current <= END_DATE:
        yield current
        current += timedelta(days=1)

def clean_journey_notes(raw_text):
    if not raw_text:
        return ""

    text = html.unescape(str(raw_text))
    text = re.sub(r"<\s*br\s*/?\s*>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"<[^>]*>", " ", text)
    text = text.replace("\xa0", " ")

    text = re.sub(
        r"opening\s*&\s*journey",
        " ",
        text,
        flags=re.IGNORECASE,
    )
    text = re.sub(r"tap\s+to\s+view", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"[▼▲▶◀▾▴]", " ", text)

    cleaned_lines = []
    for line in text.splitlines():
        line = line.strip().strip("|").strip()
        if not line or re.fullmatch(r"[\s|:\-]+", line):
            continue
        line = re.sub(r"\s*\|\s*", " ", line)
        line = re.sub(r"\s+", " ", line).strip()
        if line:
            cleaned_lines.append(line)

    result = []
    for line in cleaned_lines:
        if not result or result[-1] != line:
            result.append(line)

    return "\n".join(result).strip()


def get_journey_notes(tracker):
    raw_text = tracker.evaluate(
        """el => {
            const clone = el.cloneNode(true);

            clone.querySelectorAll(
                ".journey-event, #journeyOpeningBadge, #jtOpeningMeta"
            ).forEach(node => node.remove());

            clone.querySelectorAll(
                "script, style, button, svg"
            ).forEach(node => node.remove());

            const nodes = Array.from(clone.querySelectorAll("*"));
            nodes.reverse().forEach(node => {
                const value = (
                    node.innerText || node.textContent || ""
                ).trim().toLowerCase();

                if (
                    value === "opening & journey" ||
                    value === "tap to view" ||
                    value === "▼" ||
                    value === "▲"
                ) {
                    node.remove();
                }
            });

            return clone.innerText || clone.textContent || "";
        }"""
    )
    return clean_journey_notes(raw_text)


def login(page):
    for attempt in range(1, 11):
        log(f"\nLOGIN ATTEMPT {attempt}/10")

        try:
            page.goto(URL, wait_until="domcontentloaded", timeout=60000)
            page.wait_for_timeout(2000)

            page.locator('input[type="email"]').first.fill(USERNAME)
            page.locator('input[type="password"]').first.fill(PASSWORD)
            page.get_by_text("Sign in", exact=True).click()

            page.wait_for_timeout(7000)
            body = page.locator("body").inner_text()

            if "My Learnings" in body and "Sign out" in body:
                log("LOGIN SUCCESSFUL")
                return True

            log("Login not confirmed.")

        except Exception as exc:
            log(f"Login error: {exc}")

        if attempt < 10:
            page.wait_for_timeout(15000)

    return False


# ============================================================
# OPEN CLASSIC DND
# ============================================================

def open_classic_dnd(page):
    log("\nOPENING DND SCREEN")

    page.get_by_text("DnD Screen", exact=True).first.click()
    page.wait_for_timeout(1500)

    matches = page.get_by_text("DnD Screen", exact=True)
    if matches.count() < 2:
        raise RuntimeError("DnD Screen submenu not found.")

    matches.nth(1).click()
    page.wait_for_timeout(5000)

    try:
        overlay = page.locator("#dndOnboard")
        if overlay.count() and overlay.is_visible():
            overlay.evaluate("(el) => el.remove()")
    except Exception:
        pass

    try:
        classic = page.get_by_text(
            re.compile(r"Classic DnD screen", re.I)
        ).first

        if classic.count() and classic.is_visible():
            classic.click()
            page.wait_for_timeout(5000)

    except Exception as exc:
        log(f"Classic toggle check: {exc}")

    page.wait_for_selector("iframe#dndFrame", timeout=30000)
    frame = page.frame(name="dndFrame")

    if frame is None:
        raise RuntimeError("Could not access DnD iframe.")

    frame.locator("body").wait_for(timeout=30000)
    log("CLASSIC DND IFRAME READY")
    return frame


def set_hidden_select(frame, selector, value, label):
    locator = frame.locator(selector)

    if locator.count() == 0:
        raise RuntimeError(f"{label}: selector {selector} not found.")

    result = locator.evaluate(
        """(el, selectedValue) => {
            const option = Array.from(el.options).find(
                o => o.value === selectedValue
            );

            if (!option) {
                return {success: false, reason: "Option not found"};
            }

            if (el.disabled) {
                return {success: false, reason: "Selector disabled"};
            }

            const setter = Object.getOwnPropertyDescriptor(
                HTMLSelectElement.prototype, "value"
            ).set;

            setter.call(el, selectedValue);
            el.dispatchEvent(new Event("input", {bubbles: true}));
            el.dispatchEvent(new Event("change", {bubbles: true}));

            return {success: el.value === selectedValue, value: el.value};
        }""",
        value,
    )

    log(f"{label}: {result}")
    if not result.get("success"):
        raise RuntimeError(f"{label} selection failed: {result}")


def set_stock_and_settings(frame, stock):
    log(f"\nSELECTING {stock}")
    set_hidden_select(frame, "#stockSelect", stock, "Stock")
    set_hidden_select(frame, "#dataSourceSelect", "upstox", "S1")
    set_hidden_select(frame, "#tfSelect", "daily", "Daily")


def select_date(frame, selected_date):
    date_string = selected_date.isoformat()
    log(f"\nSELECTING DATE: {date_string}")

    date_field = frame.locator("#dateSelect")
    if date_field.count() == 0:
        raise RuntimeError("Date selector not found.")

    date_field.fill(date_string)
    date_field.dispatch_event("input", {"bubbles": True})
    date_field.dispatch_event("change", {"bubbles": True})

    # Wait for the page to react to the date change.
    frame.wait_for_timeout(7000)

    actual_date = date_field.input_value()
    if actual_date != date_string:
        raise RuntimeError(
            f"Date mismatch: expected {date_string}, got {actual_date}"
        )

    log(f"Selected date confirmed: {actual_date}")


# ============================================================
# OPENING & JOURNEY VISIBILITY
# ============================================================

def expand_journey(frame):
    tracker = frame.locator("#journeyTracker")
    if tracker.count() == 0:
        raise RuntimeError("journeyTracker was not found.")

    def get_visibility():
        return tracker.evaluate(
            """el => {
                const rect = el.getBoundingClientRect();
                const style = getComputedStyle(el);
                return {
                    display: style.display,
                    visibility: style.visibility,
                    height: rect.height,
                    text: el.innerText || ""
                };
            }"""
        )

    def is_hidden(info):
        return (
            info["display"] == "none"
            or info["visibility"] == "hidden"
            or info["height"] <= 0
        )

    info = get_visibility()

    if is_hidden(info):
        heading = frame.get_by_text(
            "Opening & Journey",
            exact=True,
        ).first

        if heading.count() == 0:
            raise RuntimeError("Opening & Journey heading not found.")

        log("Journey section is collapsed. Expanding...")
        heading.click()
        frame.wait_for_timeout(3000)
        info = get_visibility()

    log(
        "JOURNEY VISIBILITY: "
        f"display={info['display']}, "
        f"visibility={info['visibility']}, "
        f"height={info['height']}"
    )

    if is_hidden(info):
        try:
            log("IFRAME BODY TEXT:")
            log(frame.locator("body").inner_text()[:3000])
        except Exception:
            pass
        raise RuntimeError("Opening & Journey remained hidden.")

    return tracker


def parse_event(event):
    return event.evaluate(
        """el => {
            const time = el.querySelector(".j-time");
            const label = el.querySelector(".j-label");

            let description = "";
            let details = "";

            if (label) {
                description = Array.from(label.childNodes)
                    .filter(n => n.nodeType === Node.TEXT_NODE)
                    .map(n => n.textContent)
                    .join("")
                    .trim();

                details = Array.from(
                    label.querySelectorAll("span")
                )
                    .map(span => span.innerText.trim())
                    .filter(Boolean)
                    .join(" | ");

                if (!description && !details) {
                    description = label.innerText.trim();
                }
            }

            return {
                time: time ? time.innerText.trim() : "",
                description: description,
                details: details,
                fullText: el.innerText.trim(),
                category: el.className || ""
            };
        }"""
    )


# ============================================================
# TARGET MATCHING AND VALUE EXTRACTION
# ============================================================

def match_target(text):
    lowered = (text or "").lower()
    for parameter in TARGET_PARAMETERS:
        if parameter.lower() in lowered:
            return parameter
    return ""


def extract_numeric_value(text):
    if not text:
        return ""

    matches = re.findall(
        r"(?<![A-Za-z])[-+]?\d[\d,]*\.?\d*",
        text,
    )
    return matches[-1].replace(",", "") if matches else ""


def extract_referenced_level(text):
    if not text:
        return ""

    match = re.search(
        r"\b(?:RC|FC)[A-Z0-9-]*\s*(?:LS|HS)\b",
        text,
        re.IGNORECASE,
    )
    return match.group(0) if match else ""


# ============================================================
# EXTRACT ONE DATE
# ============================================================

def extract_date_events(frame, selected_date):
    date_string = selected_date.isoformat()
    log(f"\nEXTRACTING {STOCK} DATA FOR {date_string}")

    tracker = expand_journey(frame)

    badge_locator = frame.locator("#journeyOpeningBadge")
    meta_locator = frame.locator("#jtOpeningMeta")

    badge = (
        badge_locator.inner_text().strip()
        if badge_locator.count()
        else ""
    )
    meta = (
        meta_locator.inner_text().strip()
        if meta_locator.count()
        else ""
    )

    events = tracker.locator(".journey-event")
    count = events.count()
    log(f"Events found: {count}")

    rows = []
    event_texts = []

    for index in range(count):
        parsed = parse_event(events.nth(index))

        description = parsed["description"]
        details = parsed["details"]
        full_text = parsed["fullText"]
        event_texts.append(full_text)

        combined = " ".join([
            description, details, full_text
        ]).strip()

        target = match_target(combined)

        rows.append({
            "Date": date_string,
            "Day": selected_date.strftime("%A"),
            "Stock": STOCK,
            "Data Source": "S1",
            "Timeframe": "Daily",
            "Event Number": index + 1,
            "Time": parsed["time"],
            "Event Description": description,
            "Additional Details": details,
            "Associated Value": extract_numeric_value(combined),
            "Referenced Level": extract_referenced_level(combined),
            "Event Category": parsed["category"],
            "Market Session": badge,
            "Session Timing": (
                badge.split("·", 1)[-1].strip()
                if "·" in badge else ""
            ),
            "Opening Meta": meta,
            "Matched Target Parameter": target,
            "Target Parameter Hit": "YES" if target else "NO",
            "Status": "Target Parameter Hit" if target else "Event Captured",
            "Full Event Text": full_text,
        })

        log(f"  {parsed['time']} | {description} | {details}")

    journey_notes = get_journey_notes(tracker)

    for event_text in event_texts:
        if event_text:
            journey_notes = journey_notes.replace(event_text, "")

    journey_notes = clean_journey_notes(journey_notes)

    if journey_notes:
        log(f"Journey Notes: {journey_notes}")

    if count == 0:
        rows.append({
            "Date": date_string,
            "Day": selected_date.strftime("%A"),
            "Stock": STOCK,
            "Data Source": "S1",
            "Timeframe": "Daily",
            "Market Session": badge,
            "Session Timing": (
                badge.split("·", 1)[-1].strip()
                if "·" in badge else ""
            ),
            "Opening Meta": meta,
            "Status": (
                "Journey Notes Captured"
                if journey_notes else "No Journey Events Captured"
            ),
            "Journey Notes": journey_notes,
        })

    elif journey_notes:
        rows[0]["Journey Notes"] = journey_notes

    return rows


def build_stock_rows(stock, rows):
    present = {str(r.get("Date", "")) for r in rows}
    for d in all_dates():
        if d.isoformat() not in present:
            rows.append({"Date": d.isoformat(), "Day": d.strftime("%A"),
                         "Stock": stock,
                         "Status": weekend_label(d) if is_weekend(d) else "Not Yet Extracted"})
    return rows


def create_workbook(data_by_stock, validation_rows):
    log(f"\nSAVING WORKBOOK: {OUTPUT_FILE}")
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        summary = []
        for stock in SELECTED_STOCKS:
            rows = build_stock_rows(stock, list(data_by_stock.get(stock, [])))
            df = pd.DataFrame(rows)
            for col in COLUMNS:
                if col not in df.columns:
                    df[col] = ""
            df = df[COLUMNS].copy()
            df["Journey Notes"] = df["Journey Notes"].apply(clean_journey_notes)
            df["_date"] = pd.to_datetime(df["Date"], errors="coerce")
            df = df.sort_values(["_date", "Time"], kind="stable").drop(columns=["_date"])
            df.to_excel(writer, sheet_name=stock[:31], index=False)

            for d in all_dates():
                day_rows = [r for r in rows if str(r.get("Date", "")) == d.isoformat()]
                event_rows = [r for r in day_rows if r.get("Time")]
                hits = [r for r in event_rows if r.get("Target Parameter Hit") == "YES"]
                errors = [r for r in day_rows if str(r.get("Status", "")).startswith("Extraction Error")]
                if is_weekend(d):
                    status = weekend_label(d)
                elif errors:
                    status = "Extraction Error"
                elif event_rows:
                    status = "Events Captured"
                elif day_rows:
                    status = day_rows[0].get("Status", "No Journey Events Captured")
                else:
                    status = "Not Yet Extracted"
                summary.append({"Date": d.isoformat(), "Day": d.strftime("%A"), "Stock": stock,
                    "Total Journey Events": len(event_rows), "Target Parameter Hits": len(hits),
                    "Matched Parameters": ", ".join(sorted({r.get("Matched Target Parameter", "") for r in hits if r.get("Matched Target Parameter")})),
                    "Status": status})

        pd.DataFrame(summary).to_excel(writer, sheet_name="Master Summary", index=False)
        pd.DataFrame(validation_rows).to_excel(writer, sheet_name="Stock Validation", index=False)

    wb = load_workbook(OUTPUT_FILE)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[1].height = 32
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            width = max(12, min(48, max((len(str(c.value)) for c in col if c.value is not None), default=12) + 3))
            ws.column_dimensions[letter].width = width
        if ws.title not in ("Master Summary", "Stock Validation"):
            notes_col = COLUMNS.index("Journey Notes") + 1
            ws.column_dimensions[get_column_letter(notes_col)].width = 45
            for row in ws.iter_rows(min_row=2):
                row[notes_col - 1].alignment = Alignment(vertical="top", wrap_text=True)
    wb.save(OUTPUT_FILE)
    log(f"WORKBOOK SAVED: {OUTPUT_FILE} ({os.path.getsize(OUTPUT_FILE)} bytes)")


def get_dropdown_values(frame):
    return frame.locator("#stockSelect").evaluate(
        "el => Array.from(el.options).map(o => ({value:o.value, text:(o.textContent||'').trim()}))"
    )


def main():
    global STOCK
    log(f"RUN GROUP: {RUN_GROUP}")
    log(f"STOCKS IN THIS RUN: {len(SELECTED_STOCKS)}")
    log(f"DATE RANGE: {START_DATE} to {END_DATE}")
    log(f"OUTPUT: {OUTPUT_FILE}")
    if not USERNAME or not PASSWORD:
        raise RuntimeError("Missing GURUKUL_USERNAME or GURUKUL_PASSWORD repository secrets.")
    if END_DATE < START_DATE:
        raise RuntimeError("End date is earlier than start date.")

    data_by_stock = {stock: [] for stock in SELECTED_STOCKS}
    validation_rows = []
    browser = None
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True, args=["--no-sandbox"])
            context = browser.new_context()
            page = context.new_page()
            page.set_default_timeout(25000)
            if not login(page):
                raise RuntimeError("Login failed after 10 attempts.")
            frame = open_classic_dnd(page)
            options = get_dropdown_values(frame)
            available = {item["value"] for item in options}
            log("Dropdown stock values loaded: " + ", ".join(sorted(available)))

            for stock_index, stock in enumerate(SELECTED_STOCKS, start=1):
                STOCK = stock
                if stock not in available:
                    msg = "NOT FOUND IN DND STOCK DROPDOWN — skipped"
                    log(f"\n{stock_index}/{len(SELECTED_STOCKS)} {stock}: {msg}")
                    validation_rows.append({"Stock": stock, "Dropdown Value Found": "NO", "Status": msg})
                    create_workbook(data_by_stock, validation_rows)
                    continue

                log(f"\n========== STOCK {stock_index}/{len(SELECTED_STOCKS)}: {stock} ==========")
                validation_rows.append({"Stock": stock, "Dropdown Value Found": "YES", "Status": "Queued"})
                stock_rows = []
                try:
                    set_stock_and_settings(frame, stock)
                    for date_index, current in enumerate(all_dates(), start=1):
                        day = current.isoformat()
                        if is_weekend(current):
                            stock_rows.append({"Date": day, "Day": current.strftime("%A"), "Stock": stock,
                                               "Status": weekend_label(current)})
                            continue
                        log(f"{stock} | {date_index} | {day}")
                        try:
                            select_date(frame, current)
                            stock_rows.extend(extract_date_events(frame, current))
                        except Exception as exc:
                            error = f"{type(exc).__name__}: {exc}"
                            log(f"ERROR {stock} {day}: {error}")
                            stock_rows.append({"Date": day, "Day": current.strftime("%A"), "Stock": stock,
                                               "Status": f"Extraction Error: {error}"})
                    data_by_stock[stock] = stock_rows
                    validation_rows[-1]["Status"] = "Completed"
                    create_workbook(data_by_stock, validation_rows)
                    log(f"COMPLETED STOCK: {stock}")
                except Exception as exc:
                    validation_rows[-1]["Status"] = f"Stock-level error: {type(exc).__name__}: {exc}"
                    data_by_stock[stock] = stock_rows
                    create_workbook(data_by_stock, validation_rows)
                    log(f"STOCK FAILED: {stock}: {exc}")

    finally:
        if browser is not None:
            try:
                browser.close()
            except Exception:
                pass
        # Ensure a workbook exists even if the run stopped early.
        create_workbook(data_by_stock, validation_rows)

    completed = sum(1 for r in validation_rows if r.get("Status") == "Completed")
    log("\nRUN FINISHED")
    log(f"Stocks completed: {completed}/{len(SELECTED_STOCKS)}")
    log(f"Workbook: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
