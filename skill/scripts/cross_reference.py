"""
Part 2 of the henderson-rev-pay-report skill: cross-reference ipoolside.com
reservation-grid screenshots against the cleaned spreadsheet's Guest Name
column, using Claude's vision to read the screenshots (grid layout + colored
cells aren't reliably OCR-able, so this calls the Claude API directly rather
than reimplementing it with a local OCR library).

Requires ANTHROPIC_API_KEY (or another Claude API credential source) in the
environment. Raises RuntimeError with a user-facing message if no credential
is configured.
"""
import base64
import mimetypes

import anthropic
import pandas as pd

MODEL = "claude-opus-5"

INSTRUCTIONS = """You are cross-referencing Henderson Beach Resort reservation-grid \
screenshots against a cleaned rev/pay report spreadsheet, following this resort's \
standing procedure:

1. Identify the target date from the screenshot(s) column header (e.g. "Tue 8/25/26"). \
Screenshots may show different filters (a location/row filter, or a specific product \
like "Orange Oversize Luxury Umbrella") and colored cells (yellow = named/assigned, \
gray = empty, purple/orange = unavailable).
2. Extract every name shown, with its Row/Set (or Front Row Set) number. Names appear \
as "H: Lastname" (hotel guest) or "G: Lastname" (outside guest), sometimes with a \
"PAID (CC)" suffix.
3. It is normal for multiple screenshots of the same date/row-range to show different, \
non-overlapping names for the same Set number (e.g. an AM and a PM slot) — aggregate \
every name across all screenshots given for that date instead of picking one as \
"correct."
4. Cross-reference each extracted last name against the guest roster below, which is \
already filtered to active (cleaned) bookings only, grouped by Event Date.
5. Report: confirm the overall match plainly first. Then call out, by exception, \
anything that needed a second look — a screenshot name with no matching booking that \
date, or a probable source-data typo (the same guest, traced by Order Number, spelled \
differently on another date in the roster is a typo, not a real mismatch).
6. Keep it short and exception-first — do not produce a full name-by-name table if \
everything matches; lead with the answer.

Respond in plain text (markdown allowed for emphasis/lists), suitable to show directly \
to the resort operator. Do not include a preamble like "Here is my analysis" — start \
straight with the verdict.

Guest roster (cleaned, active bookings, from the spreadsheet just processed):
"""


def _image_block(path: str) -> dict:
    media_type = mimetypes.guess_type(path)[0] or "image/png"
    with open(path, "rb") as f:
        data = base64.standard_b64encode(f.read()).decode("utf-8")
    return {
        "type": "image",
        "source": {"type": "base64", "media_type": media_type, "data": data},
    }


def build_roster_text(cleaned_xlsx_path: str) -> str:
    df = pd.read_excel(cleaned_xlsx_path, sheet_name="Cleaned Data")
    df = df[["Event Date", "Guest Name", "Room", "Order Number"]].copy()
    df["Event Date"] = pd.to_datetime(df["Event Date"]).dt.strftime("%a %m/%d/%y")
    lines = []
    for date, group in df.groupby("Event Date", sort=True):
        lines.append(f"\n{date}:")
        for _, row in group.iterrows():
            lines.append(f"  - {row['Guest Name']} (Room {row['Room']}, Order {row['Order Number']})")
    return "\n".join(lines)


def cross_reference(image_paths: list[str], cleaned_xlsx_path: str) -> str:
    if not image_paths:
        return ""

    try:
        client = anthropic.Anthropic()
    except Exception as e:
        raise RuntimeError(
            "Screenshot cross-reference needs a Claude API credential. "
            "Set ANTHROPIC_API_KEY (see the app README) and try again."
        ) from e

    roster_text = build_roster_text(cleaned_xlsx_path)
    content = [_image_block(p) for p in image_paths]
    content.append({"type": "text", "text": INSTRUCTIONS + roster_text})

    try:
        response = client.messages.create(
            model=MODEL,
            max_tokens=2000,
            thinking={"type": "adaptive"},
            output_config={"effort": "high"},
            messages=[{"role": "user", "content": content}],
        )
    except anthropic.AuthenticationError as e:
        raise RuntimeError(
            "Claude API rejected the configured credential — check ANTHROPIC_API_KEY."
        ) from e
    except anthropic.APIStatusError as e:
        raise RuntimeError(f"Claude API error during cross-reference: {e.message}") from e
    except anthropic.APIConnectionError as e:
        raise RuntimeError(f"Could not reach the Claude API: {e}") from e
    except TypeError as e:
        if "authentication" in str(e).lower():
            raise RuntimeError(
                "Screenshot cross-reference needs a Claude API credential. "
                "Set ANTHROPIC_API_KEY (see the app README) and try again."
            ) from e
        raise

    if response.stop_reason == "refusal":
        raise RuntimeError("Claude declined to process the screenshots.")

    text_blocks = [b.text for b in response.content if b.type == "text"]
    return "\n".join(text_blocks).strip()
