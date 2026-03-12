"""
Grant Weekly/Monthly Performance Reporter → Slack

Tracks Accept Offer actions split by iOS and Android, with manually calculated
Total Actions, Total CPA, and Total CVR. Posts a formatted report to Slack
and attaches an Excel file with per-partner data.

Metrics tracked:
- Total Actions (Accept Offer: iOS + Android)
- Clicks
- Total Cost (Action Cost)
- Total CPA (Total Cost / Total Actions)
- Total CVR (Total Actions / Clicks)
- CPC (Total Cost / Clicks)
- iOS vs Android breakdown

Setup:
1. Set environment variables:
   - IMPACT_ACCOUNT_SID
   - IMPACT_AUTH_TOKEN
   - SLACK_BOT_TOKEN       (xoxb-... token with chat:write and files:write scopes)
   - SLACK_CHANNEL_ID      (channel ID to post to)
   - GRANT_CAMPAIGN_ID     (Impact campaign ID for Grant)

2. Schedule with cron (every Monday at 9am):
   0 9 * * 1 python3 /path/to/grant_slack_reporter.py
"""

import os
import sys
import csv
import io
import json
import time
import tempfile
import requests
from requests.auth import HTTPBasicAuth
from datetime import datetime, timedelta
from typing import Dict, Any, Optional
from calendar import monthrange

# =============================================================================
# CONFIGURATION
# =============================================================================

ACCOUNT_SID = os.getenv("IMPACT_ACCOUNT_SID")
AUTH_TOKEN = os.getenv("IMPACT_AUTH_TOKEN")
SLACK_BOT_TOKEN = os.getenv("SLACK_BOT_TOKEN")
SLACK_CHANNEL_ID = os.getenv("SLACK_CHANNEL_ID")
CAMPAIGN_ID = os.getenv("GRANT_CAMPAIGN_ID")
BASE_URL = f"https://api.impact.com/Advertisers/{ACCOUNT_SID}"

# Action classification config
# The Impact API returns ActionTrackerName (e.g., "iOS App", "Android App")
# and EventCode (e.g., "AcceptOffer", "AddDebitCard") as SEPARATE fields.
# We match on both to identify the Accept Offer events per platform.
#
# Override these via env vars if the names differ in your account:
IOS_TRACKER_NAME = os.getenv("GRANT_IOS_TRACKER_NAME", "ios")  # substring match in ActionTrackerName
ANDROID_TRACKER_NAME = os.getenv("GRANT_ANDROID_TRACKER_NAME", "android")  # substring match
ACCEPT_OFFER_EVENT_CODE = os.getenv("GRANT_ACCEPT_OFFER_EVENT_CODE", "acceptoffer")


def validate_config():
    missing = []
    if not ACCOUNT_SID:
        missing.append("IMPACT_ACCOUNT_SID")
    if not AUTH_TOKEN:
        missing.append("IMPACT_AUTH_TOKEN")
    if not SLACK_BOT_TOKEN:
        missing.append("SLACK_BOT_TOKEN")
    if not SLACK_CHANNEL_ID:
        missing.append("SLACK_CHANNEL_ID")
    if not CAMPAIGN_ID:
        missing.append("GRANT_CAMPAIGN_ID")
    if missing:
        raise ValueError(f"Missing required environment variables: {', '.join(missing)}")


# =============================================================================
# IMPACT.COM API FUNCTIONS
# =============================================================================

def get_auth() -> HTTPBasicAuth:
    return HTTPBasicAuth(ACCOUNT_SID, AUTH_TOKEN)


def get_week_range(weeks_back: int = 0) -> tuple:
    """Get Monday-Sunday date range. weeks_back=0 means last complete Mon-Sun week."""
    today = datetime.now()
    days_since_sunday = (today.weekday() + 1) % 7
    if days_since_sunday == 0:
        days_since_sunday = 7
    last_sunday = today - timedelta(days=days_since_sunday)
    end_date = last_sunday - timedelta(weeks=weeks_back)
    start_date = end_date - timedelta(days=6)
    return start_date.strftime("%Y-%m-%d"), end_date.strftime("%Y-%m-%d")


def get_month_range(months_back: int = 1) -> tuple:
    """Get first-last day date range for a given month."""
    today = datetime.now()
    year = today.year
    month = today.month - months_back
    while month <= 0:
        month += 12
        year -= 1
    first_day = datetime(year, month, 1)
    last_day_num = monthrange(year, month)[1]
    last_day = datetime(year, month, last_day_num)
    return first_day.strftime("%Y-%m-%d"), last_day.strftime("%Y-%m-%d")


def get_mtd_range() -> tuple:
    """Month-to-date: first day of current month to yesterday."""
    today = datetime.now()
    first_day = datetime(today.year, today.month, 1)
    yesterday = today - timedelta(days=1)
    return first_day.strftime("%Y-%m-%d"), yesterday.strftime("%Y-%m-%d")


def get_previous_mtd_range() -> tuple:
    """Previous month-to-date: first day of previous month to same day as yesterday."""
    today = datetime.now()
    yesterday = today - timedelta(days=1)
    day_of_month = yesterday.day
    year = today.year
    month = today.month - 1
    if month <= 0:
        month = 12
        year -= 1
    first_day = datetime(year, month, 1)
    last_day_of_prev_month = monthrange(year, month)[1]
    end_day = min(day_of_month, last_day_of_prev_month)
    end_date = datetime(year, month, end_day)
    return first_day.strftime("%Y-%m-%d"), end_date.strftime("%Y-%m-%d")


def should_run_mtd_analysis() -> bool:
    """Only run MTD partner outreach when day of month >= 7."""
    return datetime.now().day >= 7


def fetch_actions(start_date: str, end_date: str) -> list:
    """Fetch all actions for the Grant campaign within a date range."""
    actions = []
    page = 1
    page_size = 2000

    while True:
        params = {
            "CampaignId": CAMPAIGN_ID,
            "ActionDateStart": f"{start_date}T00:00:00Z",
            "ActionDateEnd": f"{end_date}T23:59:59Z",
            "PageSize": page_size,
            "Page": page
        }

        response = requests.get(
            f"{BASE_URL}/Actions",
            auth=get_auth(),
            params=params,
            headers={"Accept": "application/json"}
        )

        if response.status_code != 200:
            print(f"❌ API Error {response.status_code}: {response.text}")
            response.raise_for_status()

        data = response.json()
        batch = data.get("Actions", [])
        if not batch:
            break

        actions.extend(batch)
        if len(batch) < page_size:
            break
        page += 1

    return actions


def classify_action(action: dict) -> tuple:
    """
    Classify an action by platform ('ios', 'android', 'unknown') and event code.
    Returns (platform, event_code).
    """
    tracker_name = (action.get("ActionTrackerName", "") or "").lower()
    event_code = (action.get("EventCode", "") or action.get("EventType", "") or "").lower()

    if IOS_TRACKER_NAME.lower() in tracker_name:
        platform = "ios"
    elif ANDROID_TRACKER_NAME.lower() in tracker_name:
        platform = "android"
    else:
        platform = "unknown"

    return platform, event_code


def fetch_all_actions(start_date: str, end_date: str) -> tuple:
    """
    Fetch all actions for the Grant campaign and split into iOS and Android Accept Offer.
    Returns (ios_actions, android_actions).
    """
    print(f"   📥 Fetching all Grant actions...")
    all_actions = fetch_actions(start_date, end_date)
    print(f"      Found {len(all_actions)} total actions")

    # Log the first action's fields for debugging
    if all_actions:
        sample = all_actions[0]
        type_fields = {k: v for k, v in sample.items()
                       if any(t in k.lower() for t in ["type", "tracker", "event", "name", "code"])}
        print(f"      📋 Action type fields: {type_fields}")
        # Log cost/payout fields
        cost_fields = {k: v for k, v in sample.items()
                       if any(t in k.lower() for t in ["payout", "cost", "amount", "price", "revenue", "commission"])}
        print(f"      💰 Cost fields: {cost_fields}")
        # Log ALL field names for full visibility
        print(f"      📋 All fields: {list(sample.keys())}")

    # Discover all unique (platform, event_code) combinations
    combo_counts = {}
    for action in all_actions:
        platform, event_code = classify_action(action)
        key = (platform, event_code)
        combo_counts[key] = combo_counts.get(key, 0) + 1

    print(f"      📋 All action types found:")
    for (platform, event_code), count in sorted(combo_counts.items(), key=lambda x: -x[1]):
        print(f"         {platform} / {event_code}: {count}")

    # Filter to Accept Offer events only
    accept_code = ACCEPT_OFFER_EVENT_CODE.lower().strip()

    ios_actions = []
    android_actions = []

    for action in all_actions:
        platform, event_code = classify_action(action)

        # If ACCEPT_OFFER_EVENT_CODE is set, filter by it
        # If not set, include ALL actions for each platform (user can refine later)
        if accept_code and accept_code not in event_code:
            continue

        if platform == "ios":
            ios_actions.append(action)
        elif platform == "android":
            android_actions.append(action)

    print(f"      📱 iOS Accept Offer: {len(ios_actions)}")
    print(f"      🤖 Android Accept Offer: {len(android_actions)}")
    if not accept_code:
        print(f"      ⚠️  GRANT_ACCEPT_OFFER_EVENT_CODE not set — including ALL events per platform.")
        print(f"         Set this env var to the correct event code from the list above to filter.")

    return ios_actions, android_actions


def fetch_media_partner_stats(start_date: str, end_date: str) -> Dict[str, Dict]:
    """
    Fetch aggregated stats (clicks, cost) by partner via ReportExport.
    Uses Performance by Partner report.
    """
    partner_stats = {}
    report_id = "att_adv_performance_by_media_pm_only"

    params = {
        "START_DATE": start_date,
        "END_DATE": end_date,
        "SUBAID": CAMPAIGN_ID,
    }

    try:
        print(f"   🔍 Fetching clicks/cost via Performance by Partner report...")
        response = requests.get(
            f"{BASE_URL}/ReportExport/{report_id}",
            auth=get_auth(),
            params=params,
            headers={"Accept": "application/json"}
        )

        if response.status_code != 200:
            print(f"   ⚠️  ReportExport failed: {response.status_code} - {response.text[:200]}")
            return {}

        data = response.json()
        queued_uri = data.get("QueuedUri")

        if not queued_uri:
            print(f"   ⚠️  No QueuedUri returned. Response: {data}")
            return {}

        poll_url = f"https://api.impact.com{queued_uri}"
        print(f"   ⏳ Job queued, polling: {poll_url}")
        job_status = "UNKNOWN"

        for attempt in range(60):
            status_response = requests.get(
                poll_url,
                auth=get_auth(),
                headers={"Accept": "application/json"}
            )

            if status_response.status_code != 200:
                if attempt == 0:
                    # Log full detail on first failure to help debug
                    print(f"   ⚠️  Poll failed: {status_response.status_code} - {status_response.text[:300]}")
                else:
                    print(f"   ⚠️  Poll attempt {attempt + 1}/60 failed: {status_response.status_code}")
                time.sleep(3)
                continue

            job_data = status_response.json()
            job_status = job_data.get("Status", "").upper()

            if attempt % 5 == 0:
                print(f"   ⏳ Attempt {attempt + 1}/60 - Status: {job_status}")

            if job_status == "COMPLETED":
                result_uri = job_data.get("ResultUri")
                if result_uri:
                    dl_response = requests.get(
                        f"https://api.impact.com{result_uri}",
                        auth=get_auth(),
                        headers={"Accept": "application/json"}
                    )

                    if dl_response.status_code == 200:
                        content_type = dl_response.headers.get("Content-Type", "")
                        if "json" in content_type:
                            records = dl_response.json().get("Records", [])
                        else:
                            reader = csv.DictReader(io.StringIO(dl_response.text))
                            records = list(reader)

                        if records:
                            print(f"   📋 Fields: {list(records[0].keys())}")
                            total_clicks = 0
                            total_cost = 0

                            for record in records:
                                partner = (
                                    record.get("Media") or
                                    record.get("Partner") or
                                    record.get("Media_Name") or
                                    record.get("partner_name") or
                                    "Unknown"
                                )
                                clicks = record.get("Clicks") or record.get("clicks") or 0
                                cost = record.get("TotalCost") or record.get("ActionCost") or 0
                                revenue = record.get("Revenue") or record.get("revenue") or 0
                                actions = record.get("Actions") or record.get("actions") or 0

                                if clicks and str(clicks).strip():
                                    click_count = int(float(clicks))
                                    cost_value = float(cost) if cost and str(cost).strip() else 0
                                    revenue_value = float(revenue) if revenue and str(revenue).strip() else 0
                                    action_count = int(float(actions)) if actions and str(actions).strip() else 0
                                    total_clicks += click_count
                                    total_cost += cost_value
                                    partner_stats[partner] = {
                                        "clicks": click_count,
                                        "cost": cost_value,
                                        "revenue": revenue_value,
                                        "actions_all": action_count,
                                    }

                            print(f"   ✅ Total clicks: {total_clicks:,}, Total cost: ${total_cost:,.2f} across {len(partner_stats)} partners")

                            if total_clicks > 0:
                                return partner_stats
                        else:
                            print(f"   ⚠️  No records in download response")
                    else:
                        print(f"   ⚠️  Download failed: {dl_response.status_code} - {dl_response.text[:200]}")
                else:
                    print(f"   ⚠️  No ResultUri in completed job")
                break

            elif job_status in ["FAILED", "CANCELLED", "ERROR"]:
                print(f"   ❌ Job failed: {job_data.get('StatusMessage')}")
                break

            time.sleep(3)
        else:
            print(f"   ⚠️  Job timed out after 60 attempts. Last status: {job_status}")

    except Exception as e:
        print(f"   ⚠️  Error fetching partner stats: {e}")
        import traceback
        traceback.print_exc()

    return {}


def fetch_daily_click_stats(start_date: str, end_date: str) -> Dict[str, Dict]:
    """
    Fetch daily clicks/cost via the Performance by Day report.
    Returns {date_str: {"clicks": N, "cost": $, "revenue": $}}.
    """
    daily_stats = {}
    report_id = "att_adv_performance_by_day"

    params = {
        "START_DATE": start_date,
        "END_DATE": end_date,
        "SUBAID": CAMPAIGN_ID,
    }

    try:
        print(f"   🔍 Fetching daily clicks/cost via Performance by Day report...")
        response = requests.get(
            f"{BASE_URL}/ReportExport/{report_id}",
            auth=get_auth(),
            params=params,
            headers={"Accept": "application/json"}
        )

        if response.status_code != 200:
            print(f"   ⚠️  Daily ReportExport failed: {response.status_code} - {response.text[:200]}")
            return {}

        data = response.json()
        queued_uri = data.get("QueuedUri")

        if not queued_uri:
            print(f"   ⚠️  No QueuedUri returned for daily report. Response: {data}")
            return {}

        poll_url = f"https://api.impact.com{queued_uri}"
        print(f"   ⏳ Daily report job queued, polling: {poll_url}")

        for attempt in range(60):
            status_response = requests.get(
                poll_url,
                auth=get_auth(),
                headers={"Accept": "application/json"}
            )

            if status_response.status_code != 200:
                if attempt == 0:
                    print(f"   ⚠️  Poll failed: {status_response.status_code} - {status_response.text[:300]}")
                time.sleep(3)
                continue

            job_data = status_response.json()
            job_status = job_data.get("Status", "").upper()

            if attempt % 5 == 0:
                print(f"   ⏳ Daily report attempt {attempt + 1}/60 - Status: {job_status}")

            if job_status == "COMPLETED":
                result_uri = job_data.get("ResultUri")
                if result_uri:
                    dl_response = requests.get(
                        f"https://api.impact.com{result_uri}",
                        auth=get_auth(),
                        headers={"Accept": "application/json"}
                    )

                    if dl_response.status_code == 200:
                        content_type = dl_response.headers.get("Content-Type", "")
                        if "json" in content_type:
                            records = dl_response.json().get("Records", [])
                        else:
                            reader = csv.DictReader(io.StringIO(dl_response.text))
                            records = list(reader)

                        if records:
                            print(f"   📋 Daily report fields: {list(records[0].keys())}")
                            for record in records:
                                # Try common date field names
                                date_val = (
                                    record.get("Date") or
                                    record.get("ActionDate") or
                                    record.get("date") or
                                    record.get("Day") or
                                    ""
                                )
                                if not date_val:
                                    continue

                                # Normalize date to YYYY-MM-DD
                                try:
                                    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%Y-%m-%dT%H:%M:%SZ"):
                                        try:
                                            parsed = datetime.strptime(date_val[:10], fmt)
                                            date_key = parsed.strftime("%Y-%m-%d")
                                            break
                                        except ValueError:
                                            continue
                                    else:
                                        date_key = date_val[:10]
                                except Exception:
                                    date_key = date_val[:10]

                                clicks = record.get("Clicks") or record.get("clicks") or 0
                                cost = record.get("TotalCost") or record.get("ActionCost") or record.get("Cost") or 0
                                revenue = record.get("Revenue") or record.get("revenue") or 0

                                try:
                                    daily_stats[date_key] = {
                                        "clicks": int(float(clicks)) if clicks and str(clicks).strip() else 0,
                                        "cost": float(cost) if cost and str(cost).strip() else 0,
                                        "revenue": float(revenue) if revenue and str(revenue).strip() else 0,
                                    }
                                except (ValueError, TypeError):
                                    pass

                            print(f"   ✅ Daily stats for {len(daily_stats)} days")
                        else:
                            print(f"   ⚠️  No records in daily report")
                    else:
                        print(f"   ⚠️  Daily report download failed: {dl_response.status_code}")
                break

            elif job_status in ["FAILED", "CANCELLED", "ERROR"]:
                print(f"   ❌ Daily report job failed: {job_data.get('StatusMessage')}")
                break

            time.sleep(3)
        else:
            print(f"   ⚠️  Daily report job timed out")

    except Exception as e:
        print(f"   ⚠️  Error fetching daily click stats: {e}")
        import traceback
        traceback.print_exc()

    return daily_stats


def aggregate_actions_by_day(ios_actions: list, android_actions: list) -> Dict[str, Dict]:
    """
    Group iOS/Android Accept Offer actions by date.
    Returns {date_str: {"ios": count, "android": count, "cost": $, "revenue": $}}.
    """
    daily = {}

    for action in ios_actions:
        status = (action.get("State", "") or "").lower()
        if status in ["reversed", "rejected"]:
            continue
        action_date = action.get("ActionDate", "") or action.get("EventDate", "") or ""
        if not action_date:
            continue
        date_key = action_date[:10]  # YYYY-MM-DD
        if date_key not in daily:
            daily[date_key] = {"ios": 0, "android": 0, "cost": 0.0, "revenue": 0.0}
        daily[date_key]["ios"] += 1
        payout = action.get("Payout") or action.get("IntendedPayout") or action.get("ActionCost") or 0
        amount = action.get("Amount") or action.get("Revenue") or 0
        try:
            daily[date_key]["cost"] += float(payout)
            daily[date_key]["revenue"] += float(amount)
        except (ValueError, TypeError):
            pass

    for action in android_actions:
        status = (action.get("State", "") or "").lower()
        if status in ["reversed", "rejected"]:
            continue
        action_date = action.get("ActionDate", "") or action.get("EventDate", "") or ""
        if not action_date:
            continue
        date_key = action_date[:10]
        if date_key not in daily:
            daily[date_key] = {"ios": 0, "android": 0, "cost": 0.0, "revenue": 0.0}
        daily[date_key]["android"] += 1
        payout = action.get("Payout") or action.get("IntendedPayout") or action.get("ActionCost") or 0
        amount = action.get("Amount") or action.get("Revenue") or 0
        try:
            daily[date_key]["cost"] += float(payout)
            daily[date_key]["revenue"] += float(amount)
        except (ValueError, TypeError):
            pass

    return daily


def build_daily_data(
    ios_actions: list,
    android_actions: list,
    daily_click_stats: Dict[str, Dict],
    start_date: str,
    end_date: str,
) -> list:
    """
    Build daily performance rows combining action counts and click stats.
    Returns list of dicts sorted by date, matching the sample spreadsheet columns:
    Date, Clicks, iOS Actions, Android Actions, Revenue, Action Cost, Total Cost,
    CPC, Total Actions, Total CPA, Total CVR.
    """
    daily_actions = aggregate_actions_by_day(ios_actions, android_actions)

    # Build rows for each day in the range
    start = datetime.strptime(start_date, "%Y-%m-%d")
    end = datetime.strptime(end_date, "%Y-%m-%d")
    rows = []

    current = start
    while current <= end:
        date_key = current.strftime("%Y-%m-%d")
        actions_data = daily_actions.get(date_key, {"ios": 0, "android": 0, "cost": 0.0, "revenue": 0.0})
        click_data = daily_click_stats.get(date_key, {"clicks": 0, "cost": 0, "revenue": 0})

        ios_count = actions_data["ios"]
        android_count = actions_data["android"]
        total_actions = ios_count + android_count
        # Use action-level cost if available, fall back to report cost
        action_cost = actions_data["cost"] if actions_data["cost"] > 0 else click_data.get("cost", 0)
        revenue = actions_data["revenue"] if actions_data["revenue"] > 0 else click_data.get("revenue", 0)
        clicks = click_data.get("clicks", 0)

        total_cost = action_cost
        cpc = total_cost / clicks if clicks > 0 else 0
        total_cpa = total_cost / total_actions if total_actions > 0 else 0
        total_cvr = total_actions / clicks if clicks > 0 else 0

        rows.append({
            "date": current,
            "date_str": current.strftime("%b %-d, %Y"),
            "clicks": clicks,
            "ios_actions": ios_count,
            "android_actions": android_count,
            "revenue": revenue,
            "action_cost": action_cost,
            "total_cost": total_cost,
            "cpc": cpc,
            "total_actions": total_actions,
            "total_cpa": total_cpa,
            "total_cvr": total_cvr,
        })

        current += timedelta(days=1)

    return rows


# =============================================================================
# DATA PROCESSING
# =============================================================================

def count_actions_by_partner(actions: list) -> Dict[str, dict]:
    """
    Count non-reversed actions by partner AND extract cost/payout per partner.
    Returns {partner: {"count": N, "cost": $, "revenue": $}}.
    """
    partner_data = {}
    for action in actions:
        partner = action.get("MediaPartnerName", "Unknown")
        status = (action.get("State", "") or "").lower()
        if status in ["reversed", "rejected"]:
            continue

        if partner not in partner_data:
            partner_data[partner] = {"count": 0, "cost": 0.0, "revenue": 0.0}

        partner_data[partner]["count"] += 1

        # Extract cost/payout from the action
        # Impact API typically uses Payout (advertiser cost) and Amount (sale amount)
        payout = action.get("Payout") or action.get("IntendedPayout") or action.get("ActionCost") or 0
        amount = action.get("Amount") or action.get("Revenue") or 0
        try:
            partner_data[partner]["cost"] += float(payout)
            partner_data[partner]["revenue"] += float(amount)
        except (ValueError, TypeError):
            pass

    return partner_data


def process_metrics(
    ios_actions: list,
    android_actions: list,
    partner_stats: Dict[str, Dict]
) -> Dict[str, Any]:
    """
    Process raw data into Grant metrics.

    - iOS/Android action counts AND cost come from Actions API
    - Clicks come from Performance by Partner report (if available)
    - Total Actions, Total CPA, Total CVR are calculated
    """
    ios_by_partner = count_actions_by_partner(ios_actions)
    android_by_partner = count_actions_by_partner(android_actions)

    all_partners = set(ios_by_partner.keys()) | set(android_by_partner.keys()) | set(partner_stats.keys())

    partner_metrics = {}
    total_ios = 0
    total_android = 0
    total_cost = 0
    total_clicks = 0
    total_revenue = 0

    for partner in all_partners:
        ios_data = ios_by_partner.get(partner, {"count": 0, "cost": 0, "revenue": 0})
        android_data = android_by_partner.get(partner, {"count": 0, "cost": 0, "revenue": 0})
        ios_count = ios_data["count"]
        android_count = android_data["count"]

        # Cost from Actions API (sum of iOS + Android payouts for this partner)
        action_cost = ios_data["cost"] + android_data["cost"]
        action_revenue = ios_data["revenue"] + android_data["revenue"]

        # Clicks from ReportExport (if available), cost falls back to actions
        stats = partner_stats.get(partner, {})
        clicks = stats.get("clicks", 0)
        cost = action_cost if action_cost > 0 else stats.get("cost", 0)
        revenue = action_revenue if action_revenue > 0 else stats.get("revenue", 0)
        actions_all = stats.get("actions_all", 0)

        partner_total_actions = ios_count + android_count
        partner_cpa = cost / partner_total_actions if partner_total_actions > 0 else None
        partner_cvr = (partner_total_actions / clicks * 100) if clicks > 0 else None
        partner_cpc = cost / clicks if clicks > 0 else None
        ios_cvr = (ios_count / clicks * 100) if clicks > 0 else None
        android_cvr = (android_count / clicks * 100) if clicks > 0 else None

        # Per-platform CPA from Impact (cost split proportionally if needed)
        # Impact provides these directly, but from the Actions API we calculate ourselves
        ios_cpa = cost * (ios_count / partner_total_actions) / ios_count if ios_count > 0 and partner_total_actions > 0 else None
        android_cpa = cost * (android_count / partner_total_actions) / android_count if android_count > 0 and partner_total_actions > 0 else None
        # Simplification: if we're splitting cost proportionally, per-platform CPA = total CPA
        # The actual per-platform CPA may differ based on different payout rates
        # We'll use the overall CPA for now and can refine if Impact provides per-tracker cost

        partner_metrics[partner] = {
            "ios_actions": ios_count,
            "android_actions": android_count,
            "total_actions": partner_total_actions,
            "clicks": clicks,
            "cost": cost,
            "revenue": revenue,
            "actions_all": actions_all,
            "cpa": partner_cpa,
            "cvr": partner_cvr,
            "cpc": partner_cpc,
            "ios_cvr": ios_cvr,
            "android_cvr": android_cvr,
        }

        total_ios += ios_count
        total_android += android_count
        total_cost += cost
        total_clicks += clicks
        total_revenue += revenue

    total_actions = total_ios + total_android
    overall_cpa = total_cost / total_actions if total_actions > 0 else None
    overall_cvr = (total_actions / total_clicks * 100) if total_clicks > 0 else None
    overall_cpc = total_cost / total_clicks if total_clicks > 0 else None

    return {
        "total_actions": total_actions,
        "ios_actions": total_ios,
        "android_actions": total_android,
        "clicks": total_clicks,
        "total_cost": total_cost,
        "total_revenue": total_revenue,
        "cpa": overall_cpa,
        "cvr": overall_cvr,
        "cpc": overall_cpc,
        "partner_metrics": partner_metrics,
    }


def get_top_partners(metrics: Dict, n: int = 10) -> list:
    """Get top N partners by total actions (Accept Offer)."""
    partner_metrics = metrics.get("partner_metrics", {})
    sorted_partners = sorted(
        partner_metrics.items(),
        key=lambda x: x[1].get("total_actions", 0),
        reverse=True
    )
    return [p[0] for p in sorted_partners[:n] if p[1].get("total_actions", 0) > 0]


def identify_new_top_partners(current_top: list, historical_tops: list) -> list:
    """Partners in current top 10 that weren't in top 10 for any historical period."""
    historical_set = set()
    for period_top in historical_tops:
        historical_set.update(period_top)
    return [p for p in current_top if p not in historical_set]


def calculate_changes(current: Dict, previous: Dict) -> Dict[str, Any]:
    """Calculate WoW/MoM changes for each metric."""
    def calc_change(curr, prev):
        if curr is None or prev is None:
            return {"current": curr, "previous": prev, "change_pct": None, "change_abs": None}
        if prev == 0:
            pct = None if curr == 0 else float('inf')
            return {"current": curr, "previous": prev, "change_pct": pct, "change_abs": curr - prev}
        pct = ((curr - prev) / prev) * 100
        return {"current": curr, "previous": prev, "change_pct": pct, "change_abs": curr - prev}

    return {
        "total_actions": calc_change(current["total_actions"], previous["total_actions"]),
        "ios_actions": calc_change(current["ios_actions"], previous["ios_actions"]),
        "android_actions": calc_change(current["android_actions"], previous["android_actions"]),
        "clicks": calc_change(current["clicks"], previous["clicks"]),
        "total_cost": calc_change(current["total_cost"], previous["total_cost"]),
        "cpa": calc_change(current["cpa"], previous["cpa"]),
        "cvr": calc_change(current["cvr"], previous["cvr"]),
        "cpc": calc_change(current["cpc"], previous["cpc"]),
    }


def identify_partner_drivers(current_metrics: Dict, previous_metrics: Dict) -> Dict[str, list]:
    """Identify which partners drove the biggest changes in key metrics."""
    current_partners = current_metrics["partner_metrics"]
    previous_partners = previous_metrics["partner_metrics"]
    all_partners = set(current_partners.keys()) | set(previous_partners.keys())

    total_current_actions = current_metrics.get("total_actions", 0)
    total_prev_actions = previous_metrics.get("total_actions", 0)
    total_current_clicks = current_metrics.get("clicks", 0)
    total_prev_clicks = previous_metrics.get("clicks", 0)
    total_current_cost = current_metrics.get("total_cost", 0)
    total_prev_cost = previous_metrics.get("total_cost", 0)

    partner_changes = []
    for partner in all_partners:
        curr = current_partners.get(partner, {})
        prev = previous_partners.get(partner, {})

        curr_actions = curr.get("total_actions", 0)
        prev_actions = prev.get("total_actions", 0)
        curr_cost = curr.get("cost", 0)
        prev_cost = prev.get("cost", 0)
        curr_clicks = curr.get("clicks", 0)
        prev_clicks = prev.get("clicks", 0)

        actions_change = curr_actions - prev_actions
        curr_cpa = curr_cost / curr_actions if curr_actions > 0 else 0
        prev_cpa = prev_cost / prev_actions if prev_actions > 0 else 0
        cpa_change = curr_cpa - prev_cpa
        cost_share = curr_cost / total_current_cost if total_current_cost > 0 else 0
        cpa_impact = cpa_change * cost_share

        curr_cvr = (curr_actions / curr_clicks * 100) if curr_clicks > 0 else 0
        prev_cvr = (prev_actions / prev_clicks * 100) if prev_clicks > 0 else 0
        cvr_change = curr_cvr - prev_cvr
        clicks_share = curr_clicks / total_current_clicks if total_current_clicks > 0 else 0
        cvr_impact = cvr_change * clicks_share

        partner_changes.append({
            "partner": partner,
            "actions_change": actions_change,
            "actions_current": curr_actions,
            "cost_change": curr_cost - prev_cost,
            "clicks_change": curr_clicks - prev_clicks,
            "cpa_change": cpa_change,
            "cpa_impact": cpa_impact,
            "curr_cpa": curr_cpa,
            "prev_cpa": prev_cpa,
            "cvr_change": cvr_change,
            "cvr_impact": cvr_impact,
            "curr_cvr": curr_cvr,
            "prev_cvr": prev_cvr,
        })

    # Overall trend direction
    overall_actions_change = total_current_actions - total_prev_actions
    overall_cpa_change = (total_current_cost / total_current_actions if total_current_actions > 0 else 0) - \
                         (total_prev_cost / total_prev_actions if total_prev_actions > 0 else 0)
    overall_cvr_change = (total_current_actions / total_current_clicks * 100 if total_current_clicks > 0 else 0) - \
                         (total_prev_actions / total_prev_clicks * 100 if total_prev_clicks > 0 else 0)

    # Actions movers
    if overall_actions_change >= 0:
        actions_movers = sorted(partner_changes, key=lambda x: x["actions_change"], reverse=True)[:3]
    else:
        actions_movers = sorted(partner_changes, key=lambda x: x["actions_change"])[:3]

    # CPA movers
    if overall_cpa_change >= 0:
        cpa_movers = sorted(partner_changes, key=lambda x: x["cpa_impact"], reverse=True)[:3]
    else:
        cpa_movers = sorted(partner_changes, key=lambda x: x["cpa_impact"])[:3]

    # CVR movers
    if overall_cvr_change >= 0:
        cvr_movers = sorted(partner_changes, key=lambda x: x["cvr_impact"], reverse=True)[:3]
    else:
        cvr_movers = sorted(partner_changes, key=lambda x: x["cvr_impact"])[:3]

    # Filter out negligible changes
    actions_movers = [p for p in actions_movers if p["actions_change"] != 0]
    cpa_movers = [p for p in cpa_movers if abs(p["cpa_impact"]) > 0.01]
    cvr_movers = [p for p in cvr_movers if abs(p["cvr_impact"]) > 0.01]

    return {
        "actions": actions_movers,
        "cpa": cpa_movers,
        "cvr": cvr_movers,
    }


def identify_partners_for_outreach(
    current_ios: list, current_android: list,
    previous_ios: list, previous_android: list,
    prev_month_ios: list, prev_month_android: list
) -> list:
    """Identify top 20 partners (by prev month volume) with >25% MTD decline."""
    def combined_counts(ios_actions, android_actions):
        ios_data = count_actions_by_partner(ios_actions)
        android_data = count_actions_by_partner(android_actions)
        combined = {}
        for p in set(ios_data.keys()) | set(android_data.keys()):
            combined[p] = ios_data.get(p, {}).get("count", 0) + android_data.get(p, {}).get("count", 0)
        return combined

    current_counts = combined_counts(current_ios, current_android)
    previous_counts = combined_counts(previous_ios, previous_android)
    prev_month_counts = combined_counts(prev_month_ios, prev_month_android)

    top_20_previous = sorted(prev_month_counts.items(), key=lambda x: x[1], reverse=True)[:20]
    top_20_partners = [p[0] for p in top_20_previous]

    partners_for_outreach = []
    for partner in top_20_partners:
        current = current_counts.get(partner, 0)
        previous = previous_counts.get(partner, 0)
        prev_month_total = prev_month_counts.get(partner, 0)

        if previous > 0:
            pct_change = ((current - previous) / previous) * 100
            if pct_change <= -25:
                partners_for_outreach.append({
                    "partner": partner,
                    "current_mtd": current,
                    "previous_mtd": previous,
                    "pct_change": pct_change,
                    "prev_month_total": prev_month_total,
                    "current_month": current,
                    "previous_month": previous,
                })

    partners_for_outreach.sort(key=lambda x: x["current_mtd"] - x["previous_mtd"])
    return partners_for_outreach


# =============================================================================
# EXCEL GENERATION
# =============================================================================

def generate_excel(metrics: Dict, date_range: tuple, prev_metrics: Dict = None, daily_data: list = None) -> str:
    """
    Generate an Excel file with per-partner Grant data and optional daily performance tab.
    Returns the path to the temporary Excel file.
    """
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
    from openpyxl.chart import LineChart, Reference
    from openpyxl.chart.label import DataLabelList
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    start_date, end_date = date_range
    ws.title = f"Grant {start_date} to {end_date}"

    # Styles
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    calc_header_fill = PatternFill(start_color="548235", end_color="548235", fill_type="solid")
    header_alignment = Alignment(horizontal="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    # Column headers
    impact_headers = [
        "Partner", "Clicks", "Actions (All)", "Actions - Accept Offer (iOS)",
        "Actions - Accept Offer (Android)", "Revenue", "Action Cost",
        "CPA (Android)", "CPA (iOS)",
        "CVR - Accept Offer (iOS)", "CVR - Accept Offer (Android)",
        "Total Cost", "CPC",
    ]
    calc_headers = [
        "Total Actions", "Total CPA", "Total CVR",
    ]

    all_headers = impact_headers + calc_headers

    # Write headers
    for col_idx, header in enumerate(all_headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = thin_border
        if col_idx <= len(impact_headers):
            cell.fill = header_fill
        else:
            cell.fill = calc_header_fill

    # Sort partners by total actions descending
    partner_metrics = metrics.get("partner_metrics", {})
    sorted_partners = sorted(
        partner_metrics.items(),
        key=lambda x: x[1].get("total_actions", 0),
        reverse=True
    )

    # Write data rows
    currency_fmt = '$#,##0.00'
    pct_fmt = '0.00%'
    number_fmt = '#,##0'

    for row_idx, (partner, pm) in enumerate(sorted_partners, 2):
        total_actions = pm.get("total_actions", 0)
        ios_actions = pm.get("ios_actions", 0)
        android_actions = pm.get("android_actions", 0)
        clicks = pm.get("clicks", 0)
        cost = pm.get("cost", 0)
        revenue = pm.get("revenue", 0)
        actions_all = pm.get("actions_all", 0)

        # Per-platform CPA (cost split by action share)
        android_cpa = cost * (android_actions / total_actions) / android_actions if android_actions > 0 and total_actions > 0 else 0
        ios_cpa = cost * (ios_actions / total_actions) / ios_actions if ios_actions > 0 and total_actions > 0 else 0

        ios_cvr = ios_actions / clicks if clicks > 0 else 0
        android_cvr = android_actions / clicks if clicks > 0 else 0
        cpc = cost / clicks if clicks > 0 else 0
        total_cpa = cost / total_actions if total_actions > 0 else 0
        total_cvr = total_actions / clicks if clicks > 0 else 0

        row_data = [
            partner,
            clicks,
            actions_all,
            ios_actions,
            android_actions,
            revenue,
            cost,
            android_cpa,
            ios_cpa,
            ios_cvr,
            android_cvr,
            cost,  # Total Cost = Action Cost
            cpc,
            # Calculated columns
            total_actions,
            total_cpa,
            total_cvr,
        ]

        for col_idx, value in enumerate(row_data, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border

            # Apply number formatting
            if col_idx in (2, 3, 4, 5, 14):  # Clicks, Actions, Total Actions
                cell.number_format = number_fmt
            elif col_idx in (6, 7, 8, 9, 12, 15):  # Currency columns
                cell.number_format = currency_fmt
            elif col_idx in (10, 11, 16):  # Percentage columns
                cell.number_format = pct_fmt

    # Auto-size columns
    for col_idx in range(1, len(all_headers) + 1):
        max_length = len(str(ws.cell(row=1, column=col_idx).value or ""))
        for row_idx in range(2, ws.max_row + 1):
            cell_value = ws.cell(row=row_idx, column=col_idx).value
            if cell_value is not None:
                max_length = max(max_length, len(str(cell_value)))
        ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = min(max_length + 4, 25)

    # Add a summary row if we have previous week data
    if prev_metrics:
        ws_summary = wb.create_sheet("WoW Summary")
        summary_headers = ["Metric", "Current", "Previous", "Change %"]
        for col_idx, header in enumerate(summary_headers, 1):
            cell = ws_summary.cell(row=1, column=col_idx, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border

        summary_rows = [
            ("Total Actions (Accept Offer)", metrics["total_actions"], prev_metrics["total_actions"]),
            ("  iOS Actions", metrics["ios_actions"], prev_metrics["ios_actions"]),
            ("  Android Actions", metrics["android_actions"], prev_metrics["android_actions"]),
            ("Clicks", metrics["clicks"], prev_metrics["clicks"]),
            ("Total Cost", metrics["total_cost"], prev_metrics["total_cost"]),
            ("Total CPA", metrics["cpa"], prev_metrics["cpa"]),
            ("Total CVR", metrics["cvr"], prev_metrics["cvr"]),
            ("CPC", metrics["cpc"], prev_metrics["cpc"]),
        ]

        for row_idx, (label, curr, prev) in enumerate(summary_rows, 2):
            ws_summary.cell(row=row_idx, column=1, value=label).border = thin_border
            ws_summary.cell(row=row_idx, column=2, value=curr).border = thin_border
            ws_summary.cell(row=row_idx, column=3, value=prev).border = thin_border
            if curr is not None and prev is not None and prev != 0:
                change_pct = ((curr - prev) / prev) * 100
                ws_summary.cell(row=row_idx, column=4, value=f"{change_pct:+.1f}%").border = thin_border
            else:
                ws_summary.cell(row=row_idx, column=4, value="N/A").border = thin_border

            # Format currency rows
            if label in ("Total Cost", "Total CPA", "CPC"):
                ws_summary.cell(row=row_idx, column=2).number_format = currency_fmt
                ws_summary.cell(row=row_idx, column=3).number_format = currency_fmt
            elif label == "Total CVR":
                ws_summary.cell(row=row_idx, column=2).number_format = '0.00%'
                ws_summary.cell(row=row_idx, column=3).number_format = '0.00%'
            else:
                ws_summary.cell(row=row_idx, column=2).number_format = number_fmt
                ws_summary.cell(row=row_idx, column=3).number_format = number_fmt

        for col_idx in range(1, 5):
            ws_summary.column_dimensions[ws_summary.cell(row=1, column=col_idx).column_letter].width = 30

    # --- Daily Performance tab ---
    if daily_data:
        ws_daily = wb.create_sheet("Daily Performance")

        # Section labels row (row 1): "Pulled from Impact" and "Individually Calculated"
        impact_label_cell = ws_daily.cell(row=1, column=1, value="Pulled from Impact")
        impact_label_cell.font = Font(bold=True)
        calc_label_cell = ws_daily.cell(row=1, column=9, value="Individually Calculated")
        calc_label_cell.font = Font(bold=True)

        # Column headers (row 2)
        daily_headers = [
            "Date", "Clicks",
            "Actions - Accept Offer (iOS App)",
            "Actions - Accept Offer (Android App)",
            "Revenue", "Action Cost", "Total Cost", "CPC",
            "Total Actions", "Total CPA", "Total CVR",
        ]
        for col_idx, header in enumerate(daily_headers, 1):
            cell = ws_daily.cell(row=2, column=col_idx, value=header)
            cell.font = header_font
            cell.alignment = header_alignment
            cell.border = thin_border
            # First 8 columns are "from Impact", last 3 are calculated
            if col_idx <= 8:
                cell.fill = header_fill
            else:
                cell.fill = calc_header_fill

        # Data rows (starting row 3)
        for row_idx, day in enumerate(daily_data, 3):
            ws_daily.cell(row=row_idx, column=1, value=day["date_str"]).border = thin_border
            ws_daily.cell(row=row_idx, column=2, value=day["clicks"]).border = thin_border
            ws_daily.cell(row=row_idx, column=2).number_format = number_fmt
            ws_daily.cell(row=row_idx, column=3, value=day["ios_actions"]).border = thin_border
            ws_daily.cell(row=row_idx, column=3).number_format = number_fmt
            ws_daily.cell(row=row_idx, column=4, value=day["android_actions"]).border = thin_border
            ws_daily.cell(row=row_idx, column=4).number_format = number_fmt
            ws_daily.cell(row=row_idx, column=5, value=day["revenue"]).border = thin_border
            ws_daily.cell(row=row_idx, column=5).number_format = currency_fmt
            ws_daily.cell(row=row_idx, column=6, value=day["action_cost"]).border = thin_border
            ws_daily.cell(row=row_idx, column=6).number_format = currency_fmt
            ws_daily.cell(row=row_idx, column=7, value=day["total_cost"]).border = thin_border
            ws_daily.cell(row=row_idx, column=7).number_format = currency_fmt
            ws_daily.cell(row=row_idx, column=8, value=day["cpc"]).border = thin_border
            ws_daily.cell(row=row_idx, column=8).number_format = currency_fmt
            ws_daily.cell(row=row_idx, column=9, value=day["total_actions"]).border = thin_border
            ws_daily.cell(row=row_idx, column=9).number_format = number_fmt
            ws_daily.cell(row=row_idx, column=10, value=day["total_cpa"]).border = thin_border
            ws_daily.cell(row=row_idx, column=10).number_format = currency_fmt
            ws_daily.cell(row=row_idx, column=11, value=day["total_cvr"]).border = thin_border
            ws_daily.cell(row=row_idx, column=11).number_format = pct_fmt

        # Auto-size daily columns
        for col_idx in range(1, len(daily_headers) + 1):
            max_length = len(str(ws_daily.cell(row=2, column=col_idx).value or ""))
            for row_idx in range(3, 3 + len(daily_data)):
                cell_value = ws_daily.cell(row=row_idx, column=col_idx).value
                if cell_value is not None:
                    max_length = max(max_length, len(str(cell_value)))
            col_letter = get_column_letter(col_idx)
            ws_daily.column_dimensions[col_letter].width = min(max_length + 4, 30)

        # --- Dual-axis chart: Total Actions (left) & Total CPA (right) ---
        num_days = len(daily_data)
        data_start_row = 3
        data_end_row = data_start_row + num_days - 1

        # Primary chart: Total Actions (blue line, left axis)
        chart1 = LineChart()
        chart1.title = "Weekly Grant Performance \u2022 Impact"
        chart1.style = 10
        chart1.width = 22
        chart1.height = 14
        chart1.y_axis.title = "Actions - Accept Offer"
        chart1.y_axis.numFmt = '#,##0'

        actions_data = Reference(ws_daily, min_col=9, min_row=2, max_row=data_end_row)
        dates = Reference(ws_daily, min_col=1, min_row=data_start_row, max_row=data_end_row)
        chart1.add_data(actions_data, titles_from_data=True)
        chart1.set_categories(dates)

        actions_series = chart1.series[0]
        actions_series.graphicalProperties.line.solidFill = "4472C4"
        actions_series.graphicalProperties.line.width = 25000

        # Secondary chart: Total CPA (red line, right axis)
        chart2 = LineChart()
        cpa_data = Reference(ws_daily, min_col=10, min_row=2, max_row=data_end_row)
        chart2.add_data(cpa_data, titles_from_data=True)
        chart2.y_axis.title = "CPA"
        chart2.y_axis.numFmt = '$#,##0.00'
        chart2.y_axis.axId = 200
        chart2.y_axis.crosses = "min"

        cpa_series = chart2.series[0]
        cpa_series.graphicalProperties.line.solidFill = "C00000"
        cpa_series.graphicalProperties.line.width = 25000

        # Combine: CPA on secondary (right) axis
        chart1.y_axis.crossAx = 100
        chart2.y_axis.crossAx = 100
        chart1 += chart2

        chart1.x_axis.title = "Date"
        chart1.x_axis.tickLblPos = "low"

        # Place chart below the data table
        chart_row = data_end_row + 3
        ws_daily.add_chart(chart1, f"A{chart_row}")

        print(f"   📊 Daily Performance tab added with {num_days} days and chart")

    # Save to temp file
    tmp = tempfile.NamedTemporaryFile(
        suffix=".xlsx",
        prefix=f"Grant_Report_{start_date}_to_{end_date}_",
        delete=False,
    )
    wb.save(tmp.name)
    tmp.close()
    print(f"   📊 Excel file saved: {tmp.name}")
    return tmp.name


# =============================================================================
# SLACK FORMATTING & SENDING
# =============================================================================

def format_currency(amount):
    if amount is None:
        return "N/A"
    return f"${amount:,.2f}"


def format_number(num, decimals=0):
    if num is None:
        return "N/A"
    if decimals == 0:
        return f"{num:,.0f}"
    return f"{num:,.{decimals}f}"


def format_pct(value):
    if value is None:
        return "N/A"
    return f"{value:.2f}%"


def format_trend(change_data, is_inverse=False):
    """Format trend with emoji. is_inverse=True means lower is better (CPA, CPC, Cost)."""
    pct = change_data.get("change_pct")
    if pct is None:
        return "—"
    if pct == float('inf'):
        return "🆕"
    is_positive_change = pct > 0
    is_good = is_positive_change if not is_inverse else not is_positive_change
    if abs(pct) < 1:
        emoji = ""
    elif is_good:
        emoji = ":large_green_circle:"
    else:
        emoji = ":red_circle:"
    sign = "+" if pct > 0 else ""
    return f"{emoji} *{sign}{pct:.1f}%*"


def format_partner_movers(movers, metric_type):
    if not movers:
        return "_No significant changes_"
    lines = []
    for p in movers:
        if metric_type == "actions":
            change = p["actions_change"]
            sign = "+" if change > 0 else ""
            lines.append(f"• *{p['partner']}*: {sign}{change:,.0f} actions")
        elif metric_type == "cpa":
            curr_cpa = p["curr_cpa"]
            prev_cpa = p["prev_cpa"]
            arrow = "↑" if p["cpa_change"] > 0 else "↓"
            lines.append(f"• *{p['partner']}*: CPA {arrow} ${prev_cpa:.2f} → ${curr_cpa:.2f}")
        elif metric_type == "cvr":
            curr_cvr = p["curr_cvr"]
            prev_cvr = p["prev_cvr"]
            arrow = "↑" if p["cvr_change"] > 0 else "↓"
            context = ""
            clicks_change = p.get("clicks_change", 0)
            actions_change = p.get("actions_change", 0)
            if abs(clicks_change) > abs(actions_change) * 10:
                sign = "+" if clicks_change > 0 else ""
                context = f" ({sign}{clicks_change:,.0f} clicks)"
            elif abs(actions_change) > 0:
                sign = "+" if actions_change > 0 else ""
                context = f" ({sign}{actions_change:,.0f} actions)"
            lines.append(f"• *{p['partner']}*: CVR {arrow} {prev_cvr:.2f}% → {curr_cvr:.2f}%{context}")
    return "\n".join(lines)


def format_outreach_recommendations(partners, report_type="weekly"):
    if not partners:
        if report_type == "monthly":
            return "_No partners flagged for outreach this month_"
        return "_No partners flagged for outreach this week_"
    lines = []
    for p in partners:
        pct = p["pct_change"]
        if report_type == "monthly":
            lines.append(f"• *{p['partner']}*: {p['current_month']:,} vs {p['previous_month']:,} prev month ({pct:.0f}%)")
        else:
            lines.append(f"• *{p['partner']}*: {p['current_mtd']:,} MTD vs {p['previous_mtd']:,} prev MTD ({pct:.0f}%)")
    return "\n".join(lines)


def build_slack_message(
    current: Dict,
    changes: Dict,
    partner_drivers: Dict,
    date_range: tuple,
    prev_date_range: tuple,
    new_top_partners: list = None,
    report_type: str = "weekly",
    outreach_partners: list = None,
) -> Dict[str, Any]:
    """Build Slack Block Kit message for Grant report."""
    start_date, end_date = date_range
    prev_start, prev_end = prev_date_range
    partner_metrics = current.get("partner_metrics", {})

    if report_type == "monthly":
        title = "📊 Monthly Grant Affiliate Performance Report"
        comparison_label = "MoM"
    else:
        title = "📊 Weekly Grant Affiliate Performance Report"
        comparison_label = "WoW"

    blocks = [
        {
            "type": "header",
            "text": {"type": "plain_text", "text": title, "emoji": True}
        },
        {
            "type": "context",
            "elements": [
                {"type": "mrkdwn", "text": f"*{start_date}* to *{end_date}*\n(vs *{prev_start}* to *{prev_end}*)"}
            ]
        },
        {"type": "divider"},
        # Key Metrics
        {
            "type": "section",
            "text": {"type": "mrkdwn", "text": "*🎯 Key Metrics*"}
        },
        # Row 1: Total Actions & Clicks
        {
            "type": "section",
            "fields": [
                {
                    "type": "mrkdwn",
                    "text": (
                        f"*Total Actions (Accept Offer)*\n"
                        f"*{format_number(current['total_actions'])}*\n"
                        f"vs {format_number(changes['total_actions']['previous'])} prev\n"
                        f"{format_trend(changes['total_actions'])} {comparison_label}"
                    )
                },
                {
                    "type": "mrkdwn",
                    "text": (
                        f"*Clicks*\n"
                        f"*{format_number(current['clicks'])}*\n"
                        f"vs {format_number(changes['clicks']['previous'])} prev\n"
                        f"{format_trend(changes['clicks'])} {comparison_label}"
                    )
                }
            ]
        },
        # Row 2: Total CVR & Total Cost
        {
            "type": "section",
            "fields": [
                {
                    "type": "mrkdwn",
                    "text": (
                        f"*Total CVR*\n"
                        f"*{format_pct(current['cvr'])}*\n"
                        f"vs {format_pct(changes['cvr']['previous'])} prev\n"
                        f"{format_trend(changes['cvr'])} {comparison_label}"
                    )
                },
                {
                    "type": "mrkdwn",
                    "text": (
                        f"*Total Cost*\n"
                        f"*{format_currency(current['total_cost'])}*\n"
                        f"vs {format_currency(changes['total_cost']['previous'])} prev\n"
                        f"{format_trend(changes['total_cost'], is_inverse=True)} {comparison_label}"
                    )
                }
            ]
        },
        # Row 3: Total CPA & CPC
        {
            "type": "section",
            "fields": [
                {
                    "type": "mrkdwn",
                    "text": (
                        f"*Total CPA*\n"
                        f"*{format_currency(current['cpa'])}*\n"
                        f"vs {format_currency(changes['cpa']['previous'])} prev\n"
                        f"{format_trend(changes['cpa'], is_inverse=True)} {comparison_label}"
                    )
                },
                {
                    "type": "mrkdwn",
                    "text": (
                        f"*CPC*\n"
                        f"*{format_currency(current['cpc'])}*\n"
                        f"vs {format_currency(changes['cpc']['previous'])} prev\n"
                        f"{format_trend(changes['cpc'], is_inverse=True)} {comparison_label}"
                    )
                }
            ]
        },
        # Row 4: iOS vs Android breakdown
        {
            "type": "section",
            "fields": [
                {
                    "type": "mrkdwn",
                    "text": (
                        f"*iOS Actions*\n"
                        f"*{format_number(current['ios_actions'])}*\n"
                        f"vs {format_number(changes['ios_actions']['previous'])} prev\n"
                        f"{format_trend(changes['ios_actions'])} {comparison_label}"
                    )
                },
                {
                    "type": "mrkdwn",
                    "text": (
                        f"*Android Actions*\n"
                        f"*{format_number(current['android_actions'])}*\n"
                        f"vs {format_number(changes['android_actions']['previous'])} prev\n"
                        f"{format_trend(changes['android_actions'])} {comparison_label}"
                    )
                }
            ]
        },
        {"type": "divider"},
        # Partner Attribution
        {
            "type": "section",
            "text": {"type": "mrkdwn", "text": "*🔍 What Drove the Changes?*"}
        },
        {
            "type": "section",
            "text": {
                "type": "mrkdwn",
                "text": f"*Actions (Accept Offer) Movers:*\n{format_partner_movers(partner_drivers['actions'], 'actions')}"
            }
        },
        {
            "type": "section",
            "text": {
                "type": "mrkdwn",
                "text": f"*CPA Movers:*\n{format_partner_movers(partner_drivers['cpa'], 'cpa')}"
            }
        },
        {
            "type": "section",
            "text": {
                "type": "mrkdwn",
                "text": f"*CVR Movers:*\n{format_partner_movers(partner_drivers['cvr'], 'cvr')}"
            }
        },
    ]

    # New top partners
    if new_top_partners:
        partner_list = ", ".join([
            f"*{p}* ({partner_metrics.get(p, {}).get('total_actions', 0):,} actions)"
            for p in new_top_partners
        ])
        weeks_label = "4 weeks" if report_type == "weekly" else "3 months"
        blocks.append({
            "type": "section",
            "text": {
                "type": "mrkdwn",
                "text": f"🆕 *New Top 10 Partner(s):* {partner_list}\n_First time in top 10 for Accept Offer in past {weeks_label}_"
            }
        })

    # Outreach recommendations
    if outreach_partners:
        blocks.append({"type": "divider"})
        if report_type == "monthly":
            outreach_header = "*📞 Recommendations for Partner Outreach*\n_Top 20 partners (by prev month volume) with >25% MoM decline:_"
        else:
            outreach_header = "*📞 Recommendations for Partner Outreach*\n_Top 20 partners (by prev month volume) with >25% MTD decline:_"
        blocks.append({
            "type": "section",
            "text": {"type": "mrkdwn", "text": outreach_header}
        })
        blocks.append({
            "type": "section",
            "text": {"type": "mrkdwn", "text": format_outreach_recommendations(outreach_partners, report_type)}
        })

    blocks.extend([
        {"type": "divider"},
        {
            "type": "context",
            "elements": [
                {"type": "mrkdwn", "text": ":large_green_circle: = favorable change | :red_circle: = unfavorable change | Data from Impact.com"}
            ]
        }
    ])

    return {"blocks": blocks}


def send_to_slack(message: Dict, excel_path: str = None) -> bool:
    """
    Send message to Slack via Bot API, then upload Excel file as a reply in the thread.
    Uses chat.postMessage + files.getUploadURLExternal/completeUploadExternal (v2 flow).
    """
    if not SLACK_BOT_TOKEN:
        print("⚠️  Slack bot token not configured. Message preview:")
        print(json.dumps(message, indent=2))
        return False

    headers = {
        "Authorization": f"Bearer {SLACK_BOT_TOKEN}",
        "Content-Type": "application/json",
    }

    # Post the main message
    post_payload = {
        "channel": SLACK_CHANNEL_ID,
        "blocks": message["blocks"],
        "text": "Grant Affiliate Performance Report",  # Fallback text
    }

    response = requests.post(
        "https://slack.com/api/chat.postMessage",
        headers=headers,
        json=post_payload,
    )

    if response.status_code != 200:
        print(f"❌ Failed to send to Slack: {response.status_code} - {response.text}")
        return False

    resp_data = response.json()
    if not resp_data.get("ok"):
        print(f"❌ Slack API error: {resp_data.get('error')}")
        return False

    thread_ts = resp_data.get("ts")
    print(f"✅ Message sent to Slack successfully! (ts={thread_ts})")

    # Upload Excel file as a thread reply (using files.uploadV2 flow)
    if excel_path and thread_ts:
        print("📎 Uploading Excel file to thread...")
        upload_headers = {
            "Authorization": f"Bearer {SLACK_BOT_TOKEN}",
        }
        filename = os.path.basename(excel_path)
        file_size = os.path.getsize(excel_path)

        # Step 1: Get an upload URL from Slack
        url_resp = requests.get(
            "https://slack.com/api/files.getUploadURLExternal",
            headers=upload_headers,
            params={
                "filename": filename,
                "length": file_size,
            },
        )
        url_data = url_resp.json()

        if not url_data.get("ok"):
            print(f"⚠️  Failed to get upload URL: {url_data.get('error')}")
        else:
            upload_url = url_data["upload_url"]
            file_id = url_data["file_id"]

            # Step 2: Upload the file to the presigned URL
            with open(excel_path, "rb") as f:
                put_resp = requests.post(
                    upload_url,
                    files={"file": (filename, f, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                )

            if put_resp.status_code != 200:
                print(f"⚠️  File upload HTTP error: {put_resp.status_code}")
            else:
                # Step 3: Complete the upload and share in the thread
                complete_resp = requests.post(
                    "https://slack.com/api/files.completeUploadExternal",
                    headers={
                        "Authorization": f"Bearer {SLACK_BOT_TOKEN}",
                        "Content-Type": "application/json",
                    },
                    json={
                        "files": [{"id": file_id, "title": filename}],
                        "channel_id": SLACK_CHANNEL_ID,
                        "thread_ts": thread_ts,
                        "initial_comment": "📊 Full partner breakdown attached",
                    },
                )
                complete_data = complete_resp.json()
                if complete_data.get("ok"):
                    print("✅ Excel file uploaded to thread!")
                else:
                    print(f"⚠️  Excel upload completion failed: {complete_data.get('error')}")

    return True


# =============================================================================
# MAIN
# =============================================================================

def run_weekly_report():
    """Generate and send the weekly Grant report."""
    print("🚀 Starting Grant Weekly Report...")
    validate_config()

    # Date ranges
    current_start, current_end = get_week_range(weeks_back=0)
    previous_start, previous_end = get_week_range(weeks_back=1)
    print(f"📅 Current week: {current_start} to {current_end}")
    print(f"📅 Previous week: {previous_start} to {previous_end}")

    # Fetch current week
    print("📥 Fetching current week data...")
    curr_ios, curr_android = fetch_all_actions(current_start, current_end)
    current_partner_stats = fetch_media_partner_stats(current_start, current_end)

    # Fetch previous week
    print("📥 Fetching previous week data...")
    prev_ios, prev_android = fetch_all_actions(previous_start, previous_end)
    previous_partner_stats = fetch_media_partner_stats(previous_start, previous_end)

    # Historical data for new partner detection (4 weeks back)
    print("📥 Fetching historical data for new partner detection...")
    historical_tops = []
    for weeks_back in range(1, 5):
        hist_start, hist_end = get_week_range(weeks_back=weeks_back)
        hist_ios, hist_android = fetch_all_actions(hist_start, hist_end)
        hist_metrics = process_metrics(hist_ios, hist_android, {})
        top = get_top_partners(hist_metrics, n=10)
        historical_tops.append(top)
        print(f"      Week {weeks_back} back ({hist_start}): {top[:5]}...")
    print(f"   Analyzed {len(historical_tops)} historical weeks")

    # Process metrics
    print("🔄 Processing metrics...")
    current_metrics = process_metrics(curr_ios, curr_android, current_partner_stats)
    previous_metrics = process_metrics(prev_ios, prev_android, previous_partner_stats)

    # New top 10 partners
    current_top_10 = get_top_partners(current_metrics, n=10)
    new_top_partners = identify_new_top_partners(current_top_10, historical_tops)
    if new_top_partners:
        print(f"   🆕 New top 10 partners: {', '.join(new_top_partners)}")

    # Changes & drivers
    changes = calculate_changes(current_metrics, previous_metrics)
    partner_drivers = identify_partner_drivers(current_metrics, previous_metrics)

    # MTD outreach analysis
    outreach_partners = None
    if should_run_mtd_analysis():
        print("📥 Fetching MTD data for partner outreach analysis...")
        mtd_start, mtd_end = get_mtd_range()
        prev_mtd_start, prev_mtd_end = get_previous_mtd_range()
        prev_month_start, prev_month_end = get_month_range(months_back=1)

        mtd_ios, mtd_android = fetch_all_actions(mtd_start, mtd_end)
        prev_mtd_ios, prev_mtd_android = fetch_all_actions(prev_mtd_start, prev_mtd_end)
        prev_month_ios, prev_month_android = fetch_all_actions(prev_month_start, prev_month_end)

        outreach_partners = identify_partners_for_outreach(
            mtd_ios, mtd_android,
            prev_mtd_ios, prev_mtd_android,
            prev_month_ios, prev_month_android,
        )
        if outreach_partners:
            print(f"   ⚠️  Found {len(outreach_partners)} partners for outreach")
    else:
        print(f"   ℹ️  Skipping MTD analysis (day={datetime.now().day})")

    # Console summary
    print("\n📊 Summary:")
    print(f"   Total Actions: {current_metrics['total_actions']:,} (iOS: {current_metrics['ios_actions']:,}, Android: {current_metrics['android_actions']:,})")
    print(f"   Clicks: {current_metrics['clicks']:,}")
    print(f"   Total Cost: {format_currency(current_metrics['total_cost'])}")
    print(f"   Total CPA: {format_currency(current_metrics['cpa'])}")
    print(f"   Total CVR: {format_pct(current_metrics['cvr'])}")

    # Build daily performance data
    print("\n📊 Building daily performance data...")
    daily_click_stats = fetch_daily_click_stats(current_start, current_end)
    daily_data = build_daily_data(curr_ios, curr_android, daily_click_stats, current_start, current_end)

    # Generate Excel
    print("\n📊 Generating Excel file...")
    excel_path = generate_excel(current_metrics, (current_start, current_end), previous_metrics, daily_data=daily_data)

    # Build and send Slack message
    print("\n📝 Building Slack message...")
    message = build_slack_message(
        current_metrics, changes, partner_drivers,
        (current_start, current_end), (previous_start, previous_end),
        new_top_partners, outreach_partners=outreach_partners,
    )
    send_to_slack(message, excel_path=excel_path)

    # Cleanup temp file
    try:
        os.unlink(excel_path)
    except OSError:
        pass

    return {
        "period": f"{current_start} to {current_end}",
        "metrics": current_metrics,
        "changes": changes,
    }


def run_monthly_report():
    """Generate and send the monthly Grant report."""
    print("🚀 Starting Grant Monthly Report...")
    validate_config()

    current_start, current_end = get_month_range(months_back=1)
    previous_start, previous_end = get_month_range(months_back=2)
    print(f"📅 Current month: {current_start} to {current_end}")
    print(f"📅 Previous month: {previous_start} to {previous_end}")

    # Fetch current month
    print("📥 Fetching current month data...")
    curr_ios, curr_android = fetch_all_actions(current_start, current_end)
    current_partner_stats = fetch_media_partner_stats(current_start, current_end)

    # Fetch previous month
    print("📥 Fetching previous month data...")
    prev_ios, prev_android = fetch_all_actions(previous_start, previous_end)
    previous_partner_stats = fetch_media_partner_stats(previous_start, previous_end)

    # Historical data (3 months back)
    print("📥 Fetching historical data for new partner detection...")
    historical_tops = []
    for months_back in range(1, 4):
        hist_start, hist_end = get_month_range(months_back=months_back)
        hist_ios, hist_android = fetch_all_actions(hist_start, hist_end)
        hist_metrics = process_metrics(hist_ios, hist_android, {})
        top = get_top_partners(hist_metrics, n=10)
        historical_tops.append(top)
        print(f"      Month {months_back} back ({hist_start[:7]}): {top[:5]}...")

    # Process metrics
    print("🔄 Processing metrics...")
    current_metrics = process_metrics(curr_ios, curr_android, current_partner_stats)
    previous_metrics = process_metrics(prev_ios, prev_android, previous_partner_stats)

    current_top_10 = get_top_partners(current_metrics, n=10)
    new_top_partners = identify_new_top_partners(current_top_10, historical_tops)

    changes = calculate_changes(current_metrics, previous_metrics)
    partner_drivers = identify_partner_drivers(current_metrics, previous_metrics)

    # Monthly outreach
    outreach_partners = identify_partners_for_outreach(
        curr_ios, curr_android,
        prev_ios, prev_android,
        prev_ios, prev_android,  # For monthly, previous month IS the baseline
    )

    # Console summary
    print("\n📊 Summary:")
    print(f"   Total Actions: {current_metrics['total_actions']:,} (iOS: {current_metrics['ios_actions']:,}, Android: {current_metrics['android_actions']:,})")
    print(f"   Total Cost: {format_currency(current_metrics['total_cost'])}")
    print(f"   Total CPA: {format_currency(current_metrics['cpa'])}")

    # Build daily performance data
    print("\n📊 Building daily performance data...")
    daily_click_stats = fetch_daily_click_stats(current_start, current_end)
    daily_data = build_daily_data(curr_ios, curr_android, daily_click_stats, current_start, current_end)

    # Generate Excel
    print("\n📊 Generating Excel file...")
    excel_path = generate_excel(current_metrics, (current_start, current_end), previous_metrics, daily_data=daily_data)

    # Build and send
    print("\n📝 Building Slack message...")
    message = build_slack_message(
        current_metrics, changes, partner_drivers,
        (current_start, current_end), (previous_start, previous_end),
        new_top_partners, report_type="monthly", outreach_partners=outreach_partners,
    )
    send_to_slack(message, excel_path=excel_path)

    try:
        os.unlink(excel_path)
    except OSError:
        pass

    return {
        "period": f"{current_start} to {current_end}",
        "metrics": current_metrics,
        "changes": changes,
    }


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "monthly":
        run_monthly_report()
    else:
        run_weekly_report()
