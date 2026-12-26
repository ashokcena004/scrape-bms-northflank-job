"""Build compact, market-agnostic RTDB documents from finalized show rows."""

from __future__ import annotations

import base64
import hashlib
import json
import logging
import re
import time
from collections import defaultdict
from datetime import date, datetime, timezone


PAGE_SIZE = 20
DETAIL_UPLOAD_BATCH_BYTES = 4 * 1024 * 1024
DETAIL_UPLOAD_BATCH_PAGES = 100
_RTDB_INVALID_KEY_CHARS = frozenset(".$#[]/")
_RTDB_ESCAPED_KEY_PREFIX = "~"
GROSS_MODES = {
    "bms": "bms",
    "district": "district",
    "lower": "lower",
    "higher": "higher",
    "average": "average",
}
DIMENSIONS = (
    "regions",
    "territories",
    "states",
    "cities",
    "chains",
    "platforms",
    "theaters",
    "formats",
    "languages",
    "time_buckets",
)


def _prepare_rtdb_value(value, database_path):
    """Escape invalid nested RTDB keys and report their original locations."""
    issues = []

    def visit(item, current_path):
        if isinstance(item, dict):
            safe_item = {}
            for original_key, child in item.items():
                key = str(original_key)
                invalid = (
                    not key
                    or any(
                        char in _RTDB_INVALID_KEY_CHARS or ord(char) < 32 or ord(char) == 127
                        for char in key
                    )
                )
                if invalid or key.startswith(_RTDB_ESCAPED_KEY_PREFIX):
                    encoded_key = base64.urlsafe_b64encode(key.encode("utf-8")).decode("ascii").rstrip("=")
                    safe_key = f"{_RTDB_ESCAPED_KEY_PREFIX}{encoded_key}"
                    if invalid:
                        issues.append((current_path, key, safe_key))
                else:
                    safe_key = key
                safe_item[safe_key] = visit(child, f"{current_path}/{safe_key}")
            return safe_item
        if isinstance(item, list):
            return [
                visit(child, f"{current_path}/{index}")
                for index, child in enumerate(item)
            ]
        return item

    prepared = visit(value, database_path)
    for nested_path, original_key, safe_key in issues[:20]:
        logging.warning(
            "Escaped invalid Firebase RTDB key before upload: "
            "database_path=%s nested_path=%s original_key=%r stored_key=%r",
            database_path,
            nested_path,
            original_key,
            safe_key,
        )
    if len(issues) > 20:
        logging.warning(
            "Escaped %d invalid Firebase RTDB keys under %s; detailed key paths "
            "were logged for the first 20.",
            len(issues),
            database_path,
        )
    return prepared


def _number(value):
    try:
        return float(value or 0)
    except (TypeError, ValueError):
        return 0.0


def _key(value):
    text = re.sub(r"[^a-zA-Z0-9_-]+", "-", str(value or "unknown").strip().lower())
    return text.strip("-_") or "unknown"


def _cumulative_metrics(date_entries, sales_scope):
    included = [
        entry[sales_scope]
        for entry in date_entries.values()
        if isinstance(entry.get(sales_scope), dict)
    ]
    return {
        "booked_gross": sum(_number(entry.get("booked_gross")) for entry in included),
        "booked_tickets": sum(_number(entry.get("booked_tickets")) for entry in included),
        "show_count": sum(int(entry.get("show_count") or 0) for entry in included),
        "observed_show_dates": len(included),
    }


def _publish_cumulative_snapshot(
    db,
    market_id,
    movie_id,
    show_date,
    summary,
    as_of_date,
    update_advance_snapshot,
):
    show_day = date.fromisoformat(show_date)
    as_of_day = date.fromisoformat(as_of_date)
    gross_basis = _key(summary["gross_basis"])
    month_key = show_day.strftime("%Y-%m")
    cumulative_root = (
        f"markets/{market_id}/movies/{movie_id}/cumulative/v1/bases/{gross_basis}"
    )
    month_ref = db.reference(f"{cumulative_root}/months/{month_key}")
    contribution = {
        "run_id": summary["run_id"],
        "observed_at": summary["observed_at"],
        "booked_gross": _number(summary["metrics"].get("booked_gross")),
        "booked_tickets": _number(summary["metrics"].get("booked_tickets")),
        "show_count": int(summary["metrics"].get("show_count") or 0),
    }
    month_metadata = {
        "schema_version": 1,
        "market_id": market_id,
        "movie_id": movie_id,
        "currency": summary["currency"],
        "gross_basis": gross_basis,
        "month": month_key,
    }

    def update_month(current):
        month = current if isinstance(current, dict) else {}
        dates = dict(month.get("dates") or {})
        previous = dates.get(show_date) or {}
        updated = dict(previous)
        if show_day <= as_of_day:
            previous_current = previous.get("current") or {}
            if (
                not previous_current
                or str(previous_current.get("observed_at", "")) <= contribution["observed_at"]
            ):
                if contribution["show_count"]:
                    updated["current"] = contribution
                else:
                    updated.pop("current", None)
            if update_advance_snapshot:
                if contribution["show_count"]:
                    updated["advance"] = contribution
                else:
                    updated.pop("advance", None)
        else:
            updated.pop("current", None)
            if update_advance_snapshot:
                previous_advance = previous.get("advance") or {}
                if (
                    not previous_advance
                    or str(previous_advance.get("observed_at", "")) <= contribution["observed_at"]
                ):
                    if contribution["show_count"]:
                        updated["advance"] = contribution
                    else:
                        updated.pop("advance", None)

        if updated:
            dates[show_date] = updated
        else:
            dates.pop(show_date, None)
        changed = dates != (month.get("dates") or {})
        return {
            **month_metadata,
            "revision": int(month.get("revision") or 0) + int(changed),
            "updated_at": max(
                str(month.get("updated_at") or ""),
                summary["observed_at"],
            ),
            "dates": dates,
            "metrics": _cumulative_metrics(dates, "current"),
            "advance_metrics": _cumulative_metrics(dates, "advance"),
        }

    month_value = month_ref.transaction(update_month)
    if not isinstance(month_value, dict):
        raise RuntimeError(
            f"Could not read committed cumulative month {month_key} for {movie_id}."
        )

    month_metrics = month_value.get("metrics") or {}
    summary_ref = db.reference(f"{cumulative_root}/summary")
    month_rollup = {
        "revision": int(month_value.get("revision") or 0),
        **{
            key: _number(month_metrics.get(key))
            for key in ("booked_gross", "booked_tickets", "show_count")
        },
        "observed_show_dates": int(month_metrics.get("observed_show_dates") or 0),
        "advance_metrics": {
            **{
                key: _number((month_value.get("advance_metrics") or {}).get(key))
                for key in ("booked_gross", "booked_tickets", "show_count")
            },
            "observed_show_dates": int(
                (month_value.get("advance_metrics") or {}).get("observed_show_dates") or 0
            ),
        },
    }

    def update_summary(current):
        cumulative = current if isinstance(current, dict) else {}
        months = dict(cumulative.get("months") or {})
        previous_month = months.get(month_key) or {}
        if month_rollup["revision"] >= int(previous_month.get("revision") or 0):
            months[month_key] = month_rollup

        return {
            "schema_version": 1,
            "market_id": market_id,
            "movie_id": movie_id,
            "currency": summary["currency"],
            "gross_basis": gross_basis,
            "aggregation": "latest_observed_daily_snapshots",
            "advance_aggregation": "latest_published_future_date_snapshots",
            "as_of_date": max(
                str(cumulative.get("as_of_date") or ""),
                as_of_date,
            ),
            "updated_at": max(
                str(cumulative.get("updated_at") or ""),
                summary["observed_at"],
            ),
            "months": months,
            "metrics": {
                key: sum(_number(month.get(key)) for month in months.values())
                for key in (
                    "booked_gross",
                    "booked_tickets",
                    "show_count",
                    "observed_show_dates",
                )
            },
            "advance_metrics": {
                key: sum(
                    _number((month.get("advance_metrics") or {}).get(key))
                    for month in months.values()
                )
                for key in (
                    "booked_gross",
                    "booked_tickets",
                    "show_count",
                    "observed_show_dates",
                )
            },
        }

    summary_value = summary_ref.transaction(update_summary)
    if not isinstance(summary_value, dict):
        raise RuntimeError(f"Could not commit cumulative summary for {movie_id}.")
    return summary_value


def _time_bucket(value):
    text = str(value or "").strip().replace("o'clock", ":00")
    match = re.search(r"(?:T|\s)(\d{1,2}):(\d{2})", text)
    if match:
        hour = int(match.group(1))
        meridiem = re.search(r"\b(AM|PM)\b", text, re.IGNORECASE)
        if meridiem:
            suffix = meridiem.group(1).upper()
            hour = hour % 12 + (12 if suffix == "PM" else 0)
    else:
        match = re.search(r"(\d{1,2})(?::\d{2})?\s*(AM|PM)", text, re.IGNORECASE)
        if not match:
            return "Unknown Time"
        hour = int(match.group(1)) % 12 + (12 if match.group(2).upper() == "PM" else 0)

    if 5 <= hour < 9:
        return "Early Morning (5am-9am)"
    if 9 <= hour < 12:
        return "Morning (9am-12pm)"
    if 12 <= hour < 16:
        return "Afternoon (12pm-4pm)"
    if 16 <= hour < 20:
        return "Evening (4pm-8pm)"
    if 20 <= hour < 24:
        return "Night (8pm-12am)"
    return "Midnight (12am-5am)"


def _show_id(row):
    stable_id = row.get("show_id") or row.get("id")
    if stable_id:
        return _key(stable_id)
    platform_id = row.get("bms_sid") or row.get("district_sid") or row.get("sid")
    if platform_id:
        return _key(platform_id)
    identity = "|".join(
        str(value or "").strip().lower()
        for value in (
            row.get("theater_id") or row.get("t_id") or row.get("venue_id"),
            row.get("state"),
            row.get("city"),
            row.get("venue") or row.get("theater") or row.get("theatre"),
            row.get("normalized_show_time") or row.get("show_time") or row.get("time"),
            row.get("format"),
            row.get("language"),
        )
    )
    return hashlib.sha256(identity.encode("utf-8")).hexdigest()[:24]


def _normalize_show(row, market_id="india"):
    state = row.get("state") or "Unknown"
    city = row.get("city") or "Unknown"
    theater = row.get("venue") or "Unknown"
    region = row.get("region") or "Unknown"
    source = row.get("source") or "Unknown"
    if row.get("bms_sid") and row.get("district_sid"):
        source = "Merged"
    elif row.get("bms_sid"):
        source = "BookMyShow"
    elif row.get("district_sid"):
        source = "District"
    capacity = _number(row.get("total_tickets"))
    booked = _number(row.get("booked_tickets"))
    gross = _number(row.get("booked_gross"))
    time_value = row.get("normalized_show_time") or row.get("showTime") or "Unknown"
    territory_group = {
        "andhra pradesh": "Andhra Pradesh",
        "telangana": "Telangana",
        "karnataka": "Karnataka",
        "tamil nadu": "Tamil Nadu",
        "kerala": "Kerala",
    }.get(state.strip().lower(), "Rest of India")
    territory_name = "Rest of India" if territory_group == "Rest of India" else region

    normalized = {
        "show_id": _show_id(row),
        "theater_id": str(row.get("venue_code") or row.get("cinema_id") or theater),
        "theater_name": str(theater),
        "region_id": _key(region),
        "region_name": str(region),
        "state_id": _key(state),
        "state_name": str(state),
        "city_id": f"{_key(state)}--{_key(city)}",
        "city_name": str(city),
        "chain_id": _key(row.get("chain")),
        "chain_name": str(row.get("chain") or "Unknown"),
        "platform_id": _key(source),
        "platform_name": str(source),
        "format_id": _key(row.get("format")),
        "format_name": str(row.get("format") or "Unknown"),
        "language_id": _key(row.get("language")),
        "language_name": str(row.get("language") or "Unknown"),
        "time_bucket_id": _key(_time_bucket(time_value)),
        "time_bucket_name": _time_bucket(time_value),
        "local_start_time": str(time_value),
        "capacity_seats": capacity,
        "booked_tickets": booked,
        "booked_gross": gross,
        "occupancy_rate": booked / capacity * 100 if capacity else 0,
        "is_extra": False,
    }
    if str(market_id).lower() == "india":
        normalized.update({
            "territory_id": f"{_key(territory_group)}--{_key(territory_name)}",
            "territory_group_name": territory_group,
            "territory_name": str(territory_name),
        })
    return normalized


def _apply_gross_mode(row, mode):
    if not (row.get("bms_sid") and row.get("district_sid")):
        return row
    prefix = GROSS_MODES[mode]
    selected = dict(row)
    for metric in ("total_tickets", "booked_tickets", "total_gross", "booked_gross"):
        value = row.get(f"{prefix}_{metric}")
        if value is not None:
            selected[metric] = value
    capacity = _number(selected.get("total_tickets"))
    booked = _number(selected.get("booked_tickets"))
    selected["occupancy"] = booked / capacity * 100 if capacity else 0
    return selected


def _metrics(rows):
    capacity = sum(row["capacity_seats"] for row in rows)
    booked = sum(row["booked_tickets"] for row in rows)
    gross = sum(row["booked_gross"] for row in rows)
    sold_outs = sum(min(row["occupancy_rate"], 100) >= 100 for row in rows)
    fast_fillings = sum(50 <= min(row["occupancy_rate"], 100) < 100 for row in rows)
    return {
        "show_count": sum(not row["is_extra"] for row in rows),
        "theater_count": len({row["theater_id"] for row in rows if not row["is_extra"]}),
        "capacity_seats": capacity,
        "booked_tickets": booked,
        "booked_gross": gross,
        "occupancy_rate": booked / capacity * 100 if capacity else 0,
        "fast_fillings": fast_fillings,
        "sold_outs": sold_outs,
    }


def _kpi_metrics(metrics):
    return {
        key: metrics[key]
        for key in (
            "booked_gross",
            "booked_tickets",
            "theater_count",
            "show_count",
        )
    }


def _is_kpi_baseline(value):
    if not isinstance(value, dict):
        return False
    required = {"booked_gross", "booked_tickets", "theater_count", "show_count"}
    metric_sets = [value.get("metrics")]
    gross_modes = value.get("gross_modes")
    if not isinstance(gross_modes, dict):
        return False
    metric_sets.extend(gross_modes.get(mode) for mode in GROSS_MODES)
    return all(
        isinstance(metrics, dict) and required.issubset(metrics)
        for metrics in metric_sets
    )


def _gross_mode_key(mode):
    normalized = str(mode or "bms").strip().lower()
    return {
        "bms_only": "bms",
        "district_only": "district",
    }.get(normalized, normalized)


def build_kpi_baseline(rows, market_id="india"):
    """Build the compact KPI-only snapshot used for saved-snapshot growth."""
    normalized = [_normalize_show(row, market_id) for row in rows]
    return {
        "metrics": _kpi_metrics(_metrics(normalized)),
        "gross_modes": {
            mode: _kpi_metrics(_metrics([
                _normalize_show(_apply_gross_mode(row, mode), market_id)
                for row in rows
            ]))
            for mode in GROSS_MODES
        },
    }


def _aggregate(rows, comparison_rows, dimensions_to_build=DIMENSIONS, include_comparisons=True):
    comparison_by_id = {row["show_id"]: row for row in comparison_rows}
    dimensions = {name: {} for name in dimensions_to_build}
    baseline_dimensions = defaultdict(list)
    for row in comparison_rows:
        if row["is_extra"]:
            continue
        dimension_fields = {
            "regions": "region_id",
            "territories": "territory_id",
            "states": "state_id",
            "cities": "city_id",
            "chains": "chain_id",
            "platforms": "platform_id",
            "theaters": "theater_id",
            "formats": "format_id",
            "languages": "language_id",
            "time_buckets": "time_bucket_id",
        }
        for dimension in dimensions_to_build:
            field = dimension_fields[dimension]
            baseline_dimensions[(dimension, row[field])].append(row)
    shows = {}
    changes = {
        "added": [],
        "removed": [],
        "tickets_increased": [],
        "tickets_decreased": [],
    }
    grouped_rows = defaultdict(list)

    for row in rows:
        previous = comparison_by_id.pop(row["show_id"], None)
        row = dict(row)
        if include_comparisons:
            row["has_comparison"] = previous is not None
            row["gross_delta"] = row["booked_gross"] - _number(previous and previous.get("booked_gross"))
            row["tickets_delta"] = row["booked_tickets"] - _number(previous and previous.get("booked_tickets"))
            row["capacity_delta"] = row["capacity_seats"] - _number(previous and previous.get("capacity_seats"))
        if not row["is_extra"]:
            shows[row["show_id"]] = row
            if include_comparisons and previous is None and comparison_rows:
                changes["added"].append(row)
            elif include_comparisons and previous is not None and row["tickets_delta"] > 0:
                changes["tickets_increased"].append(row)
            elif include_comparisons and previous is not None and row["tickets_delta"] < 0:
                changes["tickets_decreased"].append(row)

            dimension_fields = {
                "regions": "region_id",
                "territories": "territory_id",
                "states": "state_id",
                "cities": "city_id",
                "chains": "chain_id",
                "platforms": "platform_id",
                "theaters": "theater_id",
                "formats": "format_id",
                "languages": "language_id",
                "time_buckets": "time_bucket_id",
            }
            for dimension in dimensions_to_build:
                entity_id = row[
                    dimension_fields[dimension]
                ]
                grouped_rows[(dimension, entity_id)].append((row, previous))

    if include_comparisons:
        for previous in comparison_by_id.values():
            removed = dict(previous)
            removed["gross_delta"] = -_number(previous.get("booked_gross"))
            removed["tickets_delta"] = -_number(previous.get("booked_tickets"))
            changes["removed"].append(removed)

    for (dimension, entity_id), members in grouped_rows.items():
        current_metrics = _metrics([row for row, _ in members])
        baseline_metrics = _metrics(baseline_dimensions[(dimension, entity_id)])
        label_fields = {
            "regions": "region_name",
            "territories": "territory_name",
            "states": "state_name",
            "cities": "city_name",
            "chains": "chain_name",
            "platforms": "platform_name",
            "theaters": "theater_name",
            "formats": "format_name",
            "languages": "language_name",
            "time_buckets": "time_bucket_name",
        }
        label_field = label_fields[dimension]
        current_metrics.update({
            "id": entity_id,
            "name": members[0][0][label_field],
            "occupancy_rate": (
                current_metrics["booked_tickets"] / current_metrics["capacity_seats"] * 100
                if current_metrics["capacity_seats"] else 0
            ),
        })
        if include_comparisons:
            current_metrics.update({
                "gross_delta": current_metrics["booked_gross"] - baseline_metrics["booked_gross"],
                "tickets_delta": current_metrics["booked_tickets"] - baseline_metrics["booked_tickets"],
                "shows_delta": current_metrics["show_count"] - baseline_metrics["show_count"],
            })
        if dimension == "territories":
            current_metrics["territory_group"] = members[0][0]["territory_group_name"]
            current_metrics["territory"] = members[0][0]["territory_name"]
        elif dimension == "theaters":
            current_metrics["state_name"] = members[0][0]["state_name"]
            current_metrics["city_name"] = members[0][0]["city_name"]
        dimensions[dimension][entity_id] = current_metrics

    return shows, dimensions, changes


def _paged_rankings(items):
    sorted_items = {
        "gross": sorted(items, key=lambda item: (-item["booked_gross"], item["id"])),
        "growth": sorted(items, key=lambda item: (-_number(item.get("gross_delta")), item["id"])),
        "tickets": sorted(items, key=lambda item: (-item["booked_tickets"], item["id"])),
    }
    return {
        sort_key: {
            f"{page_number:04d}": sorted_items[sort_key][start:start + PAGE_SIZE]
            for page_number, start in enumerate(range(0, len(sorted_items[sort_key]), PAGE_SIZE), 1)
        }
        for sort_key in sorted_items
    }


def _dimension_documents(dimensions, page_dimensions=None):
    documents = {}
    pages = {}
    complete_tables = {}
    for dimension, entities in dimensions.items():
        items = sorted(entities.values(), key=lambda item: (-item["booked_gross"], item["id"]))
        documents[dimension] = {
            "count": len(items),
            "top": items[:PAGE_SIZE],
        }
        if page_dimensions is None or dimension in page_dimensions:
            pages[dimension] = _paged_rankings(items)
        complete_tables[dimension] = items
    return documents, pages, complete_tables


def build_analytics_payload(
    rows,
    market_id,
    movie_id,
    show_date,
    run_id,
    previous_rows=None,
    daily_baseline_rows=None,
    daily_baseline_observed_at=None,
    currency="INR",
    daily_baseline_metrics=None,
    gross_mode="bms",
):
    """Return current rollups, page indexes, detail rows, and slim comparison data."""
    observed_at = datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")
    dimensions_to_build = DIMENSIONS if str(market_id).lower() == "india" else tuple(
        dimension for dimension in DIMENSIONS if dimension != "territories"
    )
    is_india = str(market_id).lower() == "india"
    if is_india:
        selected_mode = _gross_mode_key(gross_mode)
        if selected_mode not in GROSS_MODES:
            raise ValueError(f"Unsupported India merge gross calculation: {gross_mode!r}")
        rows = [_apply_gross_mode(row, selected_mode) for row in rows]
        previous_rows = [
            _apply_gross_mode(row, selected_mode) for row in (previous_rows or [])
        ]
        gross_basis = selected_mode
    else:
        gross_basis = "reported"
    normalized = [_normalize_show(row, market_id) for row in rows]
    previous_normalized = [_normalize_show(row, market_id) for row in (previous_rows or [])]
    if is_india and not _is_kpi_baseline(daily_baseline_metrics):
        daily_baseline_metrics = None
        daily_baseline_observed_at = None
    daily_normalized = [] if is_india else [
        _normalize_show(row, market_id) for row in (daily_baseline_rows or [])
    ]

    current_shows, dimensions, previous_changes = _aggregate(
        normalized,
        previous_normalized if not is_india else [],
        dimensions_to_build,
        include_comparisons=not is_india,
    )
    if is_india:
        daily_dimensions, daily_changes = {}, {}
    else:
        _, daily_dimensions, daily_changes = _aggregate(
            normalized, daily_normalized, dimensions_to_build
        )
    metrics = _metrics(normalized)
    previous_metrics = _metrics(previous_normalized)
    daily_metrics = _metrics(daily_normalized) if daily_normalized else (
        (daily_baseline_metrics or {}).get("metrics") or {}
    )
    if is_india:
        metrics.update({
            "gross_delta": (
                metrics["booked_gross"] - previous_metrics["booked_gross"]
                if previous_rows else 0
            ),
            "tickets_delta": (
                metrics["booked_tickets"] - previous_metrics["booked_tickets"]
                if previous_rows else 0
            ),
            "shows_delta": (
                metrics["show_count"] - previous_metrics["show_count"]
                if previous_rows else 0
            ),
            "venues_delta": (
                metrics["theater_count"] - previous_metrics["theater_count"]
                if previous_rows else 0
            ),
        })
    else:
        growth_keys = ("booked_gross", "booked_tickets", "show_count", "theater_count")
        metrics["previous_run_delta"] = {
            key: metrics[key] - previous_metrics[key] for key in growth_keys
        }
        metrics["daily_baseline_delta"] = {
            key: metrics[key] - _number(daily_metrics.get(key)) for key in growth_keys
        }

    dimension_documents, dimension_pages, complete_tables = _dimension_documents(
        dimensions,
        page_dimensions={"theaters"} if is_india else None,
    )

    daily_dimension_documents = {}
    daily_dimension_pages = {}
    for dimension, entities in daily_dimensions.items():
        items = sorted(entities.values(), key=lambda item: (-item["booked_gross"], item["id"]))
        daily_dimension_documents[dimension] = {
            "count": len(items),
            "top": items[:PAGE_SIZE],
        }
        daily_dimension_pages[dimension] = _paged_rankings(items)

    gross_modes = {}
    gross_mode_pages = {}
    gross_mode_change_pages = {}
    gross_mode_history = {}
    for mode in (() if is_india else GROSS_MODES):
        mode_rows = [
            _normalize_show(_apply_gross_mode(raw_row, mode), market_id)
            for raw_row in rows
        ]
        mode_previous_rows = [
            _normalize_show(_apply_gross_mode(raw_row, mode), market_id)
            for raw_row in (previous_rows or [])
        ]
        mode_daily_baseline_rows = [] if is_india else [
            _normalize_show(_apply_gross_mode(raw_row, mode), market_id)
            for raw_row in (daily_baseline_rows or [])
        ]
        _, mode_dimensions, mode_changes = _aggregate(
            mode_rows,
            mode_previous_rows if not is_india else [],
            dimensions_to_build,
            include_comparisons=not is_india,
        )
        mode_metrics = _metrics(mode_rows)
        mode_previous_metrics = _metrics(mode_previous_rows)
        mode_daily_baseline_metrics = _metrics(mode_daily_baseline_rows) if mode_daily_baseline_rows else (
            (daily_baseline_metrics or {}).get("gross_modes", {}).get(mode) or {}
        )
        mode_metrics["previous_run_delta"] = {
            key: (
                mode_metrics[key] - mode_previous_metrics[key]
                if previous_rows or not is_india else 0
            )
            for key in growth_keys
        }
        mode_metrics["daily_baseline_delta"] = {
            key: (
                mode_metrics[key] - _number(mode_daily_baseline_metrics.get(key))
                if mode_daily_baseline_metrics or mode_daily_baseline_rows or not is_india else 0
            )
            for key in growth_keys
        }
        mode_dimensions_docs, mode_pages, _ = _dimension_documents(mode_dimensions)
        available = any(
            raw_row.get("bms_sid")
            and raw_row.get("district_sid")
            and any(raw_row.get(f"{GROSS_MODES[mode]}_{metric}") is not None
                    for metric in ("booked_gross", "booked_tickets"))
            for raw_row in rows
        )
        gross_modes[mode] = {
            "available": bool(available),
            "metrics": mode_metrics,
            "dimensions": mode_dimensions_docs,
            "comparison": {
                "previous_run": {
                    "available": bool(previous_rows),
                    **({"change_counts": {key: len(value) for key, value in mode_changes.items()}}
                       if not is_india else {}),
                },
                "daily_baseline": {
                    "available": bool(daily_baseline_metrics) if is_india else bool(
                        daily_baseline_rows or daily_baseline_metrics
                    ),
                    "observed_at": daily_baseline_observed_at,
                },
            },
        }
        gross_mode_pages[mode] = {
            dimension: {"gross": rankings["gross"]}
            for dimension, rankings in mode_pages.items()
        }
        gross_mode_change_pages[mode] = mode_changes
        gross_mode_history[mode] = {
            "booked_gross": mode_metrics["booked_gross"],
            "booked_tickets": mode_metrics["booked_tickets"],
            "capacity_seats": mode_metrics["capacity_seats"],
            "occupancy_rate": mode_metrics["occupancy_rate"],
            "theater_count": mode_metrics["theater_count"],
            "show_count": mode_metrics["show_count"],
        }

    return {
        "current": {
            "schema_version": 2,
            "gross_basis": gross_basis,
            "market_id": market_id,
            "movie_id": movie_id,
            "show_date": show_date,
            "run_id": run_id,
            "observed_at": observed_at,
            "currency": currency,
            "metrics": metrics,
            **({
                "tables": {
                    **{
                        dimension: items
                        for dimension, items in complete_tables.items()
                        if dimension != "theaters"
                    },
                    "theaters": {
                        "count": len(complete_tables.get("theaters", [])),
                        "top": complete_tables.get("theaters", [])[:PAGE_SIZE],
                    },
                }
            } if is_india else {"dimensions": dimension_documents}),
            **({} if is_india else {"gross_modes": gross_modes}),
            **({} if is_india else {"comparison": {
                "previous_run": {
                    "available": bool(previous_rows),
                    "change_counts": {key: len(value) for key, value in previous_changes.items()},
                },
                "daily_baseline": {
                    "available": bool(daily_baseline_rows or daily_baseline_metrics),
                    "observed_at": daily_baseline_observed_at,
                    "dimensions": daily_dimension_documents,
                    "change_counts": {key: len(value) for key, value in daily_changes.items()},
                },
            }}),
        },
        "details": {
            show_id: {
                **{
                    key: raw_row[key]
                    for key in (
                        "state", "city", "region", "venue", "venue_code", "cinema_id",
                        "sid", "bms_sid", "district_sid", "showTime",
                        "normalized_show_time", "total_tickets", "booked_tickets",
                        "booked_gross", "occupancy", "source",
                        "language", "format", "chain", "is_extra", "t_id",
                    )
                    if key in raw_row
                },
                "time_bucket_name": normalized_row["time_bucket_name"],
                **({
                    "territory_group": normalized_row["territory_group_name"],
                    "territory": normalized_row["territory_name"],
                } if is_india else {}),
                **({} if is_india else {
                    f"{prefix}_{metric}": raw_row[f"{prefix}_{metric}"]
                    for prefix in GROSS_MODES.values()
                    for metric in (
                        "total_tickets", "booked_tickets", "booked_gross"
                    )
                    if f"{prefix}_{metric}" in raw_row
                }),
            }
            for raw_row, normalized_row in zip(rows, normalized)
            for show_id in (normalized_row["show_id"],)
        },
        **({} if is_india else {"comparison_baseline": {
            show_id: {
                key: raw_row[key]
                for key in (
                    "state", "city", "region", "venue", "venue_code", "cinema_id",
                    "sid", "bms_sid", "district_sid", "showTime", "normalized_show_time",
                    "total_tickets", "booked_tickets", "total_gross", "booked_gross",
                    "occupancy", "source", "language", "format", "bms_total_tickets",
                    "district_total_tickets", "higher_total_tickets", "lower_total_tickets",
                    "average_total_tickets", "bms_booked_tickets", "district_booked_tickets",
                    "higher_booked_tickets", "lower_booked_tickets", "average_booked_tickets",
                    "bms_booked_gross", "district_booked_gross", "higher_booked_gross",
                    "lower_booked_gross", "average_booked_gross",
                    "bms_total_gross", "district_total_gross", "higher_total_gross",
                    "lower_total_gross", "average_total_gross",
                )
                if key in raw_row
            }
            for raw_row, normalized_row in zip(rows, normalized)
            if not normalized_row["is_extra"]
            for show_id in (normalized_row["show_id"],)
        }}),
        **({} if is_india else {"kpi_baseline": build_kpi_baseline(rows, market_id)}),
        "dimension_pages": ({
            "theaters": {
                "gross": {
                    page_number: page_rows
                    for page_number, page_rows in dimension_pages.get("theaters", {}).get("gross", {}).items()
                    if page_number != "0001"
                }
            }
        } if is_india else dimension_pages),
        **({} if is_india else {"gross_mode_pages": gross_mode_pages}),
        **({} if is_india else {"gross_mode_change_pages": gross_mode_change_pages}),
        **({} if is_india else {"daily_dimension_pages": daily_dimension_pages}),
        **({} if is_india else {"change_pages": {
            "previous_run": previous_changes,
            "daily_baseline": daily_changes,
        }}),
        "history_entry": {
            "run_id": run_id,
            "timestamp": observed_at,
            "total_gross": metrics["booked_gross"],
            "booked_tickets": metrics["booked_tickets"],
            "capacity_seats": metrics["capacity_seats"],
            "occupancy": metrics["occupancy_rate"],
            "venues": metrics["theater_count"],
            "shows": metrics["show_count"],
            "fast_fillings": metrics["fast_fillings"],
            "sold_outs": metrics["sold_outs"],
            **({} if is_india else {"gross_modes": gross_mode_history}),
        },
    }


def publish_analytics_payload(
    db,
    market_id,
    movie_id,
    show_date,
    payload,
    update_daily_baseline=False,
    update_advance_snapshot=False,
    as_of_date=None,
):
    """Stage summaries and independently fetchable pages before publishing a pointer."""
    publish_started = time.monotonic()
    root = f"markets/{market_id}/movies/{movie_id}/dates/{show_date}"
    run_id = payload["current"]["run_id"]
    effective_as_of_date = date.fromisoformat(
        as_of_date or datetime.now(timezone.utc).date().isoformat()
    )
    show_day = date.fromisoformat(show_date)
    payload = _prepare_rtdb_value(payload, f"{root}/analytics_v2/runs/{run_id}")
    db.reference(f"markets/{market_id}/movie_index/{movie_id}").update({
        "movie_id": movie_id,
        "name": str(movie_id).replace("-", " ").replace("_", " ").title(),
    })
    run_root = f"{root}/analytics_v2/runs/{run_id}"
    db.reference(f"{run_root}/summary").set(payload["current"])

    shows = payload["details"]
    ordered_show_ids = sorted(
        shows,
        key=lambda show_id: (
            -_number(shows[show_id].get("booked_gross")),
            show_id,
        ),
    )
    detail_run_root = f"{root}/movie_details/runs/{run_id}"
    detail_batch = {}
    detail_batch_bytes = 0
    detail_batch_pages = 0
    detail_page_count = 0
    detail_batch_count = 0

    def publish_detail_batch():
        nonlocal detail_batch, detail_batch_bytes, detail_batch_pages, detail_batch_count
        if not detail_batch:
            return
        db.reference(detail_run_root).update(detail_batch)
        detail_batch = {}
        detail_batch_bytes = 0
        detail_batch_pages = 0
        detail_batch_count += 1

    for offset in range(0, len(ordered_show_ids), PAGE_SIZE):
        page_number = offset // PAGE_SIZE + 1
        page_ids = ordered_show_ids[offset:offset + PAGE_SIZE]
        page_key = f"{page_number:04d}"
        page = {
            show_id: shows[show_id] for show_id in page_ids
        }
        page_path = f"pages/{page_key}"
        page_bytes = len(
            json.dumps(page, separators=(",", ":")).encode("utf-8")
        ) + len(page_path) + 16
        if detail_batch and (
            detail_batch_pages >= DETAIL_UPLOAD_BATCH_PAGES
            or detail_batch_bytes + page_bytes > DETAIL_UPLOAD_BATCH_BYTES
        ):
            publish_detail_batch()
        detail_batch[page_path] = page
        detail_batch_bytes += page_bytes
        detail_batch_pages += 1
        detail_page_count += 1
    publish_detail_batch()

    page_updates = {}
    for dimension, sortings in payload["dimension_pages"].items():
        for sort_key, pages in sortings.items():
            for page_number, page_rows in pages.items():
                page_updates[
                    f"pages/dimensions/{dimension}/{sort_key}/{page_number}"
                ] = page_rows
    for gross_mode, dimensions in payload.get("gross_mode_pages", {}).items():
        for dimension, sortings in dimensions.items():
            for sort_key, pages in sortings.items():
                for page_number, page_rows in pages.items():
                    page_updates[
                        f"pages/gross_modes/{gross_mode}/{dimension}/{sort_key}/{page_number}"
                    ] = page_rows
    for gross_mode, changes in payload.get("gross_mode_change_pages", {}).items():
        for change_type, changed_rows in changes.items():
            ordered_changes = sorted(
                changed_rows,
                key=lambda row: (
                    -_number(row.get("gross", row.get("booked_gross"))),
                    row.get("show_id", ""),
                ),
            )
            for offset in range(0, len(ordered_changes), PAGE_SIZE):
                page_number = offset // PAGE_SIZE + 1
                page_updates[
                    f"pages/gross_modes/{gross_mode}/comparisons/previous_run/{change_type}/{page_number:04d}"
                ] = ordered_changes[offset:offset + PAGE_SIZE]
    for dimension, sortings in payload.get("daily_dimension_pages", {}).items():
        for sort_key, pages in sortings.items():
            for page_number, page_rows in pages.items():
                page_updates[
                    f"pages/daily_dimensions/{dimension}/{sort_key}/{page_number}"
                ] = page_rows

    for comparison_name, changes in payload.get("change_pages", {}).items():
        for change_type, changed_rows in changes.items():
            ordered_changes = sorted(
                changed_rows,
                key=lambda row: (
                    -_number(row.get("gross", row.get("booked_gross"))),
                    row.get("show_id", ""),
                ),
            )
            for offset in range(0, len(ordered_changes), PAGE_SIZE):
                page_number = offset // PAGE_SIZE + 1
                page_updates[
                    f"pages/comparisons/{comparison_name}/{change_type}/{page_number:04d}"
                ] = ordered_changes[offset:offset + PAGE_SIZE]
    if page_updates:
        db.reference(run_root).update(page_updates)
    logging.info(
        "Staged Firebase pages in %.1f seconds: %d detail pages across %d writes; "
        "%d ranking pages in %d write(s).",
        time.monotonic() - publish_started,
        detail_page_count,
        detail_batch_count,
        len(page_updates),
        int(bool(page_updates)),
    )

    if str(market_id).lower() != "india":
        baseline_ref = db.reference(f"{root}/comparison_baselines/previous_run")
        baseline_ref.set({
            "run_id": run_id,
            "observed_at": payload["current"]["observed_at"],
            "shows": payload["comparison_baseline"],
        })
    if update_daily_baseline and str(market_id).lower() != "india":
        db.reference(f"{root}/comparison_baselines/daily").set({
            "run_id": run_id,
            "observed_at": payload["current"]["observed_at"],
            "shows": payload["comparison_baseline"],
        })

    db.reference(f"{root}/history/{run_id}").set(payload["history_entry"])
    published_ref = db.reference(f"{root}/published")
    previous = published_ref.get() or {}
    previous_run_id = previous.get("active_run_id")
    previous_advance_run_id = previous.get("advance_run_id")
    if (
        not update_advance_snapshot
        and show_day == effective_as_of_date
        and not previous_run_id
        and not previous_advance_run_id
    ):
        update_advance_snapshot = True
    advance_run_id = run_id if update_advance_snapshot else previous_advance_run_id
    active_detail_count = len(shows)
    active_detail_page_count = (active_detail_count + PAGE_SIZE - 1) // PAGE_SIZE
    if update_advance_snapshot:
        advance_detail_count = active_detail_count
        advance_detail_page_count = active_detail_page_count
    elif advance_run_id and advance_run_id == previous_run_id:
        advance_detail_count = int(previous.get(
            "advance_detail_count",
            previous.get("detail_count", 0),
        ))
        advance_detail_page_count = int(previous.get(
            "advance_detail_page_count",
            previous.get("detail_page_count", 0),
        ))
    elif advance_run_id:
        advance_detail_count = int(previous.get("advance_detail_count", 0))
        advance_detail_page_count = int(previous.get("advance_detail_page_count", 0))
    else:
        advance_detail_count = 0
        advance_detail_page_count = 0
    published_value = {
        "schema_version": 2,
        "active_run_id": run_id,
        "advance_run_id": advance_run_id,
        "observed_at": payload["current"]["observed_at"],
        "details_available": bool(shows),
        "detail_count": active_detail_count,
        "detail_page_size": PAGE_SIZE,
        "detail_page_count": active_detail_page_count,
        "advance_details_available": bool(advance_run_id and advance_detail_count),
    }
    if str(market_id).lower() == "india":
        published_value.update({
            "active_details_available": bool(shows),
            "active_detail_count": active_detail_count,
            "active_detail_page_count": active_detail_page_count,
            "advance_detail_count": advance_detail_count,
            "advance_detail_page_count": advance_detail_page_count,
        })
    _publish_cumulative_snapshot(
        db,
        market_id,
        movie_id,
        show_date,
        payload["current"],
        as_of_date or datetime.now(timezone.utc).date().isoformat(),
        update_advance_snapshot,
    )
    summary = payload["current"]
    metrics = summary["metrics"]
    candidate = None
    if metrics.get("show_count"):
        candidate = {
            "pulse_schema_version": 1,
            "summary_schema_version": summary["schema_version"],
            "market_id": market_id,
            "movie_id": movie_id,
            "movie_name": str(movie_id).replace("-", " ").replace("_", " ").title(),
            "show_date": show_date,
            "run_id": run_id,
            "observed_at": summary["observed_at"],
            "currency": summary["currency"],
            "gross_basis": summary["gross_basis"],
            "booked_gross": metrics["booked_gross"],
            "booked_tickets": metrics["booked_tickets"],
            "show_count": metrics["show_count"],
            "theater_count": metrics["theater_count"],
            "capacity_seats": metrics["capacity_seats"],
            "occupancy_rate": metrics["occupancy_rate"],
            "fast_fillings": metrics["fast_fillings"],
            "sold_outs": metrics["sold_outs"],
        }

    market_updates = {
        f"movies/{movie_id}/dates/{show_date}/published": published_value,
        f"movies/{movie_id}/date_index/{show_date}": {
            "has_current": show_day <= effective_as_of_date and bool(run_id),
            "has_advance": bool(advance_run_id),
        },
        f"pulse/v1/dates/{show_date}/active/{movie_id}": candidate,
    }
    if update_advance_snapshot:
        market_updates[f"pulse/v1/dates/{show_date}/advance/{movie_id}"] = candidate

    # Publish the pointer and its market-ranking entries as one commit.
    db.reference(f"markets/{market_id}").update(market_updates)

    for old_run_id in {previous_run_id, previous_advance_run_id} - {None, run_id, advance_run_id}:
        db.reference(f"{root}/movie_details/runs/{old_run_id}").delete()
        db.reference(f"{root}/analytics_v2/runs/{old_run_id}").delete()
    return previous
