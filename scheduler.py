"""
scheduler.py
------------
PM schedule generation and validation engine.

  get_month_days()       – returns the number of days in a given month
  generate_pm_schedule() – builds the optimised crane schedule
  validate_schedule()    – checks all rules and returns a validation report
"""

import random
import calendar as cal_mod
import logging
from typing import Dict, List, Optional, Any

logger = logging.getLogger(__name__)


def get_month_days(year: int, month: int) -> int:
    """Return the number of days in the given calendar month."""
    return cal_mod.monthrange(year, month)[1]


def generate_pm_schedule(
    crane_list:         List[str],
    month_days:         int,
    critical_count:     int,
    critical_freq:      int,
    normal_freq:        int,
    max_cranes_per_day: int = 2,
    custom_critical:    Optional[List[str]] = None,
) -> Dict[str, List[int]]:
    """
    Build an optimised monthly PM schedule for all cranes.

    Scheduling Rules (v3 — Full Coverage)
    ──────────────────────────────────────
    1. EVERY day must have at least 1 crane scheduled (no empty days).
    2. EVERY day must have at least 1 CRITICAL crane.
    3. Max ``max_cranes_per_day`` cranes per day (soft cap — relaxed only when
       coverage rules cannot otherwise be satisfied).
    4. No crane on consecutive days (gap ≥ 2 days between same crane's PMs).
    5. Same crane is evenly spaced across the month.
    6. Adjacent cranes in the list prefer different days (crane-gap rule).
    7. Validated: correct frequency, no consecutive days, full day coverage,
       every day has ≥ 1 critical crane.

    Strategy
    ─────────
    Phase 1 – Even-spacing assignment (respects all hard rules).
    Phase 2 – Coverage sweep: for every empty day, add the most appropriate
               crane without violating consecutive-day constraint.
    Phase 3 – Critical-coverage sweep: for every day without a critical crane,
               add the critical crane with the fewest PMs that doesn't violate
               the consecutive constraint.

    Parameters
    ──────────
    crane_list         : ordered list of all crane keys
    month_days         : number of days in the target month
    critical_count     : first N cranes treated as CRITICAL
    critical_freq      : PMs per month for critical cranes
    normal_freq        : PMs per month for normal cranes
    max_cranes_per_day : soft daily crane cap
    custom_critical    : explicit list overriding the first-N rule

    Returns
    ───────
    { crane_key: [day1, day2, ...] } for every crane
    """

    def is_critical(crane: str, idx: int) -> bool:
        if custom_critical:
            return crane in custom_critical
        return idx < critical_count

    critical_set = set(
        custom_critical if custom_critical else crane_list[:critical_count]
    )

    # ── Phase 1: Initial even-spacing assignment ──────────────────────────────
    schedule:   Dict[str, List[int]] = {}
    day_load:   Dict[int, int]       = {d: 0 for d in range(1, month_days + 1)}
    day_cranes: Dict[int, List[str]] = {d: [] for d in range(1, month_days + 1)}

    for idx, crane in enumerate(crane_list):
        freq     = critical_freq if is_critical(crane, idx) else normal_freq
        interval = month_days / freq
        chosen:  List[int] = []

        for slot in range(freq):
            ideal = round(interval * slot + interval / 2)
            ideal = max(1, min(month_days, ideal))

            candidate = None
            best_score = 9_999

            # Search outward from ideal day
            for radius in range(0, month_days + 1):
                deltas = [0] if radius == 0 else [radius, -radius]
                for delta in deltas:
                    d = ideal + delta
                    if d < 1 or d > month_days:
                        continue
                    if d in chosen:
                        continue
                    if any(abs(d - c) < 2 for c in chosen):   # consecutive check
                        continue
                    if day_load[d] >= max_cranes_per_day:       # cap check
                        continue
                    # Crane-gap rule: avoid same day as the previous crane index
                    if idx > 0:
                        prev_idx = idx - 1
                        prev_crane = crane_list[prev_idx] if prev_idx < len(crane_list) else None
                        if prev_crane and prev_crane in day_cranes[d]:
                            continue
                    score = day_load[d] * 10 + abs(d - ideal)
                    if score < best_score:
                        best_score = score
                        candidate  = d
                if candidate is not None:
                    break

            # Relaxed fallback: ignore crane-gap rule
            if candidate is None:
                for radius in range(0, month_days + 1):
                    for delta in ([0] if radius == 0 else [radius, -radius]):
                        d = ideal + delta
                        if d < 1 or d > month_days:
                            continue
                        if d in chosen:
                            continue
                        if any(abs(d - c) < 2 for c in chosen):
                            continue
                        if day_load[d] < max_cranes_per_day:
                            candidate = d
                            break
                    if candidate is not None:
                        break

            # Last resort: ignore daily cap
            if candidate is None:
                for d in sorted(
                    range(1, month_days + 1),
                    key=lambda x: (day_load[x], abs(x - ideal), random.random()),
                ):
                    if d not in chosen and not any(abs(d - c) < 2 for c in chosen):
                        candidate = d
                        break

            if candidate is not None:
                chosen.append(candidate)
                day_load[candidate]    += 1
                day_cranes[candidate].append(crane)

        schedule[crane] = sorted(chosen)

    # ── Phase 2: Coverage sweep — every day must have ≥ 1 crane ──────────────
    uncovered = [d for d in range(1, month_days + 1) if day_load[d] == 0]

    for d in uncovered:
        best_crane     = None
        best_extra_load = 9_999

        for crane in crane_list:
            days = schedule[crane]
            if d in days:
                continue
            if any(abs(d - existing) < 2 for existing in days):
                continue    # consecutive violation
            if len(days) < best_extra_load:
                best_extra_load = len(days)
                best_crane      = crane

        if best_crane:
            schedule[best_crane].append(d)
            schedule[best_crane].sort()
            day_load[d] += 1
            day_cranes[d].append(best_crane)

    # ── Phase 3: Critical-coverage sweep — every day must have ≥ 1 critical ──
    for d in range(1, month_days + 1):
        has_critical = any(c in critical_set for c in day_cranes[d])
        if has_critical:
            continue

        best_crit  = None
        best_score = 9_999

        for crane in critical_set:
            days = schedule[crane]
            if d in days:
                continue
            if any(abs(d - existing) < 2 for existing in days):
                continue    # consecutive violation
            score = len(days) * 100 + day_load[d]
            if score < best_score:
                best_score = score
                best_crit  = crane

        if best_crit:
            schedule[best_crit].append(d)
            schedule[best_crit].sort()
            day_load[d] += 1
            day_cranes[d].append(best_crit)
        else:
            # Last resort: allow adding a critical crane even if consecutive
            for crane in critical_set:
                if d not in schedule[crane]:
                    schedule[crane].append(d)
                    schedule[crane].sort()
                    day_load[d] += 1
                    day_cranes[d].append(crane)
                    break

    logger.info(
        f"Schedule generated: {len(crane_list)} cranes, "
        f"{sum(len(v) for v in schedule.values())} total PM events"
    )
    return schedule


def validate_schedule(
    schedule:        Dict[str, List[int]],
    critical_cranes: List[str],
    critical_freq:   int,
    normal_freq:     int,
    month_days:      int = 31,
) -> Dict[str, Any]:
    """
    Validate the generated schedule against all business rules.

    Rules checked
    ─────────────
    1. Frequency match per crane (extra PMs for coverage are flagged as info)
    2. No consecutive days for the same crane
    3. Every day has ≥ 1 crane (coverage)
    4. Every day has ≥ 1 critical crane (critical coverage)

    Returns
    ───────
    {
      valid               : bool   (True only if no ❌ issues)
      issues              : list of human-readable strings
      total_pm_events     : int
      max_cranes_per_day  : int    (actual peak load)
      day_load            : { day: count }
      day_critical_load   : { day: critical_count }
      days_covered        : int
      days_with_critical  : int
      total_days          : int
      coverage_pct        : float  (%)
      critical_coverage_pct: float (%)
    }
    """
    issues         = []
    total_scheduled = 0
    critical_set   = set(critical_cranes)

    day_load:     Dict[int, int] = {d: 0 for d in range(1, month_days + 1)}
    day_critical: Dict[int, int] = {d: 0 for d in range(1, month_days + 1)}

    for crane, days in schedule.items():
        is_crit  = crane in critical_set
        expected = critical_freq if is_crit else normal_freq
        total_scheduled += len(days)

        # Frequency check
        if len(days) < expected:
            issues.append(f"❌ {crane}: expected {expected} PMs, got {len(days)}")
        elif len(days) > expected:
            issues.append(
                f"ℹ️ {crane}: scheduled {len(days)}× (extra for daily coverage)"
            )

        # Consecutive check
        sorted_days = sorted(days)
        for i in range(len(sorted_days) - 1):
            if sorted_days[i + 1] - sorted_days[i] <= 1:
                issues.append(
                    f"⚠️ {crane}: consecutive days "
                    f"{sorted_days[i]} & {sorted_days[i+1]}"
                )

        for d in days:
            day_load[d]     = day_load.get(d, 0) + 1
            if is_crit:
                day_critical[d] = day_critical.get(d, 0) + 1

    # Coverage: every day must have ≥ 1 crane
    uncovered = [d for d in range(1, month_days + 1) if day_load.get(d, 0) == 0]
    if uncovered:
        issues.append(f"❌ Days with NO crane scheduled: {uncovered}")

    # Critical coverage: every day must have ≥ 1 critical crane
    no_critical = [d for d in range(1, month_days + 1) if day_critical.get(d, 0) == 0]
    if no_critical:
        issues.append(f"⚠️ Days without a CRITICAL crane: {no_critical}")

    max_day_load       = max(day_load.values(), default=0)
    days_covered       = sum(1 for d in range(1, month_days + 1) if day_load.get(d, 0) > 0)
    days_with_critical = sum(1 for d in range(1, month_days + 1) if day_critical.get(d, 0) > 0)

    return {
        "valid":                  len([i for i in issues if i.startswith("❌")]) == 0,
        "issues":                 issues,
        "total_pm_events":        total_scheduled,
        "max_cranes_per_day":     max_day_load,
        "day_load":               day_load,
        "day_critical_load":      day_critical,
        "days_covered":           days_covered,
        "days_with_critical":     days_with_critical,
        "total_days":             month_days,
        "coverage_pct":           round(days_covered       / month_days * 100, 1),
        "critical_coverage_pct":  round(days_with_critical / month_days * 100, 1),
    }
