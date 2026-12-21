"""
Log Timestamp Divider - Core Engine (Bursty Human Pacing, 24h Format & Submission_Logs Builder)
Generates genuinely human-like, non-predictable timestamps in strict 24-hour format:
1. Natural Work Bursts: Multiple edits/inserts happen rapidly inside 1 minute (e.g., 4-15+ logs/min
   during batch imports or rapid section edits), rather than robotic fixed 1-2 minute intervals.
2. Natural Research & Act-Switch Pauses: Short (20-75s), Medium (1.5-5m), and Deep Study / Review
   (6-14m) pauses appear realistically across the shift — especially on Act switches and Bulk Deletes.
3. Strict Shift Boundary Guarantee: Never places logs during Lunch/Tea breaks and never overflows
   past Shift End time, even for 2,000+ log files.
4. Auto Submission_Logs Sheet: Selects up to 4 diverse, randomly chosen logs per Act (prioritizing
   Edit, Delete, Split/Merge/Sub-section over Bulk Delete or all-Insert patterns) while keeping
   them in strict sequential row order inside a styled 'Submission_Logs' worksheet.
"""

import io
import re
import datetime
import random
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

TIMESTAMP_CANDIDATES = [
    "timestamp", "time", "date_time", "datetime", "log_time", "time_stamp",
    "date", "created_at", "updated_at", "modified_at", "action_time", "entry_time"
]

ACTION_CANDIDATES = [
    "action", "action_type", "operation", "activity", "type", "action type", "event"
]

ACT_CANDIDATES = [
    "act_name", "actname", "act_title", "act", "title", "law", "statute"
]

DESC_CANDIDATES = [
    "basicdescriptionwhatischanged", "basicdescription", "basic_description",
    "description", "desc", "details", "remark", "notes", "whatischanged"
]


def _pick_edits_sheet(wb, requested_sheet=None) -> str:
    """Picks the primary Edits / Changes Log sheet cleanly (never defaulting to Submission_Logs)."""
    sheet_names = wb.sheetnames
    if requested_sheet and requested_sheet in sheet_names:
        return requested_sheet
    for name in sheet_names:
        low = name.strip().lower()
        if low.startswith("edits") or low == "changes log":
            return name
    active_title = wb.active.title if wb.active else sheet_names[0]
    if active_title.strip().lower() != "submission_logs":
        return active_title
    for name in sheet_names:
        if name.strip().lower() != "submission_logs":
            return name
    return active_title


def parse_time_str(val):
    if isinstance(val, datetime.time):
        return val
    if isinstance(val, datetime.datetime):
        return val.time()
    val_str = str(val or "").strip()
    if not val_str:
        return None
    for fmt in ("%H:%M:%S", "%H:%M", "%I:%M %p", "%I:%M:%S %p", "%I:%M%p"):
        try:
            return datetime.datetime.strptime(val_str, fmt).time()
        except ValueError:
            pass
    m = re.match(r"^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(am|pm)?$", val_str, re.IGNORECASE)
    if m:
        hr = int(m.group(1))
        mn = int(m.group(2))
        sc = int(m.group(3) or 0)
        ampm = (m.group(4) or "").lower()
        if ampm == "pm" and hr < 12:
            hr += 12
        elif ampm == "am" and hr == 12:
            hr = 0
        if 0 <= hr <= 23 and 0 <= mn <= 59 and 0 <= sc <= 59:
            return datetime.time(hr, mn, sc)
    return None


def parse_date_str(val):
    if isinstance(val, datetime.date):
        return val
    if isinstance(val, datetime.datetime):
        return val.date()
    val_str = str(val or "").strip()
    if not val_str:
        return datetime.date.today()
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d", "%d.%m.%Y", "%m/%d/%Y"):
        try:
            return datetime.datetime.strptime(val_str, fmt).date()
        except ValueError:
            pass
    m = re.search(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", val_str)
    if m:
        return datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    return datetime.date.today()


def classify_action(action_str, desc_str=""):
    """Classifies a log row action into specific real-world operation categories."""
    t = (str(action_str or "") + " " + str(desc_str or "")).lower().strip()
    if "bulk delete" in t or "bulk clear" in t:
        return "bulk_delete"
    elif "delete" in t or "remove" in t:
        return "delete"
    elif "split" in t or "merge" in t:
        return "split_merge"
    elif "insert" in t or "add" in t or "new" in t:
        return "insert_provision"
    elif "edit" in t or "update" in t or "modify" in t:
        return "edit_provision"
    elif "review" in t or "format" in t or "check" in t:
        return "review"
    return "default"


def detect_excel_info(file_bytes_or_path, sheet_name=None):
    if isinstance(file_bytes_or_path, (str, Path)):
        wb = openpyxl.load_workbook(file_bytes_or_path, read_only=True, data_only=True)
    else:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes_or_path), read_only=True, data_only=True)

    try:
        sheet_names = wb.sheetnames
        target_sheet = _pick_edits_sheet(wb, requested_sheet=sheet_name)
        ws = wb[target_sheet]

        row_count = 0
        headers = []
        sample_rows = []
        detected_date = None
        empty_streak = 0

        for r_idx, row_values in enumerate(ws.iter_rows(values_only=True), start=1):
            if r_idx == 1:
                hdr_raw = list(row_values)
                while len(hdr_raw) > 20 and hdr_raw[-1] is None:
                    hdr_raw.pop()
                headers = [str(c).strip() if c is not None else f"Column_{i+1}" for i, c in enumerate(hdr_raw)]
                continue

            if len(headers) and len(row_values) > len(headers):
                row_values = row_values[:len(headers)]

            if _is_row_nonempty(row_values):
                empty_streak = 0
                row_count += 1
                if len(sample_rows) < 10:
                    sample_rows.append([str(c) if c is not None else "" for c in row_values])

                if not detected_date:
                    for c in row_values:
                        if isinstance(c, datetime.datetime) or isinstance(c, datetime.date):
                            detected_date = c.strftime("%Y-%m-%d")
                            break
                        elif isinstance(c, str):
                            m = re.search(r"\b(\d{4}[-/.]\d{2}[-/.]\d{2})\b", c)
                            if m:
                                detected_date = m.group(1).replace("/", "-").replace(".", "-")
                                break
            else:
                empty_streak += 1
                if row_count > 0 and empty_streak >= 200:
                    break
    finally:
        try:
            wb.close()
        except Exception:
            pass

    if not detected_date:
        ist_now = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=5, minutes=30)))
        detected_date = ist_now.strftime("%Y-%m-%d")

    ts_col_idx, _, _, _ = _detect_column_indices(headers, timestamp_col=None)
    timestamp_col_name = headers[ts_col_idx - 1] if 1 <= ts_col_idx <= len(headers) else ""

    return {
        "sheet_names": sheet_names,
        "active_sheet": target_sheet,
        "headers": headers,
        "timestamp_col_idx": ts_col_idx,
        "timestamp_col_name": timestamp_col_name,
        "total_rows": row_count,
        "detected_date": detected_date,
        "sample_rows": sample_rows
    }


def generate_action_realistic_timeline(
    target_date,
    shift_start,
    shift_end,
    breaks,
    row_actions,
    row_acts=None,
    mode="natural",
    start_buffer_minutes=8,
    end_buffer_minutes=3,
    random_seed=None
):
    """
    Generates authentic human-like, bursty 24-hour timestamps strictly within working shift windows:
    - Ends cleanly ~3-4 minutes before shift_end (when default end_buffer_minutes=3).
    - New Act title changes get a 4-5 minute pause before the first log of the new Act.
    - Immediately after a new Act (and in normal bursts), 2-3 rapid entries fall within ~10-15s,
      followed by a ~30-40s pause (with occasional 2-3+ min reading/review pauses across the shift).
    - Guarantees strictly ascending timestamps within [d_start, d_end] and zero logs in break windows.
    """
    num_rows = len(row_actions)
    if num_rows <= 0:
        return []

    rng = random.Random(random_seed) if random_seed is not None else random.Random()

    d_start = datetime.datetime.combine(target_date, shift_start) + datetime.timedelta(minutes=start_buffer_minutes)
    d_end = datetime.datetime.combine(target_date, shift_end) - datetime.timedelta(minutes=end_buffer_minutes)

    if d_start >= d_end:
        d_start = datetime.datetime.combine(target_date, shift_start) + datetime.timedelta(minutes=1)
        d_end = datetime.datetime.combine(target_date, shift_end) - datetime.timedelta(minutes=1)

    if d_start >= d_end:
        raise ValueError("Shift start time must be earlier than shift end time.")

    # Clip & merge break windows
    clean_breaks = []
    for bs, be in breaks:
        b_dt_start = datetime.datetime.combine(target_date, bs)
        b_dt_end = datetime.datetime.combine(target_date, be)
        if b_dt_start >= b_dt_end:
            continue
        b_clip_s = max(d_start, b_dt_start)
        b_clip_e = min(d_end, b_dt_end)
        if b_clip_s < b_clip_e:
            clean_breaks.append((b_clip_s, b_clip_e))

    clean_breaks.sort(key=lambda x: x[0])

    merged_breaks = []
    for b in clean_breaks:
        if not merged_breaks:
            merged_breaks.append(b)
        else:
            prev_s, prev_e = merged_breaks[-1]
            if b[0] <= prev_e:
                merged_breaks[-1] = (prev_s, max(prev_e, b[1]))
            else:
                merged_breaks.append(b)

    # Active working segments excluding breaks
    segments = []
    cur = d_start
    for bs, be in merged_breaks:
        if bs > cur:
            segments.append((cur, bs))
        cur = max(cur, be)
    if cur < d_end:
        segments.append((cur, d_end))

    durations = [(s[1] - s[0]).total_seconds() for s in segments]
    total_working_sec = sum(durations)

    if total_working_sec <= 0:
        raise ValueError("No working time available in the shift after subtracting breaks.")

    if num_rows == 1:
        return [segments[0][0] + datetime.timedelta(minutes=rng.randint(2, min(8, max(2, int(durations[0] // 60)))))]

    if mode == "uniform":
        step = total_working_sec / (num_rows + 1)
        offsets = [step * (i + 1) for i in range(num_rows)]
    else:
        types = [classify_action(a) for a in row_actions]

        # Classify every consecutive gap with natural human rhythm:
        # - Act title change  -> 4-5 min delay, then 2-3 rapid (10-15s) entries, then 30-40s pause
        # - Within an Act     -> bursts of 2-3 rapid (10-15s) entries separated by 30-40s or 2-3 min pauses
        # - Bulk delete       -> 2-3.5 min preparation pause
        gap_kinds = []
        raw_gaps = []
        entries_since_pause = 1  # row 0 is the 1st entry of the initial burst
        next_burst_len = rng.randint(2, 3)
        post_act_protected = False

        for i in range(1, num_rows):
            cur_type = types[i]
            prev_type = types[i - 1]
            prev_act = str(row_acts[i - 1] or "").strip().lower() if row_acts else ""
            cur_act = str(row_acts[i] or "").strip().lower() if row_acts else ""
            act_changed = bool(prev_act and cur_act and prev_act != cur_act)

            if act_changed:
                gap_kinds.append("act_change")
                raw_gaps.append(rng.uniform(240.0, 300.0))  # 4-5 minutes on new Act title
                entries_since_pause = 1
                next_burst_len = rng.randint(2, 3)
                post_act_protected = True
            elif cur_type == "bulk_delete":
                gap_kinds.append("bulk_delete")
                raw_gaps.append(rng.uniform(120.0, 210.0))  # 2-3.5 minutes before bulk delete
                entries_since_pause = 1
                next_burst_len = rng.randint(2, 3)
                post_act_protected = False
            elif entries_since_pause >= next_burst_len or (prev_type == "bulk_delete" and cur_type != "insert_provision"):
                if post_act_protected:
                    # First pause after the 2-3 rapid entries of a new Act: 30-40s
                    gap_kinds.append("short_pause_locked")
                    raw_gaps.append(rng.uniform(30.0, 40.0))
                    post_act_protected = False
                elif rng.random() < 0.72:
                    gap_kinds.append("short_pause")
                    raw_gaps.append(rng.uniform(30.0, 40.0))  # 30-40s randomized pause
                else:
                    gap_kinds.append("medium_pause")
                    raw_gaps.append(rng.uniform(120.0, 185.0))  # 2-3 min randomized pause
                entries_since_pause = 1
                next_burst_len = rng.randint(2, 3)
            else:
                gap_kinds.append("burst")
                if post_act_protected or rng.random() < 0.85:
                    raw_gaps.append(rng.uniform(9.5, 15.5))  # 10-15s rapid entry range
                else:
                    raw_gaps.append(rng.uniform(16.0, 24.0))  # slight organic edit variance
                entries_since_pause += 1

        # Anchor last timestamp strictly 1-59s before d_end (so default end_buffer_minutes=3 lands 3-4 min before shift_end)
        end_pad_sec = min(rng.uniform(1.0, 59.0), max(1.0, total_working_sec * 0.1))
        start_offset = min(rng.uniform(45.0, 240.0), max(1.0, (total_working_sec - end_pad_sec) * 0.015))
        target_span = max(1.0, total_working_sec - start_offset - end_pad_sec)
        total_raw = sum(raw_gaps)

        if total_raw > target_span:
            med_indices = [idx for idx, k in enumerate(gap_kinds) if k in ("medium_pause", "bulk_delete")]
            reg_pause_indices = [
                idx for idx, k in enumerate(gap_kinds)
                if k in ("medium_pause", "bulk_delete", "short_pause", "short_pause_locked")
            ]
            med_sum = sum(raw_gaps[idx] for idx in med_indices)
            reg_pause_sum = sum(raw_gaps[idx] for idx in reg_pause_indices)
            act_sum = sum(g for g, k in zip(raw_gaps, gap_kinds) if k == "act_change")
            burst_sum = sum(g for g, k in zip(raw_gaps, gap_kinds) if k == "burst")
            deficit = total_raw - target_span

            if med_sum > 0 and deficit <= med_sum * 0.70:
                # Tier 1: trim only medium/bulk_delete pauses; keep act_change (4-5m), 30-40s & 10-15s intact
                med_scale = (med_sum - deficit) / med_sum
                med_set = set(med_indices)
                final_gaps = [g * med_scale if i in med_set else g for i, g in enumerate(raw_gaps)]
            elif reg_pause_sum > 0 and (target_span - burst_sum - act_sum) >= reg_pause_sum * 0.45:
                # Tier 2: trim regular pauses; keep act_change (4-5m) & rapid 10-15s bursts intact
                reg_scale = (target_span - burst_sum - act_sum) / reg_pause_sum
                reg_set = set(reg_pause_indices)
                final_gaps = [g * reg_scale if i in reg_set else g for i, g in enumerate(raw_gaps)]
            else:
                # Tier 3: ultra-dense file — scale proportionally to preserve hierarchy (act > medium > short > burst)
                scale = target_span / max(1.0, total_raw)
                final_gaps = [g * scale for g in raw_gaps]
        else:
            extra = target_span - total_raw
            expand_weights = [0.0] * len(raw_gaps)
            if extra > 0:
                med_indices = [idx for idx, k in enumerate(gap_kinds) if k in ("medium_pause", "bulk_delete")]
                short_unlocked_indices = [idx for idx, k in enumerate(gap_kinds) if k == "short_pause"]
                all_pause_indices = [idx for idx, k in enumerate(gap_kinds) if k != "burst"]
                med_sum = sum(raw_gaps[idx] for idx in med_indices)

                if med_indices and extra <= max(med_sum * 2.5, len(med_indices) * 300.0):
                    # Tier 1: absorb extra inside medium/bulk_delete pauses only
                    for idx in med_indices:
                        expand_weights[idx] = rng.uniform(0.3, 1.8)
                else:
                    # Tier 2: promote a random subset of unlocked short pauses while keeping ~45% at 30-40s,
                    # preserving Act-change (4-5m), first post-Act 30-40s pause, and 10-15s bursts
                    promote_count = int(len(short_unlocked_indices) * 0.55)
                    if not med_indices and promote_count == 0 and short_unlocked_indices:
                        promote_count = max(1, len(short_unlocked_indices) // 2)
                    promoted = rng.sample(short_unlocked_indices, promote_count) if promote_count > 0 else []
                    tier2_pool = med_indices + promoted

                    if tier2_pool and (extra / len(tier2_pool)) <= 780.0:
                        for idx in med_indices:
                            expand_weights[idx] = rng.uniform(0.6, 1.9)
                        for idx in promoted:
                            expand_weights[idx] = rng.uniform(0.35, 1.4)
                    elif all_pause_indices:
                        # Tier 3: sparse file — spread across pauses (keeping bursts rapid and Act switches balanced)
                        for idx in all_pause_indices:
                            k = gap_kinds[idx]
                            if k == "act_change":
                                expand_weights[idx] = rng.uniform(0.35, 0.85)
                            elif k == "short_pause_locked":
                                expand_weights[idx] = rng.uniform(0.25, 0.65)
                            else:
                                expand_weights[idx] = rng.uniform(0.65, 1.65)

            w_sum = sum(expand_weights)
            if w_sum > 0:
                final_gaps = [
                    g + (w / w_sum) * extra
                    for g, w in zip(raw_gaps, expand_weights)
                ]
            else:
                scale = target_span / max(1.0, total_raw)
                final_gaps = [g * scale for g in raw_gaps]

        offsets = [start_offset]
        cur_off = start_offset
        for g in final_gaps:
            cur_off += g
            offsets.append(cur_off)

        # Hard clamp within total_working_sec so timestamps NEVER overflow past shift_end!
        max_off = max(1.0, total_working_sec - 1.0)
        if offsets[-1] > max_off:
            scale = (max_off - offsets[0]) / max(1e-6, (offsets[-1] - offsets[0]))
            base0 = offsets[0]
            offsets = [base0 + (o - base0) * scale for o in offsets]

    # Map active-work cumulative offsets onto real working segments (automatically skipping all breaks!)
    results = []
    for off in offsets:
        rem = max(0.0, off)
        placed = False
        for (s_start, s_end), dur in zip(segments, durations):
            if rem <= dur:
                dt = s_start + datetime.timedelta(seconds=round(rem))
                results.append(dt.replace(microsecond=0))
                placed = True
                break
            rem -= dur
        if not placed:
            results.append(segments[-1][1].replace(microsecond=0) - datetime.timedelta(seconds=1))

    # Keep strictly non-decreasing (and ascending when enough seconds exist) & strictly inside segments
    # Zero break-window overlap guaranteed
    clean_results = []
    prev_dt = None
    last_end_dt = segments[-1][1].replace(microsecond=0)

    for idx, dt in enumerate(results):
        cur_dt = min(dt, last_end_dt)
        # Skip break if rounding landed directly on break boundary
        for bs, be in merged_breaks:
            if bs <= cur_dt < be:
                cur_dt = be + datetime.timedelta(seconds=rng.randint(15, 65))
        cur_dt = min(cur_dt, last_end_dt)

        if prev_dt is not None and cur_dt <= prev_dt:
            # Only nudge forward by 1s if there is room remaining before shift end
            remaining_rows = num_rows - idx
            room_sec = (last_end_dt - prev_dt).total_seconds()
            if room_sec > remaining_rows:
                candidate = prev_dt + datetime.timedelta(seconds=1)
                for bs, be in merged_breaks:
                    if bs <= candidate < be:
                        candidate = be + datetime.timedelta(seconds=rng.randint(10, 45))
                if candidate <= last_end_dt:
                    cur_dt = candidate
                else:
                    cur_dt = prev_dt
            else:
                # Extremely dense log where multiple events genuinely occur in the same second
                cur_dt = prev_dt

        clean_results.append(cur_dt)
        prev_dt = cur_dt

    return clean_results


def _find_source_column(headers, candidates):
    """Finds 1-based column index matching any candidate normalized header name."""
    for idx, h in enumerate(headers, start=1):
        if not h:
            continue
        clean_h = re.sub(r"[^a-zA-Z0-9]", "", str(h).lower())
        for cand in candidates:
            if cand == clean_h:
                return idx
    for idx, h in enumerate(headers, start=1):
        if not h:
            continue
        clean_h = re.sub(r"[^a-zA-Z0-9]", "", str(h).lower())
        for cand in candidates:
            if cand in clean_h:
                return idx
    return None


def _is_row_nonempty(row_vals) -> bool:
    for v in row_vals:
        if v is None:
            continue
        if isinstance(v, str):
            if v.strip() != "":
                return True
        else:
            return True
    return False


def _detect_column_indices(headers, timestamp_col=None):
    """Detects 1-based column indices for Timestamp, Action, Act Name, and Description."""
    total_cols = len(headers)
    ts_col_idx = 1
    ts_explicit = False
    action_col_idx = None
    act_col_idx = None
    desc_col_idx = None

    for idx, h in enumerate(headers, start=1):
        if not h:
            continue
        clean_h = re.sub(r"[^a-zA-Z0-9]", "", str(h).lower())

        if timestamp_col is not None:
            if isinstance(timestamp_col, int) and idx == timestamp_col:
                ts_col_idx = idx
                ts_explicit = True
            elif str(h).strip().lower() == str(timestamp_col).strip().lower():
                ts_col_idx = idx
                ts_explicit = True
        elif not ts_explicit:
            for cand in TIMESTAMP_CANDIDATES:
                if cand in clean_h:
                    ts_col_idx = idx
                    ts_explicit = True
                    break

        if not action_col_idx:
            for cand in ACTION_CANDIDATES:
                if cand in clean_h:
                    action_col_idx = idx
                    break

        if not act_col_idx:
            for cand in ACT_CANDIDATES:
                if cand in clean_h:
                    act_col_idx = idx
                    break

        if not desc_col_idx:
            for cand in DESC_CANDIDATES:
                if cand in clean_h:
                    desc_col_idx = idx
                    break

    if not ts_explicit and ts_col_idx == 1 and total_cols >= 2 and timestamp_col is None:
        ts_col_idx = 2

    return ts_col_idx, action_col_idx, act_col_idx, desc_col_idx


def _classify_submission_action(action_val, desc_val="") -> str:
    """Classifies row Action for Submission_Logs diversity (checks Action column first)."""
    a_text = str(action_val or "").lower().strip()
    t = a_text if a_text else str(desc_val or "").lower().strip()
    if "bulk delete" in t or "bulk clear" in t:
        return "bulk_delete"
    if "delete" in t or "remove" in t:
        return "delete"
    if "edit" in t or "update" in t or "modify" in t:
        return "edit"
    if "split" in t or "merge" in t or "review" in t or "format" in t:
        return "transform"
    if "sub-section" in t or "subsection" in t or "add sub" in t:
        return "sub_add"
    if "insert" in t or "add" in t or "new" in t:
        return "insert"
    return "other"


def _select_diverse_sequential_logs(entries: list, max_rows: int = 4, rng=None) -> list:
    """
    Randomly selects up to `max_rows` (4) logs from an Act while:
    1. Avoiding repetitive Bulk Delete / all-Insert patterns when other actions exist.
    2. Prioritizing ~1 random Edit + ~1 random Delete + Transform/Sub-add variety.
    3. Preserving the exact chronological/sequential row order (_seq ascending).
    """
    if len(entries) <= max_rows:
        return sorted(entries, key=lambda e: e["_seq"])

    if rng is None:
        rng = random.Random()

    buckets = {
        "bulk_delete": [],
        "delete": [],
        "edit": [],
        "transform": [],
        "sub_add": [],
        "insert": [],
        "other": [],
    }
    for e in entries:
        cat = _classify_submission_action(e.get("action"), e.get("desc"))
        buckets[cat].append(e)

    non_bulk = [
        e for cat, lst in buckets.items() if cat != "bulk_delete" for e in lst
    ]
    # Prefer non-Bulk Delete rows whenever at least 4 non-bulk rows exist
    use_non_bulk_only = len(non_bulk) >= max_rows

    chosen = []
    chosen_seqs = set()

    def _pick_from(cands):
        avail = [c for c in cands if c["_seq"] not in chosen_seqs]
        if not avail:
            return False
        picked = rng.choice(avail)
        chosen.append(picked)
        chosen_seqs.add(picked["_seq"])
        return True

    # 1. Pick 1 random Edit (prefer explicit 'edit' label first if available, else update/modify)
    explicit_edits = [e for e in buckets["edit"] if "edit" in str(e.get("action") or "").lower()]
    if not _pick_from(explicit_edits):
        _pick_from(buckets["edit"])

    # 2. Pick 1 random single Delete (never Bulk Delete unless insufficient rows overall)
    if len(chosen) < max_rows:
        _pick_from(buckets["delete"])

    # 3. Pick 1 random Transform / Add Sub-section / Other for variety
    if len(chosen) < max_rows:
        _pick_from(buckets["transform"] + buckets["sub_add"] + buckets["other"])

    # 4. Fill remaining slots prioritizing non-insert actions (so sheets heavy on Inserts stay balanced)
    if len(chosen) < max_rows:
        non_insert_pools = [
            buckets["edit"],
            buckets["transform"],
            buckets["sub_add"],
            buckets["delete"],
            buckets["other"],
        ]
        # Optionally include at most 1 random Insert if Act has mix, otherwise prefer non-inserts first
        if buckets["insert"] and len(chosen) == max_rows - 1 and rng.random() < 0.40:
            _pick_from(buckets["insert"])

        while len(chosen) < max_rows:
            rng.shuffle(non_insert_pools)
            picked_any = False
            for pool in non_insert_pools:
                if _pick_from(pool):
                    picked_any = True
                    break
            if not picked_any:
                break

    # 5. Fill remaining slots randomly across Insert rows (spread across the Act, never fixed first rows)
    if len(chosen) < max_rows:
        avail_ins = [e for e in buckets["insert"] if e["_seq"] not in chosen_seqs]
        need = max_rows - len(chosen)
        if avail_ins:
            for item in rng.sample(avail_ins, min(need, len(avail_ins))):
                chosen.append(item)
                chosen_seqs.add(item["_seq"])

    # 6. Last-resort fallback if fewer than 4 non-bulk rows existed in a >4 row Act
    if len(chosen) < max_rows and not use_non_bulk_only:
        avail_bulk = [e for e in buckets["bulk_delete"] if e["_seq"] not in chosen_seqs]
        need = max_rows - len(chosen)
        if avail_bulk:
            for item in rng.sample(avail_bulk, min(need, len(avail_bulk))):
                chosen.append(item)
                chosen_seqs.add(item["_seq"])

    # Always preserve original sequential row order within the Act
    chosen.sort(key=lambda e: e["_seq"])
    return chosen


def _new_submission_collector(src_headers: list) -> dict:
    return {
        "col_act": _find_source_column(src_headers, ACT_CANDIDATES),
        "col_sec_num": _find_source_column(src_headers, ["sectionnumber", "sectionno", "secno", "sectionnum"]),
        "col_sec_name": _find_source_column(src_headers, ["sectionname", "sectiontitle", "sectitle"]),
        "col_subsec": _find_source_column(src_headers, ["subsectionno", "subsectionnumber", "subsectionnum", "subsection"]),
        "col_action": _find_source_column(src_headers, ACTION_CANDIDATES),
        "col_desc": _find_source_column(src_headers, DESC_CANDIDATES),
        "grouped_raw": {},
        "act_order": [],
        "seq": 0,
    }


def _collect_submission_row(collector: dict, row_vals) -> None:
    def _get(col_idx):
        if col_idx and (col_idx - 1) < len(row_vals):
            return row_vals[col_idx - 1]
        return None

    act_name_val = _get(collector["col_act"]) if collector["col_act"] else "General"
    act_key = str(act_name_val).strip() if act_name_val is not None and str(act_name_val).strip() != "" else "General"

    if act_key not in collector["grouped_raw"]:
        collector["grouped_raw"][act_key] = []
        collector["act_order"].append(act_key)

    collector["seq"] += 1
    collector["grouped_raw"][act_key].append({
        "_seq": collector["seq"],
        "act_name": act_name_val if act_name_val is not None else act_key,
        "sec_num": _get(collector["col_sec_num"]),
        "sec_name": _get(collector["col_sec_name"]),
        "sub_sec": _get(collector["col_subsec"]),
        "action": _get(collector["col_action"]),
        "desc": _get(collector["col_desc"]),
    })


def _finalize_submission_groups(collector: dict, max_per_act: int = 4, rng=None):
    selected = {}
    for act_key in collector["act_order"]:
        selected[act_key] = _select_diverse_sequential_logs(
            collector["grouped_raw"][act_key],
            max_rows=max_per_act,
            rng=rng,
        )
    return collector["act_order"], selected


def _extract_submission_groups(rows_iter, max_cols: int, src_headers: list, max_per_act: int = 4, rng=None):
    """Collects rows across each Act in O(N) and picks up to 4 diverse sequential random logs per Act."""
    collector = _new_submission_collector(src_headers)
    empty_streak = 0

    for row_vals in rows_iter:
        if not _is_row_nonempty(row_vals):
            empty_streak += 1
            if collector["act_order"] and empty_streak >= 200:
                break
            continue
        empty_streak = 0
        _collect_submission_row(collector, row_vals)

    return _finalize_submission_groups(collector, max_per_act=max_per_act, rng=rng)


def build_submission_logs_sheet(wb, edits_ws, target_date_str: str, user_name: str = "", precomputed=None):
    """
    Creates/replaces the 'Submission_Logs' sheet immediately after the Edits sheet
    with up to 4 diverse, sequential, randomly picked logs per Act and merged Col A.
    """
    # Remove any prior Submission_Logs sheet so no duplicate 'Submission_Logs1' gets created
    for sname in list(wb.sheetnames):
        if sname.strip().lower() == "submission_logs":
            del wb[sname]

    edits_idx = wb.sheetnames.index(edits_ws.title)
    ws_sub = wb.create_sheet(title="Submission_Logs", index=edits_idx + 1)
    ws_sub.views.sheetView[0].showGridLines = True
    ws_sub.freeze_panes = "A2"

    if precomputed is not None:
        act_order, grouped_acts = precomputed
    else:
        # Single-pass O(N) scan using iter_rows (avoids O(N^2) edits_ws.max_column inside row loops)
        first_row_iter = next(edits_ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
        src_headers = list(first_row_iter)
        while len(src_headers) > 20 and src_headers[-1] is None:
            src_headers.pop()
        max_cols = max(1, len(src_headers))
        act_order, grouped_acts = _extract_submission_groups(
            edits_ws.iter_rows(min_row=2, max_col=max_cols, values_only=True),
            max_cols,
            src_headers,
        )

    # Exact Row 1 Headers
    headers = [
        "#",
        "Act Name",
        "Section Number",
        "Section Name",
        "Sub-Section No",
        "Action",
        "Basic Description (What is changed)",
        "Date",
        "Name"
    ]
    ws_sub.append(headers)
    ws_sub.row_dimensions[1].height = 26

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    green_fill = PatternFill(start_color="92D050", end_color="92D050", fill_type="solid")
    no_fill = PatternFill(fill_type=None)
    data_font = Font(name="Calibri", size=11, bold=False, color="000000")
    thin_side = Side(border_style="thin", color="CBD5E1")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_desc = Alignment(horizontal="left", vertical="center", wrap_text=True)

    for c_idx in range(1, 10):
        h_cell = ws_sub.cell(row=1, column=c_idx)
        h_cell.fill = header_fill
        h_cell.font = header_font
        h_cell.alignment = header_align

    # Column widths
    col_widths = {
        "A": 8, "B": 48, "C": 15, "D": 35, "E": 15,
        "F": 22, "G": 55, "H": 12, "I": 14
    }
    for col_letter, width in col_widths.items():
        ws_sub.column_dimensions[col_letter].width = width

    clean_user = str(user_name or "").strip()
    cur_row = 2

    for act_num, act_key in enumerate(act_order, start=1):
        rows = grouped_acts[act_key]
        start_row = cur_row

        for offset, entry in enumerate(rows):
            r = cur_row
            ws_sub.row_dimensions[r].height = 22

            vals = [
                act_num if offset == 0 else None,
                entry["act_name"],
                entry["sec_num"],
                entry["sec_name"],
                entry["sub_sec"],
                entry["action"],
                entry["desc"],
                target_date_str,
                clean_user
            ]

            for c_idx, val in enumerate(vals, start=1):
                cell = ws_sub.cell(row=r, column=c_idx, value=val)
                cell.font = data_font
                cell.border = thin_border
                cell.fill = green_fill if c_idx <= 7 else no_fill

                if c_idx in (1, 3, 5, 8, 9):
                    cell.alignment = align_center
                elif c_idx == 7:
                    cell.alignment = align_desc
                else:
                    cell.alignment = align_left

            cur_row += 1

        end_row = cur_row - 1
        if end_row > start_row:
            ws_sub.merge_cells(start_row=start_row, start_column=1, end_row=end_row, end_column=1)
            # Re-apply border, fill, font, alignment on all cells in merged Col A range after merge
            for m_r in range(start_row, end_row + 1):
                mc = ws_sub.cell(row=m_r, column=1)
                mc.border = thin_border
                mc.fill = green_fill
                mc.font = data_font
                mc.alignment = align_center

    return len(act_order), max(0, cur_row - 2), len(list(ws_sub.merged_cells.ranges))


def distribute_excel_timestamps(
    file_bytes_or_path,
    target_date_str,
    shift_start_str,
    shift_end_str,
    breaks_list,
    sheet_name=None,
    timestamp_col=None,
    mode="natural",
    start_buffer_minutes=8,
    end_buffer_minutes=3,
    apply_light_blue_theme=False,
    user_name="",
    output_path=None,
    preview_only=False
):
    if preview_only:
        if isinstance(file_bytes_or_path, (str, Path)):
            wb = openpyxl.load_workbook(file_bytes_or_path, read_only=True, data_only=True)
        else:
            wb = openpyxl.load_workbook(io.BytesIO(file_bytes_or_path), read_only=True, data_only=True)
    else:
        if isinstance(file_bytes_or_path, (str, Path)):
            wb = openpyxl.load_workbook(file_bytes_or_path)
        else:
            wb = openpyxl.load_workbook(io.BytesIO(file_bytes_or_path))

    try:
        target_sheet = _pick_edits_sheet(wb, requested_sheet=sheet_name)
        ws = wb[target_sheet]

        target_date = parse_date_str(target_date_str)
        shift_start = parse_time_str(shift_start_str) or datetime.time(9, 30)
        shift_end = parse_time_str(shift_end_str) or datetime.time(18, 30)

        clean_breaks = []
        for b in breaks_list:
            if isinstance(b, (tuple, list)) and len(b) >= 2:
                bs = parse_time_str(b[0])
                be = parse_time_str(b[1])
                if bs and be and bs < be:
                    clean_breaks.append((bs, be))

        first_row_raw = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
        first_row = list(first_row_raw)
        while len(first_row) > 20 and first_row[-1] is None:
            first_row.pop()
        total_cols = max(1, len(first_row))

        ts_col_idx, action_col_idx, act_col_idx, desc_col_idx = _detect_column_indices(first_row, timestamp_col=timestamp_col)

        # Shared single-pass collector for Submission_Logs (4 diverse sequential rows per Act)
        sub_collector = _new_submission_collector(first_row)

        data_row_indices = []
        original_timestamps = []
        row_actions = []
        row_acts = []
        empty_streak = 0

        for r_idx, row_vals in enumerate(ws.iter_rows(min_row=2, max_col=total_cols, values_only=True), start=2):
            if not _is_row_nonempty(row_vals):
                empty_streak += 1
                if data_row_indices and empty_streak >= 200:
                    break
                continue
            empty_streak = 0

            data_row_indices.append(r_idx)

            if len(original_timestamps) < 50:
                orig_ts = row_vals[ts_col_idx - 1] if (ts_col_idx - 1) < len(row_vals) else None
                if isinstance(orig_ts, datetime.datetime):
                    original_timestamps.append(orig_ts.strftime("%Y-%m-%d %H:%M:%S"))
                else:
                    original_timestamps.append(str(orig_ts or "").strip())

            act_val = row_vals[action_col_idx - 1] if action_col_idx and (action_col_idx - 1) < len(row_vals) else ""
            desc_val = row_vals[desc_col_idx - 1] if desc_col_idx and (desc_col_idx - 1) < len(row_vals) else ""
            act_name_val = row_vals[act_col_idx - 1] if act_col_idx and (act_col_idx - 1) < len(row_vals) else ""

            combined_action = f"{act_val or ''} {desc_val or ''}".strip()
            row_actions.append(combined_action or "default")
            row_acts.append(str(act_name_val or ""))

            _collect_submission_row(sub_collector, row_vals)

        act_order, grouped_acts = _finalize_submission_groups(sub_collector, max_per_act=4)

        num_rows = len(data_row_indices)
        if num_rows == 0:
            raise ValueError("No data rows found in the selected sheet to update.")

        # Generate bursty human-like 24-hour timestamps
        new_timestamps = generate_action_realistic_timeline(
            target_date=target_date,
            shift_start=shift_start,
            shift_end=shift_end,
            breaks=clean_breaks,
            row_actions=row_actions,
            row_acts=row_acts,
            mode=mode,
            start_buffer_minutes=start_buffer_minutes,
            end_buffer_minutes=end_buffer_minutes
        )

        formatted_date = target_date.strftime("%Y-%m-%d")
        acts_count = len(act_order)
        sub_rows = sum(len(grouped_acts[k]) for k in act_order)
        merged_cnt = sum(1 for k in act_order if len(grouped_acts[k]) > 1)

        if not preview_only:
            # Preserve original Excel headers, styles, and widths; update Timestamp strictly in 24-hour format
            for pos, r_idx in enumerate(data_row_indices):
                dt_val = new_timestamps[pos]
                dt_str = dt_val.strftime("%Y-%m-%d %H:%M:%S")
                ts_cell = ws.cell(row=r_idx, column=ts_col_idx)
                ts_cell.value = dt_str
                if ts_cell.number_format and "am/pm" in str(ts_cell.number_format).lower():
                    ts_cell.number_format = "General"

            # Build/Update Submission_Logs sheet from single-pass precomputed groups (no double scan!)
            acts_count, sub_rows, merged_cnt = build_submission_logs_sheet(
                wb=wb,
                edits_ws=ws,
                target_date_str=formatted_date,
                user_name=user_name,
                precomputed=(act_order, grouped_acts),
            )

        shift_duration_sec = (datetime.datetime.combine(target_date, shift_end) - datetime.datetime.combine(target_date, shift_start)).total_seconds()
        break_total_sec = sum(
            (datetime.datetime.combine(target_date, be) - datetime.datetime.combine(target_date, bs)).total_seconds()
            for bs, be in clean_breaks
        )
        work_total_sec = max(0, shift_duration_sec - break_total_sec)
        avg_sec_per_log = (work_total_sec / num_rows) if num_rows else 0

        stats = {
            "num_rows": num_rows,
            "target_date": formatted_date,
            "shift_start": shift_start.strftime("%H:%M:%S"),
            "shift_end": shift_end.strftime("%H:%M:%S"),
            "total_breaks": len(clean_breaks),
            "break_minutes": int(break_total_sec // 60),
            "working_hours": round(work_total_sec / 3600.0, 2),
            "avg_minutes_per_log": round(avg_sec_per_log / 60.0, 2),
            "first_timestamp": new_timestamps[0].strftime("%Y-%m-%d %H:%M:%S") if new_timestamps else None,
            "last_timestamp": new_timestamps[-1].strftime("%Y-%m-%d %H:%M:%S") if new_timestamps else None,
            "submission_logs": {
                "acts_count": acts_count,
                "rows_count": sub_rows,
                "merged_ranges": merged_cnt
            },
            "preview_comparisons": [
                {
                    "row_num": data_row_indices[i],
                    "original": original_timestamps[i] if i < len(original_timestamps) else "",
                    "new": new_timestamps[i].strftime("%Y-%m-%d %H:%M:%S")
                }
                for i in range(min(num_rows, 50))
            ]
        }

        if preview_only:
            return stats, None

        if output_path:
            out_p = Path(output_path)
            out_p.parent.mkdir(parents=True, exist_ok=True)
            wb.save(out_p)
            return stats, str(out_p)
        else:
            out_stream = io.BytesIO()
            wb.save(out_stream)
            out_stream.seek(0)
            return stats, out_stream.getvalue()
    finally:
        try:
            wb.close()
        except Exception:
            pass
