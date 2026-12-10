"""Re-measure dedup for the Modern exporter's DUT-block sheets (pure functions).

The optional "Hide re-measured DUTs" filter keeps only the latest
measurement per serial number. All logic lives here — the generator
hands in the `dutInfo` dicts it already fetches and receives a drop-set
of `(fid, dutIndex)` pairs; nothing touches the Rust core or the GUI
(see the 2026-11-10 DUT Summary enhancements design, §7.2).

Matching is exact, case-sensitive string equality on the pair
(WAFER_ID, Part ID); the LAST occurrence in (Fid, DUTIndex) order wins —
"remeasured", not "best result". The wafer id rides at index 8 of the
classic dutInfo tuple (the full fetch joins Wafer_Info; Rust gives None
for a missing id — None and "" are one bucket, the no-wafer lot, which
keeps the bare-Part-ID cross-file dedup). The input is the full dutInfo
fetch in every call path (the stat-only path is repointed to it,
2026-11-17). STDF-flagged supersede rows (DUT Flag text starting with
"Superseded", the loader's own `Supersede=1` truth) drop too.

The (Fid, DUTIndex) order can be overridden with a per-Fid rank map
(`compute_fid_ranks`, below): merge-utility loads rank by Fid, open-button
loads rank by STDF timestamps — the app-default "latest" rule shared by
the wafer merge (see the 2026-11-13 wafer-merge design).
"""

import re

from deps.dut_supersede import (
    ResultMode,
    build_dut_records,
    compute_result_exclusions,
    normalize_stdf_timestamp,
    resolve_superseded_flag_text,
)

# The loader's supersede mark, as rendered by the SQL CASE into the DUT
# Flag text of the full dutInfo fetch.
_SUPERSEDED_PREFIX = "Superseded"
_XY_RE = re.compile(r"^\(\s*(-?\d+)\s*,\s*(-?\d+)\s*\)$")


def _is_superseded(info) -> bool:
    flag = info[10] if len(info) > 10 else None
    return bool(flag) and str(flag).startswith(_SUPERSEDED_PREFIX)


def _part_id(info):
    return info[1] if len(info) > 1 and info[1] else None


def _wafer_id(info):
    # slot 8 = WAFER_ID (the full fetch joins Wafer_Info; Rust gives
    # None for a missing id). None and "" are one bucket: the no-wafer
    # lot, which keeps the bare-Part-ID cross-file dedup.
    return info[8] if len(info) > 8 and info[8] else ""


def _xy_coords(info) -> tuple[int, int] | None:
    # slot 9 = "(x, y)" string from Rust or (x, y) tuple in tests.
    raw = info[9] if len(info) > 9 else None
    if isinstance(raw, (tuple, list)) and len(raw) == 2:
        try:
            return int(raw[0]), int(raw[1])
        except (TypeError, ValueError):
            return None
    if isinstance(raw, str):
        match = _XY_RE.match(raw.strip())
        if match:
            return int(match.group(1)), int(match.group(2))
    return None


def resolve_superseded_dut_info(dutInfo: dict) -> dict:
    """Return a shallow copy of ``dutInfo`` with `"Superseded - 0xNN"` flags
    decoded to their original `"Pass|Failed|Unknown - 0xNN"` status for
    Keep All (R&R) exports."""
    resolved: dict = {}
    for fid, dut_map in dutInfo.items():
        resolved_map: dict = {}
        for dut_index, info in dut_map.items():
            if info and len(info) > 10 and _is_superseded(info):
                flag = resolve_superseded_flag_text(info[10])
                updated = (
                    (*info[:10], flag, *info[11:])
                    if isinstance(info, tuple)
                    else [*info[:10], flag, *info[11:]]
                )
                resolved_map[dut_index] = updated
            else:
                resolved_map[dut_index] = info
        resolved[fid] = resolved_map
    return resolved


def file_dates_from_rows(
    rows: list[tuple], group_lengths: dict[int, int]
) -> dict[int, tuple[int, str, str]]:
    """`(Fid, Field, SubFid, Value)` rows -> `{fid: (n_subfids, FINISH_T, START_T)}`.

    `rows` is what `DatabaseFetcher.get_file_info_rows()` returns;
    `group_lengths` maps Fid -> number of SubFids in its load group.
    A file missing a field gets `""`; per fid the LEXICOGRAPHICALLY
    GREATEST Value across its subfids wins (timestamps sort correctly
    as rendered, e.g. "2026-01-09 10:00:00 (UTC+0)").
    """
    finish: dict[int, str] = {}
    start: dict[int, str] = {}
    for fid, field, _subfid, value in rows:
        if field == "FINISH_T":
            if value > finish.get(fid, ""):
                finish[fid] = value
        elif field == "START_T" and value > start.get(fid, ""):
            start[fid] = value
    return {
        fid: (group_lengths.get(fid, 1), finish.get(fid, ""), start.get(fid, ""))
        for fid in group_lengths
    }


def compute_fid_ranks(
    file_dates: dict[int, tuple[int, str, str] | tuple[int, str, str, bool | None]],
) -> dict[int, int]:
    """Ascending supersede rank per Fid — the app-default "latest" rule.

    Merge-utility mode (explicit 4th tuple flag True, or any fid with more
    than one SubFid in File_List): the user deliberately ordered the files,
    so rank = Fid. Open-button mode: Fid is arbitrary open order and must
    not be trusted, so rank follows MRR FINISH_T, falling back to MIR
    START_T when missing, with Fid breaking perfect ties — ranks 0..n-1,
    later measurement higher.
    """
    if any(
        (entry[3] if entry[3] is not None else entry[0] > 1)
        if len(entry) > 3
        else entry[0] > 1
        for entry in file_dates.values()
    ):
        return {fid: fid for fid in file_dates}
    ordered = sorted(
        file_dates,
        key=lambda fid: (
            normalize_stdf_timestamp(file_dates[fid][1] or file_dates[fid][2]),
            fid,
        ),
    )
    return {fid: rank for rank, fid in enumerate(ordered)}


def _dedup_key(info, match_wafer_xy: bool):
    wafer_id = _wafer_id(info)
    if match_wafer_xy:
        xy = _xy_coords(info)
        if xy is not None:
            return ("xy", wafer_id, xy[0], xy[1])
    part_id = _part_id(info)
    if part_id is not None:
        return ("pid", wafer_id, part_id)
    return None


def _collect(
    dutInfo: dict, selected_fids: list[int], match_wafer_xy: bool = False
) -> tuple[dict, set]:
    """One walk over the selection: the matching-key -> pairs buckets and
    the STDF-flagged-superseded pairs. Shared by the drop-set and the
    Report Overview's group-count forms."""
    selected = set(selected_fids)
    occurrences: dict[tuple, list[tuple[int, int]]] = {}
    superseded: set[tuple[int, int]] = set()
    for fid in dutInfo:
        if fid not in selected:
            continue
        for dut_index, info in dutInfo[fid].items():
            pair = (fid, dut_index)
            if _is_superseded(info):
                superseded.add(pair)
            key = _dedup_key(info, match_wafer_xy)
            if key is not None:
                occurrences.setdefault(key, []).append(pair)
    return occurrences, superseded


def compute_remeasure_stats(
    dutInfo: dict,
    selected_fids: list[int],
    fid_ranks: "dict | None" = None,
    match_wafer_xy: bool = False,
) -> "tuple[set[tuple[int, int]], int]":
    """`(drops, groups)` in ONE walk — the drop-set `compute_remeasure_drops`
    returns plus the number of key buckets with >1 selected occurrence:
    the distinct parts/dies the keep-latest filter actually re-measured
    (Report Overview's DUTs fact, 2026-11-27 ruling).
    STDF-flagged supersede rows drop without creating a group."""
    occurrences, superseded = _collect(dutInfo, selected_fids, match_wafer_xy=match_wafer_xy)
    ranks = fid_ranks or {}
    drops = set(superseded)
    for pairs in occurrences.values():
        pairs.sort(key=lambda p: (ranks.get(p[0], p[0]), p[1]))
        # ascending scan: every occurrence with a strictly later twin drops
        for index, pair in enumerate(pairs):
            if index + 1 < len(pairs):
                drops.add(pair)
    groups = sum(1 for pairs in occurrences.values() if len(pairs) > 1)
    return drops, groups


def compute_remeasure_drops(
    dutInfo: dict,
    selected_fids: list[int],
    fid_ranks: "dict | None" = None,
    match_wafer_xy: bool = False,
) -> set[tuple[int, int]]:
    """`(fid, dutIndex)` pairs the filter drops, over the export selection.

    `dutInfo` is the classic DUT-block fetch `{fid: {dutIndex: info}}`
    (superseded DUTs included). Rules, in (rank(fid), DUTIndex) order:
    (a) any row whose DUT Flag text starts with "Superseded" drops;
    (b) any row drops when another row with the same matching key exists at
    a strictly greater `(rank(fid), dutIndex)` within `selected_fids` —
    key is `(WAFER_ID, Part ID)` by default, or `(WAFER_ID, X, Y)` for
    coordinate-bearing wafer dies when `match_wafer_xy=True` (falling back
    to `(WAFER_ID, Part ID)` when no coordinates are present).
    No-wafer rows (`None`/`""` WAFER_ID) bucket together, keeping the
    bare-Part-ID cross-file dedup for lot files. Unselected fids neither
    suppress nor are dropped. `fid_ranks` (optional) overrides the raw
    Fid ordering — see `compute_fid_ranks`; without it the order is
    `(Fid, DUTIndex)`.
    """
    return compute_remeasure_stats(
        dutInfo, selected_fids, fid_ranks, match_wafer_xy=match_wafer_xy
    )[0]


def compute_result_drop_pairs(
    dutInfo: dict,
    selected_fids: list[int],
    result_mode: "ResultMode | str" = ResultMode.ALL,
    exclude_aborted: bool = False,
    include_superseded: bool = False,
) -> "set[tuple[int, int]]":
    """`(fid, dutIndex)` pairs the issue #210 result filter drops, over the
    export selection.

    `dutInfo` is the classic DUT-block fetch `{fid: {dutIndex: info}}`.
    Reuses the DUT Selection tab's engine: the 11-slot rows are parsed into
    `DutRecord`s and `compute_result_exclusions` classifies them —
    `result_mode` PASS_ONLY / FAIL_ONLY keeps only matching DUTs, and
    `exclude_aborted` additionally drops `PRR.PART_FLG` bit 2 (abnormal end)
    and Unknown-status DUTs. With `include_superseded` (Keep All R&R) the
    classification uses each run's decoded raw status; otherwise a
    superseded row is dropped by any non-ALL mode. `result_mode` accepts a
    plain string so the generator can hand in the persisted setting.
    """
    if result_mode == ResultMode.ALL and not exclude_aborted:
        return set()
    records_by_fid = build_dut_records(dutInfo)
    excl = compute_result_exclusions(
        records_by_fid,
        selected_fids,
        ResultMode(result_mode),
        exclude_aborted=exclude_aborted,
        include_superseded=include_superseded,
    )
    return pairs_from_map(excl)


def pairs_from_map(excl_map: "dict | None") -> "set[tuple[int, int]]":
    """Flatten a `{fid: {dutIndex}}` exclusion map into `(fid, dutIndex)` pairs."""
    if not excl_map:
        return set()
    return {(fid, dut) for fid, duts in excl_map.items() for dut in duts}
