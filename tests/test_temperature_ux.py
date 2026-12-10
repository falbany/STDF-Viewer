"""Tests for issue #30 — DUT temperature handling in the UX.

Covers the shared grammar (`deps/temperature.py`), the temperature-scoped
Latest Only keys and filter (`deps/dut_supersede.py`), the DataInterface
split data path (per-(file, temperature) Trend/Histo panels + table row
splits + exclusion union), the live custom-regex re-resolution, and the
offscreen Qt UI pieces (Temperature Selection group box, DUT Summary
Temperature column + numeric sort, export dialog group box seeding).
"""

import os
import sqlite3

import numpy as np
import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from deps.temperature import (
    compile_part_id_pattern,
    distinct_temperature_groups,
    format_temperature_group,
    format_temperature_label,
    parse_temperature,
    parse_temperature_text,
    part_id_base,
    resolve_dut_temperature,
    temperature_drop_map_from_records,
    temperature_drop_pairs_from_dut_info,
    temperature_sort_key,
)


# ---------------------------------------------------------------------------
# Grammar (matrix ported from tests/exporter/test_helpers.py, now testing
# the shared module directly)
# ---------------------------------------------------------------------------


class TestParseTemperature:
    def test_tag_matrix(self):
        assert parse_temperature("SN541_T25C") == 25.0
        assert parse_temperature("SN541_T25.5C") == 25.5
        assert parse_temperature("SN541_T-5C") == -5.0
        assert parse_temperature("SN541_T+25C") == 25.0
        assert parse_temperature("SN541_T298K") == 24.85  # Kelvin -> °C
        assert parse_temperature("SN541_T25_C") == 25.0
        assert parse_temperature("SN541_T25") == 25.0  # no unit, end of string
        assert parse_temperature("SN541_T25_DIE1") == 25.0
        assert parse_temperature("SN541_T25_") == 25.0
        assert parse_temperature("sn541_t25c") == 25.0  # case-insensitive

    def test_loose_units(self):
        assert parse_temperature("SN_T25CELSIUS") == 25.0
        assert parse_temperature("SN_T25[C]") == 25.0
        assert parse_temperature("SN_T25°C") == 25.0
        assert parse_temperature("SN_T25 KELVIN") == -248.15
        assert parse_temperature("SN_T25 °") == 25.0

    def test_false_positives(self):
        # the anti-goal: trailing junk after a digit run is NOT a tag
        assert parse_temperature("SN541_T255X") is None
        assert parse_temperature("SN541") is None
        assert parse_temperature("") is None
        assert parse_temperature(None) is None

    def test_last_match_wins(self):
        assert parse_temperature("SN_T25C_DIE_T85C") == 85.0

    def test_part_id_base(self):
        assert part_id_base("SN541_T25C") == "SN541"
        assert part_id_base("SN541_T25_DIE1") == "SN541_DIE1"
        assert part_id_base("SN541_T25_") == "SN541_"
        assert part_id_base("SN541") == "SN541"
        assert part_id_base(None) == ""


class TestParseTemperatureText:
    def test_matrix(self):
        assert parse_temperature_text("25") == 25.0
        assert parse_temperature_text("25.5 °C") == 25.5
        assert parse_temperature_text("298 K") == 24.85
        assert parse_temperature_text("-40C") == -40.0
        assert parse_temperature_text("N/A") is None
        assert parse_temperature_text(None) is None
        assert parse_temperature_text(25.0) == 25.0
        assert parse_temperature_text(float("nan")) is None

    def test_composite_takes_first_subfile(self):
        # the documented merge-group limitation (issue #30)
        assert parse_temperature_text("#1 → 25C\n#2 → -40C") == 25.0


class TestResolverAndLabels:
    def test_part_id_tag_wins_over_file_temperature(self):
        assert resolve_dut_temperature("SN1_T85C", 25.0) == 85.0
        assert resolve_dut_temperature("SN1", 25.0) == 25.0
        assert resolve_dut_temperature("SN1", None) is None
        # 0.0 is a value, never a fallback trigger
        assert resolve_dut_temperature("SN1_T0C", 25.0) == 0.0
        assert resolve_dut_temperature(None, 0.0) == 0.0

    def test_labels(self):
        assert format_temperature_label(25.0) == "25"
        assert format_temperature_label(85.5) == "85.5"
        assert format_temperature_label(-55.0) == "-55"
        assert format_temperature_group(25.0) == "T25°C"
        assert format_temperature_group(-5.0) == "T-5°C"
        assert format_temperature_group(None) == "T?"

    def test_sort_key_none_last(self):
        assert distinct_temperature_groups([85.0, None, -5.0, 25.0]) == [-5.0, 25.0, 85.0, None]
        assert distinct_temperature_groups([]) == []
        assert distinct_temperature_groups([None, None]) == [None]


class TestCustomPattern:
    def test_valid_pattern_replaces_builtin(self):
        # "SN<digits>-<temp>C" style, e.g. SN041-25.5C
        pattern = compile_part_id_pattern(r"-(?P<temp>[+-]?\d+(?:\.\d+)?)C$")
        assert pattern is not None
        assert parse_temperature("SN041-25.5C", pattern) == 25.5
        # the built-in grammar does NOT match this shape
        assert parse_temperature("SN041-25.5C") is None

    def test_kelvin_unit_conversion_applies_to_custom_unit(self):
        pattern = compile_part_id_pattern(r"_T(?P<temp>[+-]?\d+(?:\.\d+)?)\s*(?P<unit>[CK])")
        assert parse_temperature("SN_T298K", pattern) == 24.85

    def test_invalid_pattern_falls_back_to_builtin(self):
        assert compile_part_id_pattern("([unclosed") is None
        # no `temp` named group -> contract violation
        assert compile_part_id_pattern(r"_T(\d+)") is None
        # the built-in grammar still parses after a rejected pattern
        assert parse_temperature("SN_T25C") == 25.0

    def test_empty_is_builtin(self):
        assert compile_part_id_pattern("") is None
        assert compile_part_id_pattern(None) is None


class TestDropMapsAndPairs:
    def _records(self, temps_by_dut):
        """Minimal duck-typed records (fid=0)."""
        from deps.dut_supersede import DutRecord

        return {
            0: [
                DutRecord(
                    fid=0, dut_index=dut, part_id=None, head=1, site=1, hbin=1,
                    sbin=1, wafer_id=None, wafer_index=None, x=None, y=None,
                    status="Pass", stdf_superseded=False, temperature=temp,
                )
                for dut, temp in temps_by_dut.items()
            ]
        }

    def test_drop_map_from_records(self):
        records = self._records({1: 25.0, 2: 85.0, 3: None})
        # keep only T25 -> duts 2 and 3 drop
        assert temperature_drop_map_from_records(records, [0], [25.0]) == {0: {2, 3}}
        # keep T25 + T? -> only dut 2 drops
        assert temperature_drop_map_from_records(records, [0], [25.0, None]) == {0: {2}}
        # everything checked -> nothing drops
        assert temperature_drop_map_from_records(records, [0], [25.0, 85.0, None]) == {}

    def test_drop_pairs_from_dut_info(self):
        dut_info = {
            0: {
                1: (0, "SN1_T25C", "", "Head 1 - Site 1", "", "10", "", "", "", "", "Pass - 0x00"),
                2: (0, "SN2_T85C", "", "Head 1 - Site 1", "", "10", "", "", "", "", "Pass - 0x00"),
                3: (0, "SN3", "", "Head 1 - Site 1", "", "10", "", "", "", "", "Pass - 0x00"),
            }
        }
        file_temps = {0: 25.0}  # untagged SN3 falls back to the file temperature
        assert temperature_drop_pairs_from_dut_info(dut_info, [0], [25.0], file_temps) == {(0, 2)}
        assert temperature_drop_pairs_from_dut_info(dut_info, [0], [25.0, 85.0], file_temps) == set()
        # without a file temperature the untagged DUT is the T? group
        assert temperature_drop_pairs_from_dut_info(dut_info, [0], [25.0, 85.0], None) == {(0, 3)}

    def test_drop_pairs_with_custom_pattern(self):
        dut_info = {
            0: {
                1: (0, "SN041-25C", "", "Head 1 - Site 1", "", "10", "", "", "", "", "Pass - 0x00"),
            }
        }
        pattern = compile_part_id_pattern(r"-(?P<temp>[+-]?\d+(?:\.\d+)?)C$")
        assert temperature_drop_pairs_from_dut_info(dut_info, [0], [25.0], None, pattern) == set()
        assert temperature_drop_pairs_from_dut_info(dut_info, [0], [85.0], None, pattern) == {(0, 1)}


# ---------------------------------------------------------------------------
# DataInterface end-to-end over a synthetic multi-temperature session
# ---------------------------------------------------------------------------

from deps.DataInterface import DataInterface
from deps.SharedSrc import REC

_SCHEMA_SQL = """
CREATE TABLE File_List (
    Fid INTEGER, SubFid INTEGER, Filename TEXT,
    Lot_ID TEXT, Sublot_ID TEXT, Product_ID TEXT, Flow_ID TEXT,
    PRIMARY KEY (Fid, SubFid)
);
CREATE TABLE File_Info (
    Fid INTEGER, SubFid INTEGER, Field TEXT, Value TEXT,
    PRIMARY KEY (Fid, SubFid, Field)
);
CREATE TABLE Wafer_Info (
    Fid INTEGER, HEAD_NUM INTEGER, WaferIndex INTEGER,
    PART_CNT INTEGER, RTST_CNT INTEGER, ABRT_CNT INTEGER,
    GOOD_CNT INTEGER, FUNC_CNT INTEGER,
    WAFER_ID TEXT, FABWF_ID TEXT, FRAME_ID TEXT, MASK_ID TEXT,
    USR_DESC TEXT, EXC_DESC TEXT,
    PRIMARY KEY (Fid, WaferIndex)
) WITHOUT ROWID;
CREATE TABLE Dut_Info (
    Fid INTEGER, HEAD_NUM INTEGER, SITE_NUM INTEGER, DUTIndex INTEGER,
    TestCount INTEGER, TestTime INTEGER, PartID TEXT, PartText TEXT,
    HBIN INTEGER, SBIN INTEGER, Flag INTEGER,
    WaferIndex INTEGER, XCOORD INTEGER, YCOORD INTEGER, Supersede INTEGER,
    PRIMARY KEY (Fid, DUTIndex)
) WITHOUT ROWID;
CREATE TABLE Dut_Counts (
    Fid INTEGER, HEAD_NUM INTEGER, SITE_NUM INTEGER,
    PART_CNT INTEGER, RTST_CNT INTEGER, ABRT_CNT INTEGER,
    GOOD_CNT INTEGER, FUNC_CNT INTEGER
);
CREATE TABLE Test_Info (
    Fid INTEGER, TEST_ID INTEGER, TEST_NUM INTEGER, SUB_CODE INTEGER,
    TEST_NAME TEXT, RES_SCAL INTEGER, LLimit REAL, HLimit REAL, Unit TEXT,
    OPT_FLAG INTEGER, FailCount INTEGER, RTN_ICNT INTEGER, RSLT_PGM_CNT INTEGER,
    LSpec REAL, HSpec REAL, VECT_NAM TEXT, SEQ_NAME TEXT,
    PRIMARY KEY (Fid, TEST_NUM, TEST_NAME)
) WITHOUT ROWID;
CREATE TABLE PTR_Data (
    DUTIndex INTEGER, TEST_ID INTEGER, RESULT REAL, TEST_FLAG INTEGER,
    PRIMARY KEY (DUTIndex, TEST_ID)
) WITHOUT ROWID;
CREATE TABLE MPR_Data (
    DUTIndex INTEGER, TEST_ID INTEGER, RTN_RSLT BLOB, RTN_STAT BLOB, TEST_FLAG INTEGER,
    PRIMARY KEY (DUTIndex, TEST_ID)
) WITHOUT ROWID;
CREATE TABLE FTR_Data (
    DUTIndex INTEGER, TEST_ID INTEGER, TEST_FLAG INTEGER,
    PRIMARY KEY (DUTIndex, TEST_ID)
) WITHOUT ROWID;
CREATE TABLE Bin_Info (
    Fid INTEGER, BIN_TYPE TEXT, BIN_NUM INTEGER, BIN_NAME TEXT, BIN_PF TEXT,
    PRIMARY KEY (Fid, BIN_TYPE, BIN_NUM)
);
CREATE TABLE Pin_Map (
    Fid INTEGER, HEAD_NUM INTEGER, SITE_NUM INTEGER, PMR_INDX INTEGER,
    CHAN_TYP INTEGER, CHAN_NAM TEXT, PHY_NAM TEXT, LOG_NAM TEXT, From_GRP INTEGER
);
CREATE TABLE Pin_Info (
    Fid INTEGER, P_PG_INDX INTEGER, GRP_NAM TEXT, GRP_MODE INTEGER,
    GRP_RADX INTEGER, PGM_CHAR TEXT, PGM_CHAL TEXT, RTN_CHAR TEXT, RTN_CHAL TEXT,
    PRIMARY KEY (Fid, P_PG_INDX)
);
CREATE TABLE TestPin_Map (
    TEST_ID INTEGER, PMR_INDX INTEGER, PIN_TYPE TEXT,
    PRIMARY KEY (TEST_ID, PMR_INDX, PIN_TYPE)
);
CREATE TABLE Dynamic_Limits (
    DUTIndex INTEGER, TEST_ID INTEGER, LLimit REAL, HLimit REAL,
    PRIMARY KEY (DUTIndex, TEST_ID)
) WITHOUT ROWID;
CREATE TABLE Datalog (
    Fid INTEGER, RecordType TEXT, Value TEXT, AfterDUTIndex INTEGER, isBeforePRR INTEGER
);
"""


def _create_db(path: str, populate) -> DataInterface:
    conn = sqlite3.connect(path)
    try:
        conn.executescript(_SCHEMA_SQL)
        populate(conn)
        conn.commit()
    finally:
        conn.close()
    di = DataInterface()
    di.dbPath = path
    di.loadDatabase()
    return di


def _multi_temp_db(tmp_path):
    """Two files; file 0 interleaves SN_T25C / SN_T85C / SN_T-5C tags
    (mirroring the reference file, MIR TST_TEMP empty), file 1 has NO tags
    but a recorded Test Temperature of 25C. DUT values double per group so
    per-temperature stats are distinguishable."""

    def populate(conn: sqlite3.Connection):
        conn.executemany(
            "INSERT INTO File_List VALUES (?, ?, ?, '', '', '', '')",
            [(0, 0, "/tmp/multi_temp.stdf"), (1, 0, "/tmp/single_temp.stdf")],
        )
        conn.executemany(
            "INSERT INTO File_Info VALUES (?, ?, ?, ?)",
            [
                (0, 0, "BYTE_ORD", "Little endian"),
                # MIR TST_TEMP empty -> the Part-ID tags carry everything
                (1, 0, "BYTE_ORD", "Little endian"),
                (1, 0, "Test Temperature", "25C"),
            ],
        )
        conn.executemany(
            "INSERT INTO Bin_Info VALUES (?, ?, ?, ?, ?)",
            [(fid, "H", 1, "PASS", "P") for fid in (0, 1)],
        )
        rows = []
        # file 0: 3 DUTs per serial, three temperatures interleaved
        duts = []
        for serial in range(1, 4):
            for temp in (25, 85, -5):
                duts.append(f"SN{serial:04d}_T{temp}C")
        for dut_index, part_id in enumerate(duts, start=1):
            rows.append((0, 1, 1, dut_index, 1, 10, part_id, "", 1, 1, 0, None, None, None, 0))
        # file 1: two untagged DUTs, file temperature 25C covers them
        for dut_index in (1, 2):
            rows.append((1, 1, 1, dut_index, 1, 10, f"SNX{dut_index}", "", 1, 1, 0, None, None, None, 0))
        conn.executemany(
            "INSERT INTO Dut_Info VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)", rows
        )
        conn.executemany(
            "INSERT INTO Test_Info VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            [
                (0, 1, 100, int(REC.PTR), "VDD", 0, 0.0, 200.0, "V", 0, 0, 0, 0, None, None, "", ""),
                (1, 2, 100, int(REC.PTR), "VDD", 0, 0.0, 200.0, "V", 0, 0, 0, 0, None, None, "", ""),
            ],
        )
        ptr = []
        # file 0: T25 value 10, T85 value 20, T-5 value 5 (per serial)
        for dut_index in range(1, 10):
            temp_group = (dut_index - 1) % 3  # 25, 85, -5 order
            value = {0: 10.0, 1: 20.0, 2: 5.0}[temp_group]
            ptr.append((dut_index, 1, value, 0))
        # file 1: value 30 for both DUTs
        for dut_index in (1, 2):
            ptr.append((dut_index, 2, 30.0, 0))
        conn.executemany("INSERT INTO PTR_Data VALUES (?, ?, ?, ?)", ptr)

    return _create_db(str(tmp_path / "multi_temp.db"), populate)


class TestDataInterfaceTemperature:
    def test_groups_discovery_and_resolver_priority(self, tmp_path):
        di = _multi_temp_db(tmp_path)
        # Part-ID tags win; file 1's MIR TST_TEMP covers its untagged DUTs
        assert di.getTemperatureGroups() == [-5.0, 25.0, 85.0]
        assert di.hasTemperatureSplit() is True
        temps = di.getFileTemperatures()
        assert temps[0] is None  # TST_TEMP empty
        assert temps[1] == 25.0
        temp_map = di.getDutTemperatureMap()
        assert temp_map[0][1] == 25.0 and temp_map[0][2] == 85.0 and temp_map[0][3] == -5.0
        assert temp_map[1][1] == 25.0  # file fallback

    def test_temperature_exclusions(self, tmp_path):
        di = _multi_temp_db(tmp_path)
        excl = di.getTemperatureExclusions([0, 1], [25.0, -5.0])
        # file 0: only the three T85 DUTs drop (indices 2, 5, 8)
        assert excl[0] == {2, 5, 8}
        # file 1: every DUT is at the file's 25C -> nothing drops
        assert 1 not in excl

    def test_active_exclusion_union(self, tmp_path):
        di = _multi_temp_db(tmp_path)
        excl = di.getActiveDutExclusions([0, 1], checked_temps=[25.0])
        assert excl[0] == {2, 3, 5, 6, 8, 9}  # T85 + T-5 DUTs
        # with everything checked the temperature union is empty
        all_checked = di.getActiveDutExclusions([0, 1], checked_temps=[-5.0, 25.0, 85.0])
        assert all_checked == {}

    def test_trend_chart_split_shape_and_per_temp_stats(self, tmp_path):
        di = _multi_temp_db(tmp_path)
        d = di.getTrendChartData(
            (100, 0, "VDD"), 1, [-1], [0, 1],
            select_temps=di.getTemperatureGroups(),
        )
        # keys are (fid, temp) tuples; file 0 has 3 panels, file 1 one
        assert set(d["Data"].keys()) == {
            (0, 25.0), (0, 85.0), (0, -5.0), (1, 25.0),
        }
        site_data = d["Data"][(0, 25.0)][-1]
        # re-ranked sequential x, real DUT indices kept
        assert list(site_data["rankList"]) == [0, 1, 2]
        assert list(site_data["dutList"]) == [1, 4, 7]
        assert site_data["Mean"] == 10.0
        # the T85 panel recomputes its stats over its own population
        assert d["Data"][(0, 85.0)][-1]["Mean"] == 20.0
        assert d["Data"][(0, -5.0)][-1]["Mean"] == 5.0
        # file 1's DUTs ride the file-temperature group
        assert d["Data"][(1, 25.0)][-1]["Mean"] == 30.0
        # testInfo keyed the same way
        assert d["TestInfo"][(0, 85.0)]["TEST_NUM"] == 100

    def test_trend_chart_legacy_shape_untouched(self, tmp_path):
        di = _multi_temp_db(tmp_path)
        d = di.getTrendChartData((100, 0, "VDD"), 1, [-1], [0])
        # select_temps=None: legacy keys, no rankList key
        assert set(d["Data"].keys()) == {0}
        assert "rankList" not in d["Data"][0][-1]
        assert np.isclose(d["Data"][0][-1]["Mean"], np.mean([10.0, 20.0, 5.0]))

    def test_test_statistics_row_split(self, tmp_path):
        di = _multi_temp_db(tmp_path)
        d = di.getTestStatistics(
            [(100, 0, "VDD")], [1], [-1], [0],
            select_temps=di.getTemperatureGroups(),
        )
        assert d["VHeader"] == [
            "100 / Head1 / All Sites / File0 / T-5°C",
            "100 / Head1 / All Sites / File0 / T25°C",
            "100 / Head1 / All Sites / File0 / T85°C",
        ]
        means = [float(row[6]) for row in d["Rows"]]
        assert means == [5.0, 10.0, 20.0]

    def test_bin_statistics_row_split(self, tmp_path):
        di = _multi_temp_db(tmp_path)
        d = di.getBinStatistics(
            [1], [-1], [0],
            select_temps=di.getTemperatureGroups(),
        )
        # one Hardware + one Software row per temperature: bin type OUTER,
        # temperature INNER — 3 Hardware rows then 3 Software rows
        assert len(d["VHeader"]) == 6
        assert d["VHeader"][0].endswith("/ T-5°C")
        assert d["VHeader"][1].endswith("/ T25°C")
        assert d["VHeader"][2].endswith("/ T85°C")
        assert "Hardware Bin" in d["VHeader"][0]
        assert "Software Bin" in d["VHeader"][3]
        totals = [row[1][0] for row in d["Rows"]]  # the "Total: n" cells
        assert totals == ["Total: 3"] * 6

    def test_cpk_list_per_temperature(self, tmp_path):
        di = _multi_temp_db(tmp_path)
        legacy = di.getTestCpkList((100, 0, "VDD"), selectFiles=[0])
        split = di.getTestCpkList((100, 0, "VDD"), selectFiles=[0],
                                  select_temps=di.getTemperatureGroups())
        # one entry per (fid, head, site) legacy; one per temperature split
        assert len(legacy) == 1
        assert len(split) == 3

    def test_single_temp_session_stays_unsplit(self, tmp_path):
        di = _multi_temp_db(tmp_path)
        # file 1 alone: every DUT resolves to the file's 25C — one group
        di2_groups = di.getTemperatureGroups()
        assert len(di2_groups) >= 2  # sanity on the shared db
        single = _create_db(str(tmp_path / "single.db"), _single_temp_populate)
        assert single.getTemperatureGroups() == [25.0]
        assert single.hasTemperatureSplit() is False
        assert single.getTemperatureExclusions([0], [25.0]) == {}
        d = single.getTrendChartData((100, 0, "VDD"), 1, [-1], [0], select_temps=[25.0])
        # one group -> split path still works but looks like one panel
        assert set(d["Data"].keys()) == {(0, 25.0)}

    def test_unresolvable_group_tq(self, tmp_path):
        di = _create_db(str(tmp_path / "no_temp.db"), _no_temp_populate)
        assert di.getTemperatureGroups() == [None]
        assert di.hasTemperatureSplit() is False
        # T? keeps its DUTs when checked
        assert di.getTemperatureExclusions([0], [None]) == {}
        assert di.getTemperatureExclusions([0], []) == {0: {1, 2}}

    def test_regex_live_reresolution(self, tmp_path):
        di = _multi_temp_db(tmp_path)
        assert di.getTemperatureGroups() == [-5.0, 25.0, 85.0]
        # a custom regex that does not match the tags: file 0's tagged DUTs
        # unresolve to T?, but file 1's untagged DUTs STILL resolve through
        # the file's TST_TEMP (the regex never touches free-text parsing)
        getSetting().gen.part_id_temp_regex = r"T(?P<temp>\d+)F"
        try:
            di.refreshTemperatureResolution()
            assert di.getTemperatureGroups() == [25.0, None]
            assert di.hasTemperatureSplit() is True
            # ...and back to built-in
            getSetting().gen.part_id_temp_regex = ""
            di.refreshTemperatureResolution()
            assert di.getTemperatureGroups() == [-5.0, 25.0, 85.0]
        finally:
            getSetting().gen.part_id_temp_regex = ""


def _single_temp_populate(conn):
    conn.executemany(
        "INSERT INTO File_List VALUES (?, ?, ?, '', '', '', '')",
        [(0, 0, "/tmp/one.stdf")],
    )
    conn.execute("INSERT INTO File_Info VALUES (0, 0, 'BYTE_ORD', 'Little endian')")
    conn.executemany(
        "INSERT INTO Dut_Info VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        [
            (0, 1, 1, 1, 1, 10, "SN1_T25C", "", 1, 1, 0, None, None, None, 0),
            (0, 1, 1, 2, 1, 10, "SN2_T25C", "", 1, 1, 0, None, None, None, 0),
        ],
    )
    conn.executemany(
        "INSERT INTO Test_Info VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        [(0, 1, 100, int(REC.PTR), "VDD", 0, 0.0, 200.0, "V", 0, 0, 0, 0, None, None, "", "")],
    )
    conn.executemany(
        "INSERT INTO PTR_Data VALUES (?, ?, ?, ?)", [(1, 1, 1.0, 0), (2, 1, 2.0, 0)]
    )


def _no_temp_populate(conn):
    conn.executemany(
        "INSERT INTO File_List VALUES (?, ?, ?, '', '', '', '')",
        [(0, 0, "/tmp/plain.stdf")],
    )
    conn.execute("INSERT INTO File_Info VALUES (0, 0, 'BYTE_ORD', 'Little endian')")
    conn.executemany(
        "INSERT INTO Dut_Info VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        [
            (0, 1, 1, 1, 1, 10, "SN1", "", 1, 1, 0, None, None, None, 0),
            (0, 1, 1, 2, 1, 10, "SN2", "", 1, 1, 0, None, None, None, 0),
        ],
    )
    conn.executemany(
        "INSERT INTO Test_Info VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        [(0, 1, 100, int(REC.PTR), "VDD", 0, 0.0, 200.0, "V", 0, 0, 0, 0, None, None, "", "")],
    )
    conn.executemany(
        "INSERT INTO PTR_Data VALUES (?, ?, ?, ?)", [(1, 1, 1.0, 0), (2, 1, 2.0, 0)]
    )


# ---------------------------------------------------------------------------
# Temperature-scoped Latest Only (deps/dut_supersede.py)
# ---------------------------------------------------------------------------

from deps.dut_supersede import (
    DutRecord,
    build_dut_records,
    compute_latest_only_exclusions,
    compute_temperature_exclusions,
)


def _rec(fid, dut, part_id, temperature=None, wafer_id=None, x=None, y=None, superseded=False):
    return DutRecord(
        fid=fid, dut_index=dut, part_id=part_id, head=1, site=1, hbin=1, sbin=1,
        wafer_id=wafer_id, wafer_index=None, x=x, y=y,
        status="Superseded" if superseded else "Pass",
        stdf_superseded=superseded, temperature=temperature,
    )


class TestTemperatureScopedLatestOnly:
    def test_hot_never_supersedes_cold_same_part_id(self):
        records = {
            0: [_rec(0, 1, "SN1_T25C", 25.0), _rec(0, 2, "SN1_T85C", 85.0)],
            1: [_rec(1, 1, "SN1_T25C", 25.0)],  # newer fid rank
        }
        fid_ranks = {0: 0, 1: 1}
        excl = compute_latest_only_exclusions(records, [0, 1], fid_ranks)
        # T85 run of SN1 is its own bucket — never superseded by the T25 runs
        assert excl == {0: {1}}

    def test_retest_at_same_temperature_supersedes(self):
        records = {
            0: [_rec(0, 1, "SN1_T25C", 25.0)],
            1: [_rec(1, 1, "SN1_T25C", 25.0)],
        }
        excl = compute_latest_only_exclusions(records, [0, 1], {0: 0, 1: 1})
        assert excl == {0: {1}}

    def test_all_none_temps_behave_like_legacy(self):
        # no resolvable temperatures: every record carries None — the keys
        # behave exactly like the pre-#30 keying
        records = {
            0: [_rec(0, 1, "SN1"), _rec(0, 2, "SN1")],
            1: [_rec(1, 1, "SN1"), _rec(1, 2, "SN3")],
        }
        excl = compute_latest_only_exclusions(records, [0, 1], {0: 0, 1: 1})
        assert excl == {0: {1, 2}}

    def test_wafer_xy_keys_temperature_scoped(self):
        records = {
            0: [_rec(0, 1, None, 25.0, wafer_id="W1", x=3, y=4), _rec(0, 2, None, 85.0, wafer_id="W1", x=3, y=4)],
            1: [_rec(1, 1, None, 25.0, wafer_id="W1", x=3, y=4)],
        }
        excl = compute_latest_only_exclusions(records, [0, 1], {0: 0, 1: 1}, match_wafer_xy=True)
        assert excl == {0: {1}}

    def test_compute_temperature_exclusions(self):
        records = {
            0: [_rec(0, 1, "SN1_T25C", 25.0), _rec(0, 2, "SN2_T85C", 85.0), _rec(0, 3, "SN3", None)],
        }
        assert compute_temperature_exclusions(records, [0], [25.0]) == {0: {2, 3}}
        assert compute_temperature_exclusions(records, [0], [25.0, None]) == {0: {2}}
        assert compute_temperature_exclusions(records, [0], [25.0, 85.0, None]) == {}

    def test_build_dut_records_resolves_temperature(self):
        full_dut_info = {
            0: {
                1: (0, "SN1_T25C", "", "Head 1 - Site 1", "", "10", "", "", "", "", "Pass - 0x00"),
                2: (0, "SN2", "", "Head 1 - Site 1", "", "10", "", "", "", "", "Pass - 0x00"),
            }
        }
        records = build_dut_records(full_dut_info, file_temperatures={0: 42.0})
        assert records[0][0].temperature == 25.0  # tag wins
        assert records[0][1].temperature == 42.0  # file fallback


# ---------------------------------------------------------------------------
# Offscreen Qt UI pieces
# ---------------------------------------------------------------------------

from PyQt5 import QtCore, QtSql, QtWidgets

from deps.customizedQtClass import ColorSqlQueryModel, DutSortFilter, DutTableColIndex
from deps.SharedSrc import DUT_SUMMARY_QUERY, getSetting


@pytest.fixture(scope="module")
def qapp():
    app = QtWidgets.QApplication.instance()
    if app is None:
        app = QtWidgets.QApplication([])
    return app


class TestDutSummaryTemperatureColumn:
    def test_column_insertion_header_resolution_and_sort(self, qapp, tmp_path):
        del qapp
        db_path = str(tmp_path / "temp_col.db")
        conn = sqlite3.connect(db_path)
        conn.executescript(_SCHEMA_SQL)
        conn.execute("INSERT INTO File_List VALUES (0, 0, '/tmp/t.stdf', '', '', '', '')")
        conn.executemany(
            "INSERT INTO Dut_Info VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            [
                (0, 1, 0, 1, 1, 10, "SN1_T25C", "", 1, 1, 0, None, None, None, 0),
                (0, 1, 0, 2, 1, 10, "SN2_T-5C", "", 1, 1, 0, None, None, None, 0),
                (0, 1, 0, 3, 1, 10, "SN3_T85.5C", "", 1, 1, 0, None, None, None, 0),
            ],
        )
        conn.commit()
        conn.close()

        conn_name = "test_temp_col_model"
        db = QtSql.QSqlDatabase.addDatabase("QSQLITE", conn_name)
        db.setDatabaseName(db_path)
        assert db.open()
        try:
            model = ColorSqlQueryModel(None)
            model.setTemperatureEnabled(True)
            model.setTemperatureResolver(
                lambda fid, pid: resolve_dut_temperature(pid, None)
            )
            model.setQuery(QtSql.QSqlQuery(DUT_SUMMARY_QUERY, db))
            # setQuery re-inserted the virtual column after the reset
            assert model.columnCount() == int(DutTableColIndex.Temperature) + 1
            assert (
                model.headerData(
                    int(DutTableColIndex.Temperature),
                    QtCore.Qt.Orientation.Horizontal,
                    QtCore.Qt.ItemDataRole.DisplayRole,
                )
                == "Temperature"
            )
            displays = [
                model.data(model.index(r, int(DutTableColIndex.Temperature)), QtCore.Qt.ItemDataRole.DisplayRole)
                for r in range(model.rowCount())
            ]
            assert displays == ["25", "-5", "85.5"]

            # numeric ascending sort through the proxy (issue #30 lessThan case)
            proxy = DutSortFilter()
            proxy.setSourceModel(model)
            proxy.sort(int(DutTableColIndex.Temperature), QtCore.Qt.SortOrder.AscendingOrder)
            sorted_vals = [
                float(proxy.index(r, int(DutTableColIndex.Temperature)).data())
                for r in range(proxy.rowCount())
            ]
            assert sorted_vals == [-5.0, 25.0, 85.5]

            # the DUT Flag coloring still reads the EXPLICIT flag column:
            # every row is Pass -> no background override
            bg = model.data(model.index(0, int(DutTableColIndex.DutFlag)), QtCore.Qt.ItemDataRole.BackgroundColorRole)
            assert bg is None

            # disabled -> no extra column (fresh model)
            model2 = ColorSqlQueryModel(None)
            model2.setTemperatureEnabled(False)
            model2.setQuery(QtSql.QSqlQuery(DUT_SUMMARY_QUERY, db))
            assert model2.columnCount() == int(DutTableColIndex.DutFlag) + 1

            # cache reset clears memoized resolutions
            model.setTemperatureResolver(lambda fid, pid: 99.0)
            model.resetTemperatureCache()
            assert (
                model.data(model.index(0, int(DutTableColIndex.Temperature)), QtCore.Qt.ItemDataRole.DisplayRole)
                == "99"
            )
        finally:
            model.clear()
            db.close()
            del db
            QtSql.QSqlDatabase.removeDatabase(conn_name)


class TestExportDialogTemperatureBox:
    def _dialog(self, qapp, groups=None, viewer_checked=None):
        from unittest.mock import MagicMock

        from deps.uic_stdExporter import stdfExporter

        parent = QtWidgets.QWidget()
        parent.data_interface = None
        if groups is not None:
            di = parent.data_interface = MagicMock()
            di.hasTemperatureSplit.return_value = True
            di.getTemperatureGroups.return_value = list(groups)
            parent.getCheckedTemperatures = lambda: viewer_checked
        dlg = stdfExporter(parent)
        return dlg

    def test_split_temperature_lives_in_the_temperature_group(self, qapp):
        dlg = self._dialog(qapp, groups=None)
        # the Split Temperature option moved from the first page's option
        # list into the Temperature Selection group on the File/Head/Site
        # page (issue #30): same object name, new parent
        cb = dlg.exportUI.SplitTemperature_cb
        assert cb.parentWidget() is dlg.temperature_selection
        assert cb.text() == "Split Temperature"
        assert cb.toolTip()
        # navigate to the File/Head/Site page (the stacked widget hides
        # the other pages, so isVisibleTo is False from page 0)
        dlg.exportUI.stackedWidget.setCurrentIndex(2)
        # the group stays visible in Modern mode even without resolved
        # temperatures — it hosts the option; only the checkbox grid is
        # empty and the selection stays inactive
        dlg.seedTemperatureSelection()
        assert dlg.temperature_selection.isVisibleTo(dlg)
        assert dlg.temp_cb_dict == {}
        assert dlg.getSelectedTemperatures() is None
        # the classic (non-Modern) exporter hides the whole group
        # (ModernReport_cb binds `clicked`, so the programmatic setChecked
        # is followed by an explicit _sync_option_checkboxes call)
        dlg.exportUI.ModernReport_cb.setChecked(False)
        dlg._sync_option_checkboxes()
        assert not dlg.temperature_selection.isVisibleTo(dlg)
        dlg.exportUI.ModernReport_cb.setChecked(True)
        dlg._sync_option_checkboxes()
        assert dlg.temperature_selection.isVisibleTo(dlg)
        dlg.deleteLater()

    def test_split_temperature_toggle_persists_the_setting(self, qapp, monkeypatch):
        import deps.uic_stdExporter as exporter_module
        from deps.SharedSrc import getSetting

        dumped = []
        monkeypatch.setattr(exporter_module, "dumpConfigFile", lambda: dumped.append(1))
        dlg = self._dialog(qapp, groups=None)
        original = getSetting().gen.split_temperature
        try:
            dlg.exportUI.SplitTemperature_cb.setChecked(not original)
            assert getSetting().gen.split_temperature == (not original)
            assert dumped == [1]
        finally:
            getSetting().gen.split_temperature = original
        dlg.deleteLater()

    def test_progress_displayer_fetches_the_selection_from_the_dialog(self, qapp):
        """Regression: the channel round-trip handler lives on
        progressDisplayer and must fetch through the main window — calling
        the exporter dialog's method directly crashed every Modern export
        with a DUT block (AttributeError)."""
        from deps.uic_stdExporter import progressDisplayer

        groups = [-5.0, 25.0, 85.0]
        dlg = self._dialog(qapp, groups=groups, viewer_checked=[25.0])
        dlg.seedTemperatureSelection()
        # mirror MyWindow.getTemperatureSelectionForReport on the fake parent
        dlg.mainUI.getTemperatureSelectionForReport = lambda: dlg.getSelectedTemperatures()
        pd = progressDisplayer(parent=dlg)
        try:
            # the real wiring: generator emit -> progressDisplayer handler
            pd.signals.retrieveTemperatureSelectionSignal.emit()
            assert pd.channel.dataListChannel == [25.0]
        finally:
            pd.deleteLater()
        dlg.deleteLater()

    def test_box_seeded_from_viewer_selection(self, qapp):
        groups = [-5.0, 25.0, 85.0]
        dlg = self._dialog(qapp, groups=groups, viewer_checked=[25.0])
        dlg.seedTemperatureSelection()
        labels = [cb.text() for cb in dlg.temp_cb_dict.values()]
        assert labels == ["T-5°C", "T25°C", "T85°C"]
        checked = [temp for temp, cb in dlg.temp_cb_dict.items() if cb.isChecked()]
        assert checked == [25.0]
        assert dlg.getSelectedTemperatures() == [25.0]
        dlg.deleteLater()

    def test_all_checked_by_default_when_viewer_has_all(self, qapp):
        groups = [-5.0, 25.0, 85.0]
        dlg = self._dialog(qapp, groups=groups, viewer_checked=groups)
        dlg.seedTemperatureSelection()
        assert dlg.getSelectedTemperatures() == sorted(groups)
        dlg.deleteLater()


class TestSettingsDialogRegexRow:
    def test_regex_row_exists_and_round_trips(self, qapp):
        from deps.SharedSrc import getSetting
        from deps.uic_stdSettings import stdfSettings

        settings = getSetting()
        dlg = stdfSettings(None)
        dlg.initWithParentParams()
        assert dlg.settingsUI.lineEdit_partIdTempRegex.text() == settings.gen.part_id_temp_regex
        dlg.settingsUI.lineEdit_partIdTempRegex.setText("_T(?P<temp>[+-]?\\d+(?:\\.\\d+)?)C")
        user = dlg.getUserSettings()
        assert user.gen.part_id_temp_regex == "_T(?P<temp>[+-]?\\d+(?:\\.\\d+)?)C"
        dlg.deleteLater()


@pytest.fixture(scope="module")
def main_window_module():
    """Import the dashed-name STDF-Viewer.py via importlib (main-guarded,
    offscreen-safe) to exercise the real MyWindow methods."""
    import importlib.util

    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    spec = importlib.util.spec_from_file_location("stdf_viewer_main_mod", os.path.join(root, "STDF-Viewer.py"))
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class TestSplitChartRendering:
    """Offscreen rendering of (fid, temp) tuple-keyed data through the REAL
    TrendChart/HistoChart setData/draw paths (issue #30)."""

    @staticmethod
    def _split_payload():
        def mk_info():
            return {
                "TEST_NUM": 100, "TEST_NAME": "VDD", "LLimit": 0.0, "HLimit": 200.0,
                "LSpec": np.nan, "HSpec": np.nan, "Unit": "V", "SUB_CODE": int(REC.PTR),
            }

        def site_data(duts, vals):
            return {
                "Min": float(np.min(vals)), "Max": float(np.max(vals)),
                "Mean": float(np.mean(vals)), "Median": float(np.median(vals)),
                "SDev": float(np.std(vals)), "dataList": np.array(vals, float),
                "dutList": np.array(duts), "flagList": np.zeros(len(duts), int),
                "rankList": np.arange(len(duts), dtype=float),
                "dyLLimit": np.array([], float), "dyHLimit": np.array([], float),
            }

        data = {
            (0, 25.0): {-1: site_data([1, 2], [10.0, 12.0])},
            (0, 85.0): {-1: site_data([3, 4], [20.0, 22.0])},
        }
        info = {(0, 25.0): mk_info(), (0, 85.0): mk_info()}
        return {"TestInfo": info, "Data": data}

    def test_trend_and_histo_render_one_panel_per_temp(self, qapp):
        del qapp
        from deps.ChartWidgets import HistoChart, TrendChart

        payload = self._split_payload()
        tchart = TrendChart()
        tchart.setFileNames(["a.std"])
        tchart.setData(payload)
        assert bool(tchart.validData) is True
        # one panel per (fid, temp) group of file 0
        assert len(tchart.view_list) == 2

        hchart = HistoChart()
        hchart.setFileNames(["a.std"])
        hchart.setData({"TestInfo": dict(payload["TestInfo"]), "Data": payload["Data"]})
        assert bool(hchart.validData) is True
        assert len(hchart.view_list) == 2
        for view in tchart.view_list:
            # pick-mode translation installed on every split panel
            assert view.dutIndexMap is not None

        # legacy int-keyed payload still renders one panel per file
        legacy = self._split_payload()
        legacy_data = {}
        for (fid, _temp), sites in legacy["Data"].items():
            legacy_data.setdefault(fid, {}).update(sites)
            for site_data in sites.values():
                site_data.pop("rankList")
        legacy["Data"] = legacy_data
        legacy_info = legacy["TestInfo"][(0, 25.0)].copy()
        legacy["TestInfo"] = {0: legacy_info}
        lchart = TrendChart()
        lchart.setFileNames(["a.std"])
        lchart.setData(legacy)
        assert bool(lchart.validData) is True
        assert len(lchart.view_list) == 1
        assert lchart.view_list[0].dutIndexMap is None


class TestTemperatureSelectionGroupBox:
    def _holder(self, main_window_module, di):
        """A minimal stand-in carrying exactly the attributes
        refreshTemperatureCheckbox / getCheckedTemperatures /
        _hasTemperatureFilter touch — bound to the REAL methods."""
        from types import SimpleNamespace
        from unittest.mock import MagicMock

        from deps.ui.stdfViewer_MainWindows import Ui_MainWindow

        win = QtWidgets.QMainWindow()
        ui = Ui_MainWindow()
        ui.setupUi(win)
        holder = SimpleNamespace(
            ui=ui,
            # keep the window alive: the splitter is a child of it
            _win=win,
            tr=lambda s: s,
            data_interface=di,
            temp_cb_dict={},
            CHECKBOX_PER_ROW=main_window_module.MyWindow.CHECKBOX_PER_ROW,
            temperature_selection=None,
            gridLayout_temp_select=None,
            _connectedCbs=set(),
        )
        main_window_module.MyWindow._buildTemperatureSelectionUI(holder)
        # bind the real methods so self-calls (e.g. _hasTemperatureFilter
        # -> getCheckedTemperatures) resolve through the holder
        import types as _types

        for name in ("refreshTemperatureCheckbox", "getCheckedTemperatures", "_hasTemperatureFilter"):
            setattr(holder, name, _types.MethodType(getattr(main_window_module.MyWindow, name), holder))
        return holder

    def test_group_box_inserted_under_file_selection_hidden_without_split(self, qapp, main_window_module):
        from unittest.mock import MagicMock

        di = MagicMock()
        di.getTemperatureGroups.return_value = []
        holder = self._holder(main_window_module, di)
        splitter = holder.ui.Selection_splitter
        assert splitter.indexOf(holder.temperature_selection) == splitter.indexOf(holder.ui.file_selection) + 1
        main_window_module.MyWindow.refreshTemperatureCheckbox(holder)
        # <= 1 group -> hidden, no checkboxes
        assert not holder.temperature_selection.isVisibleTo(splitter)
        assert holder.temp_cb_dict == {}
        assert main_window_module.MyWindow.getCheckedTemperatures(holder) is None
        assert main_window_module.MyWindow._hasTemperatureFilter(holder) is False
        holder.ui.Selection_splitter.deleteLater()

    def test_checkboxes_built_sorted_and_counts_on_hover(self, qapp, main_window_module):
        from unittest.mock import MagicMock

        di = MagicMock()
        groups = [85.0, -5.0, 25.0, None]  # deliberately unsorted input
        di.getTemperatureGroups.return_value = sorted(groups, key=temperature_sort_key)
        di.getTemperatureGroupCounts.return_value = {25.0: 3, 85.0: 2, -5.0: 1, None: 2}
        holder = self._holder(main_window_module, di)
        main_window_module.MyWindow.refreshTemperatureCheckbox(holder)
        labels = [cb.text() for cb in holder.temp_cb_dict.values()]
        assert labels == ["T-5°C", "T25°C", "T85°C", "T?"]
        # per-group DUT count on hover
        assert "3 DUTs" in holder.temp_cb_dict[25.0].toolTip()
        assert "1 DUTs" in holder.temp_cb_dict[-5.0].toolTip()
        assert holder.temp_cb_dict[None].toolTip()
        # all checked by default
        assert main_window_module.MyWindow.getCheckedTemperatures(holder) == [-5.0, 25.0, 85.0, None]
        assert main_window_module.MyWindow._hasTemperatureFilter(holder) is False
        # unchecking one group activates the filter
        holder.temp_cb_dict[85.0].setChecked(False)
        assert main_window_module.MyWindow.getCheckedTemperatures(holder) == [-5.0, 25.0, None]
        assert main_window_module.MyWindow._hasTemperatureFilter(holder) is True
        holder.ui.Selection_splitter.deleteLater()
