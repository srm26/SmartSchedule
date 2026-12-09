# -*- coding: utf-8 -*-
"""Run:  python -m unittest discover -s tests -v   (from the project folder)"""
import hashlib
import shutil
import sys
import tempfile
import types
import unittest
import warnings
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import schedule_config                                                      # noqa: E402
import sync_engine as se                                                    # noqa: E402
from schedule_config import CALENDARS, FACILITIES, HOLIDAYS                 # noqa: E402
from schedule_logic import compute_overtime, ot_summary, shift_span        # noqa: E402

TEMPLATE = ROOT / "templates" / "GES Electrical Show Schedule TEMPLATE.xlsx"
warnings.simplefilter("ignore")

# Same content as the admin workbook on SharePoint (test mailboxes)
ADMIN = {
    "Calendars": (["CALENDAR", "SHAREPOINT FOLDER", "MAILBOX", "TIME ZONE", "COLOR BY", "OT REGION"], [
        ["CHI", "Chicago", "test@x.com", "Central Standard Time", "FUNCTION", ""],
        ["LV", "Las Vegas", "test@x.com", "Pacific Standard Time", "FUNCTION", ""],
        ["ORL LOEWS", "Orlando - Lowes", "loews@x.com", "Eastern Standard Time", "FACILITY", "ORL"],
        ["ORL MARRIOTT", "Orlando Marriott", "test@x.com", "Eastern Standard Time", "FUNCTION", "ORL"]]),
    "Facilities": (["FACILITY CODE", "FACILITY NAME", "CITY", "STATE", "CALENDAR", "OUTLOOK COLOR", "EXCEL COLOR"], [
        ["HARROC", "Hard Rock", "Orlando", "FL", "ORL LOEWS", "red", "FF7C80"],
        ["HELIOS", "Helios", "Orlando", "FL", "ORL LOEWS", "purple", "CC99FF"],
        ["PORBAY", "Portofino", "Orlando", "FL", "ORL LOEWS", "yellow", "FFFF66"],
        ["ROYPAC", "Royal Pacific", "Orlando", "FL", "ORL LOEWS", "orange", "FFB366"],
        ["LSAPP", "Sapphire Falls", "Orlando", "FL", "ORL LOEWS", "blue", "99CCFF"],
        ["MARWCR", "Marriott", "Orlando", "FL", "ORL MARRIOTT", "", ""],
        ["HILLV", "Westgate Las Vegas Resort & Casino", "Las Vegas", "NV", "LV", "", ""],
        ["SHECHI", "Sheraton Grand Chicago", "Chicago", "IL", "CHI", "", ""]]),
    "Function Colors": (["FUNCTION", "OUTLOOK COLOR"], [["SET", "green"], ["STRIKE", "red"]]),
    "OT Rules": (["OT REGION", "DAILY HOURS", "SATURDAY", "SUNDAY", "HOLIDAYS"], [["ORL", "8", "Yes", "Yes", "Yes"]]),
    "Holidays": (["OT REGION", "DATE", "HOLIDAY"], [["ORL", d, ""] for d in
                 ["2027-01-01", "2027-01-18", "2027-02-15", "2027-05-31", "2027-07-05", "2027-11-25", "2027-12-24"]]),
    "Alerts": (["ADMIN EMAIL", "SEND FROM"], [["admin1@x.com", "test@x.com"], ["admin2@x.com", ""]]),
}


def _tables(admin=ADMIN):
    return {name: pd.DataFrame(rows, columns=cols, dtype=str) for name, (cols, rows) in admin.items()}


def _install(admin=ADMIN):
    """Load test settings into schedule_config's dicts, the way apply() does for the real workbook."""
    new = schedule_config.load(_tables(admin))
    for target, value in zip((schedule_config.CALENDARS, schedule_config.FACILITIES, schedule_config.FUNCTION_COLORS,
                              schedule_config.OT_RULES, schedule_config.HOLIDAYS), new):
        target.clear()
        target.update(value)
    schedule_config.CONFIG_WARNINGS[:] = new[5]
    schedule_config.ALERTS.clear()
    schedule_config.ALERTS.update(new[6])


_install()

FUTURE = (se.today() + pd.Timedelta(days=30)).strftime("%Y-%m-%d")
PAST   = (se.today() - pd.Timedelta(days=30)).strftime("%Y-%m-%d")


def _row(date, time, crew, extra=0, facility="HARROC", eid=None, calendar="ORL LOEWS"):
    return {"EVENT_ID": eid or f"T-{date}-{time}", "DATE": pd.Timestamp(date), "SHOW": "S", "FUNCTION": "SET",
            "TIME": time, "CREW_LIST": crew, "EXTRA_CREW": extra, "FACILITY": facility, "CALENDAR": calendar}


def _shift(eid, date=FUTURE, calendar="LV", function="SET", facility=""):
    return {"EVENT_ID": eid, "DATE": pd.Timestamp(date), "END_DATE": pd.NaT, "SHOW": "S", "FUNCTION": function,
            "LOCATION": "", "TIME": "08:00 - 12:00", "FOREMAN": "TBD", "NOTES": "", "LINKS": [],
            "FACILITY": facility, "CALENDAR": calendar, "TIME_ZONE": "Pacific Standard Time"}


class AdminSettings(unittest.TestCase):
    def test_loads_all_sheets(self):
        cal, fac, fn, ot, hol, warn, alerts = schedule_config.load(_tables())
        self.assertEqual(list(cal), ["CHI", "LV", "ORL LOEWS", "ORL MARRIOTT"])
        self.assertEqual(cal["ORL LOEWS"], {"key": "ORL LOEWS", "folder": "Orlando - Lowes", "mailbox": "loews@x.com",
                                            "time_zone": "Eastern Standard Time", "color_by": "FACILITY",
                                            "ot_region": "ORL", "alert_emails": []})
        self.assertEqual(fac["HARROC"]["outlook_color"], "preset0")
        self.assertEqual(fac["HARROC"]["excel_color"], "FF7C80")
        self.assertIsNone(fac["MARWCR"]["outlook_color"])
        self.assertEqual(fn, {"SET": "preset4", "STRIKE": "preset0"})
        self.assertEqual(ot["ORL"], {"daily_hours": 8, "saturday": True, "sunday": True, "holidays": True})
        self.assertEqual(hol["ORL"][0], "2027-01-01")
        self.assertEqual(alerts, {"to": ["admin1@x.com", "admin2@x.com"], "sender": "test@x.com"})
        self.assertEqual(warn, [])

    def test_all_25_outlook_colors(self):
        tables = {k: (cols, [list(r) for r in rows]) for k, (cols, rows) in ADMIN.items()}
        tables["Function Colors"][1].extend([["PREP", "Dark Blue"], ["STANDBY", "dark-cranberry"], ["REPAIR", "steel"],
                                         ["ON-CALL", "black"], ["BOOTH CHECK", "DarkGrey"]])
        _, _, fn, _, _, warn, _ = schedule_config.load(_tables(tables))
        self.assertEqual([fn[k] for k in ("PREP", "STANDBY", "REPAIR", "ON-CALL", "BOOTH CHECK")],
                         ["preset22", "preset24", "preset10", "preset14", "preset13"])
        self.assertEqual(warn, [])
        self.assertEqual(sorted(schedule_config.COLORS[n] for n in schedule_config.COLOR_NAMES),
                         sorted(f"preset{i}" for i in range(25)))

    def test_bad_rows_skipped_with_warnings(self):
        bad = {k: (cols, [list(r) for r in rows]) for k, (cols, rows) in ADMIN.items()}
        bad["Calendars"][1].append(["NOPE", "", "", "", "", ""])                   # no folder / time zone
        bad["Calendars"][1].append(["X", "X", "", "Eastern Standard Time", "SHOW", ""])  # bad COLOR BY
        bad["Facilities"][1].append(["BAD", "Bad", "", "Florida", "ORL LOEWS", "", ""])  # state not 2 letters
        bad["Facilities"][1].append(["BAD2", "Bad", "", "FL", "ORL LOEWS", "pink", ""])  # unknown color
        bad["Function Colors"][1].append(["PREP", "sparkly"])
        bad["OT Rules"][1].append(["LV", "eight", "Yes", "No", "No"])
        bad["Holidays"][1].append(["ORL", "Jan 1st", ""])
        bad["Alerts"][1].append(["not an email", ""])
        cal, fac, fn, ot, hol, warn, alerts = schedule_config.load(_tables(bad))
        self.assertNotIn("NOPE", cal)
        self.assertNotIn("X", cal)
        self.assertNotIn("BAD", fac)
        self.assertNotIn("PREP", fn)
        self.assertNotIn("LV", ot)
        self.assertEqual(len(alerts["to"]), 2)
        self.assertEqual(len(warn), 8)
        self.assertTrue(any("Facilities' row 10" in w and "2 letters" in w for w in warn))

    def test_missing_sheet_and_checks(self):
        t = _tables()
        del t["Holidays"]
        t["Calendars"].loc[0, "MAILBOX"] = ""
        t["Calendars"].loc[1, "OT REGION"] = "LV"
        t["Facilities"].loc[0, "CALENDAR"] = "GAYLORD"
        warn = schedule_config.load(t)[5]
        self.assertTrue(any("no 'Holidays' sheet" in w for w in warn))
        self.assertTrue(any("CHI has no MAILBOX" in w for w in warn))
        self.assertTrue(any("OT region LV" in w for w in warn))
        self.assertTrue(any("calendar GAYLORD" in w for w in warn))
        t = _tables()
        t["Alerts"].loc[:, "SEND FROM"] = ""
        self.assertTrue(any("not emailed" in w for w in schedule_config.load(t)[5]))

    def test_unreadable_workbook_keeps_last_settings(self):
        schedule_config.apply(str(ROOT / "no such file.xlsx"))
        try:
            self.assertEqual(len(CALENDARS), 4)
            self.assertIn("Could not read the admin workbook", schedule_config.CONFIG_WARNINGS[0])
        finally:
            _install()

    def test_colors_by_function_or_facility(self):
        cat = schedule_config.event_category
        self.assertEqual(cat("LV", "SET", "HARROC"), "SET")          # LV / CHI: by FUNCTION
        self.assertEqual(cat("CHI", "PREP", ""), None)
        self.assertEqual(cat("ORL LOEWS", "SET", "HARROC"), "Hard Rock")  # Orlando: by FACILITY
        self.assertEqual(cat("ORL LOEWS", "STRIKE", "LSAPP"), "Sapphire Falls")
        self.assertEqual(cat("ORL LOEWS", "SET", ""), None)
        self.assertEqual(cat("ORL MARRIOTT", "SET", "MARWCR"), "SET")  # one facility: SET / STRIKE (FR-021)
        self.assertEqual(schedule_config.outlook_categories("ORL LOEWS")["Helios"], "preset8")
        self.assertEqual(schedule_config.outlook_categories("LV"), {"SET": "preset4", "STRIKE": "preset0"})


class Routing(unittest.TestCase):
    def test_folder_decides_calendar(self):
        df = pd.DataFrame([_shift("A", calendar="ORL LOEWS", facility="HARROC"),
                           _shift("B", calendar="ORL LOEWS", facility=""),        # blank facility: still pushed
                           _shift("C", calendar="ORL LOEWS", facility="XYZ"),     # unknown facility: still pushed
                           _shift("D", calendar="ORL LOEWS", facility="MARWCR"),  # other calendar's facility
                           _shift("E", calendar="CHI")])
        mbx, err = se.route_rows(df)
        self.assertEqual(list(mbx), ["loews@x.com"] * 4 + ["test@x.com"])
        self.assertEqual(list(err), [""] * 5)
        notes = se.facility_warnings(df)
        self.assertEqual(notes[0], "")
        self.assertEqual(notes[1], "")
        self.assertIn("not on the admin Facilities sheet", notes[2])
        self.assertIn("belongs to the ORL MARRIOTT calendar", notes[3])

    def test_no_mailbox_unknown_calendar_and_duplicates_held_back(self):
        CALENDARS["CHI"]["mailbox"] = None
        try:
            df = pd.DataFrame([_shift("A", calendar="CHI"), _shift("B", calendar="GONE"), _shift("LV-1")])
            mbx, err = se.route_rows(df, {"LV-1"})
        finally:
            _install()
        self.assertEqual(list(mbx), [None, None, None])
        self.assertIn("no MAILBOX", err[0])
        self.assertIn("not on the admin Calendars sheet", err[1])
        self.assertIn("same DATE, TIME, SHOW, FUNCTION, FACILITY and LOCATION", err[2])

    def test_duplicate_ids_only_within_a_file(self):
        a = pd.DataFrame([_shift("LV-1"), _shift("LV-2"), _shift("LV-2")])
        b = pd.DataFrame([_shift("LV-1"), _shift("CHI-1")])
        self.assertEqual(se.duplicate_ids([a, b]), {"LV-2"})
        self.assertEqual(se.duplicate_ids([]), set())


class Parser(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.path = self.tmp / "t.xlsx"
        shutil.copy(TEMPLATE, self.path)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)  # pandas may still hold the file open on Windows

    def test_blank_file_has_no_shifts(self):
        wb = load_workbook(self.path)
        ws = wb["By Day"]
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.value = None
        wb.save(self.path)
        df = se.parse_lv_byDay(str(self.path), "By Day", "LV")     # no error
        self.assertTrue(df.empty)
        self.assertEqual(int((df["DATE"] >= se.today()).sum()), 0)

    def test_rows_keys_links_and_table_headers(self):
        # The template is an Excel table: crew headers are text ('1'), DAY is a formula, there is no ID column
        wb = load_workbook(self.path)
        ws = wb["By Day"]
        self.assertEqual(ws["A1"].value, "DAY")
        ws["F2"], ws["F3"] = "HARROC", "helios"
        ws["H2"] = "Line one\nLine two"
        ws["J3"] = "Floor plan\nhttps://x.sharepoint.com/sites/s/Shared%20Documents/Plan%20B.pdf"
        wb.save(self.path)
        df = se.parse_lv_byDay(str(self.path), "By Day", "ORL LOEWS")
        self.assertEqual(df.loc[0, "EVENT_ID"], "2026-01-12 | 08:00 - 16:45 | NSRMCA | SET | HARROC | BALLROOMS A-G")
        self.assertEqual(list(df["FACILITY"][:3]), ["HARROC", "HELIOS", ""])
        self.assertTrue((df["CALENDAR"] == "ORL LOEWS").all())
        self.assertTrue((df["TIME_ZONE"] == "Eastern Standard Time").all())   # from the calendar
        self.assertEqual(df.loc[2, "EXTRA_CREW"], 2)                          # row 4 has '+2' under header '2'
        self.assertEqual(df.loc[0, "NOTES"], "Line one\nLine two")
        self.assertTrue(df.loc[0, "LINKS"][0][1].startswith("https://"))      # URL behind the cell, by row
        # row 3 has a hyperlink behind the cell (labelled by the first line) plus a second URL on its own line
        (label1, url1), second = df.loc[1, "LINKS"]
        self.assertEqual(label1, "Floor plan")
        self.assertTrue(url1.startswith("https://viadcorp.sharepoint.com/"))
        self.assertEqual(second, ("Plan B.pdf", "https://x.sharepoint.com/sites/s/Shared%20Documents/Plan%20B.pdf"))

    def test_sorting_keeps_keys(self):
        before = se.parse_lv_byDay(str(self.path), "By Day", "LV")
        wb = load_workbook(self.path)
        ws = wb["By Day"]
        rows = [[c.value for c in r] for r in ws.iter_rows(min_row=2, max_row=len(before) + 1)]
        for i, vals in enumerate(reversed(rows), start=2):   # sort descending
            for j, v in enumerate(vals, start=1):
                if j > 1:                                     # DAY is a formula
                    ws.cell(i, j).value = v
        wb.save(self.path)
        after = se.parse_lv_byDay(str(self.path), "By Day", "LV")
        self.assertEqual(sorted(before["EVENT_ID"]), sorted(after["EVENT_ID"]))

    def test_identical_rows_load_once(self):
        before = se.parse_lv_byDay(str(self.path), "By Day", "LV")
        wb = load_workbook(self.path)
        ws = wb["By Day"]
        n, crew1 = len(before) + 2, [c.value for c in ws[1]].index("1") + 1
        for r in (n, n + 1, n + 2):                           # three copies of row 2's values (DAY is a formula)
            for j in range(2, ws.max_column + 1):
                ws.cell(r, j).value = ws.cell(2, j).value
        ws.cell(n + 2, crew1).value = "Someone Else"           # third copy has a different crew
        wb.save(self.path)
        after = se.parse_lv_byDay(str(self.path), "By Day", "LV")
        self.assertEqual(len(after), len(before) + 2)          # second exact copy dropped, crew-changed copy kept
        self.assertIn(before.loc[0, "EVENT_ID"], se.duplicate_ids([after]))


class ShiftKeysAndLinks(unittest.TestCase):
    def test_key_ignores_spacing_and_case(self):
        k = se.shift_key(pd.Timestamp("2027-01-05"), "8:00-16:30", " Show  A ", "set", "harroc", "hall c")
        self.assertEqual(k, "2027-01-05 | 08:00 - 16:30 | SHOW A | SET | HARROC | HALL C")
        self.assertEqual(k, se.shift_key(pd.Timestamp("2027-01-05"), "08:00 - 16:30", "SHOW A", "SET", "HARROC", "Hall C"))

    def test_links(self):
        u1, u2 = "https://a.com/x/My%20File.xlsx?d=1", "https://b.com/y/"
        self.assertEqual(se._links(f"{u1}\n{u2}", ""), [("My File.xlsx", u1), ("y", u2)])
        self.assertEqual(se._links("Plan", u1), [("Plan", u1)])                 # hyperlink cell
        self.assertEqual(se._links(f"Plan\n{u2}", u1), [("Plan", u1), ("y", u2)])
        self.assertEqual(se._links("", u1), [("My File.xlsx", u1)])
        self.assertEqual(se._links("see Erin", ""), [("see Erin", "")])
        self.assertEqual(se._links("", ""), [])


class Template(unittest.TestCase):
    def test_table_dropdowns_row_colors_no_id(self):
        wb = load_workbook(TEMPLATE)
        ws = wb["By Day"]
        hdr = [c.value for c in ws[1]]
        self.assertNotIn("ID", hdr)
        self.assertEqual(hdr[5], "FACILITY")
        self.assertEqual(list(ws.tables), ["Shifts"])
        self.assertIn("[DATE]", ws.tables["Shifts"].tableColumns[0].calculatedColumnFormula.attr_text)
        rules = {r.formula[0]: r.dxf.fill.end_color.rgb[-6:]
                 for rs in ws.conditional_formatting._cf_rules.values() for r in rs}
        expected = {f'$F2="{c}"': f["excel_color"] for c, f in FACILITIES.items() if f["excel_color"]}
        self.assertEqual(rules, expected)
        self.assertIsNone(wb["Lists"]["P1"].value)
        text = " ".join(str(c.value or "") for c in wb["Instructions"]["A"])
        self.assertIn("A shift is identified by DATE + TIME + SHOW + FUNCTION + FACILITY + LOCATION", text)
        self.assertIn("one per line", text)
        self.assertIn("The folder decides the Outlook calendar", text)
        self.assertNotIn("ID PREFIX", text)


class Sync(unittest.TestCase):
    """sync_rows / remove_deleted_shifts with Graph replaced by fakes."""

    def setUp(self):
        self.cal, self.calls, self.deleted = {}, [], []
        self.orig = {n: getattr(se, n) for n in ("build_calendar_map", "create_graph_event", "patch_graph_event",
                                                 "delete_graph_event")}
        se.build_calendar_map = lambda t, m, s, e: {k: dict(v) for k, v in self.cal.get(m, {}).items()}
        se.create_graph_event = lambda t, m, p: (self.calls.append(("create", m, p)),
                                                 types.SimpleNamespace(status_code=201))[1]
        se.patch_graph_event = lambda t, m, g, p: (self.calls.append(("patch", m, p)),
                                                   types.SimpleNamespace(status_code=200))[1]
        se.delete_graph_event = lambda t, m, g: (self.deleted.append((m, g)), types.SimpleNamespace(status_code=204))[1]

    def tearDown(self):
        for n, f in self.orig.items():
            setattr(se, n, f)

    def test_past_rows_are_not_pushed(self):
        df = pd.DataFrame([_shift("LV-1", PAST), _shift("LV-2"), _shift("LV-3", se.today().strftime("%Y-%m-%d"))])
        stats, results, bad = se.sync_rows("t", df)
        self.assertEqual((stats["created"], stats["past"]), (2, 1))
        self.assertEqual([r["Shift"] for r in results], ["LV-2", "LV-3"])

    def test_update_skip_and_duplicates(self):
        df = pd.DataFrame([_shift("LV-1"), _shift("LV-2"), _shift("LV-3")])
        self.cal = {"test@x.com": {"LV-1": {"graph_id": "g1", "hash": se._field_hash(df.iloc[0])},
                                   "LV-2": {"graph_id": "g2", "hash": "old"}}}
        stats, _, bad = se.sync_rows("t", df, {"LV-3"})
        self.assertEqual((stats["skipped"], stats["updated"], stats["created"]), (1, 1, 0))
        self.assertEqual([k for k, _ in bad], ["LV-3"])

    def test_payload_colors_and_time_zone(self):
        df = pd.DataFrame([_shift("ORL-1", calendar="ORL LOEWS", facility="HARROC"),
                           _shift("LV-1", function="STRIKE"), _shift("LV-2", function="PREP")])
        se.sync_rows("t", df)
        payloads = {p["subject"] + m: p for _, m, p in self.calls}
        cats = [p["categories"] for _, _, p in self.calls]
        self.assertIn(["Hard Rock"], cats)
        self.assertIn(["STRIKE"], cats)
        self.assertIn([], cats)
        self.assertTrue(all(p["start"]["timeZone"] == "Pacific Standard Time" for p in payloads.values()))

    def test_subject_notes_and_hidden_tracking(self):
        r = {**_shift("K1", calendar="ORL LOEWS", facility="HARROC"), "SHOW": "Show A", "FOREMAN": "Bob",
             "NOTES": "Line 1\nLine 2", "LINKS": [("Plan", "https://x.com/p?a=1&b=2"), ("call Erin", "")]}
        se.sync_rows("t", pd.DataFrame([r, _shift("K2", function="STRIKE")]))
        (_, _, p1), (_, _, p2) = sorted(self.calls, key=lambda c: c[1])   # loews@ first
        self.assertEqual(p1["subject"], "HARROC - Show A - SET")
        self.assertEqual(p2["subject"], "S - STRIKE")                    # no facility
        body = p1["body"]["content"]
        self.assertEqual(body, 'Foreman: Bob<br>Line 1<br>Line 2<br>SharePoint: <a href="https://x.com/p?a=1&amp;b=2">Plan'
                               '</a><br>SharePoint: call Erin')
        self.assertNotIn("K1", body)                                     # nothing of the key in the notes
        props = {x["id"]: x["value"] for x in p1["singleValueExtendedProperties"]}
        self.assertEqual(props[se.KEY_PROP], "K1")
        self.assertEqual(props[se.HASH_PROP], se._field_hash(pd.Series(r)))

    def test_crew_total_and_names_in_notes(self):
        row = {**_shift("K1"), "FOREMAN": "Bob", "CREW_LIST": ["Bob", "Jane Doe", "Mike Lee"], "EXTRA_CREW": 2,
               "NOTES": "Bring lifts"}
        self.assertEqual(se._event_notes(row), "Foreman: Bob\nCrew (5 total): Jane Doe, Mike Lee, +2\nBring lifts")
        no_foreman = {**_shift("K2"), "CREW_LIST": ["Jane Doe"], "EXTRA_CREW": 0}
        self.assertEqual(se._event_notes(no_foreman), "Foreman: TBD\nCrew (1 total): Jane Doe")
        foreman_only = {**_shift("K3"), "FOREMAN": "Bob", "CREW_LIST": ["Bob"], "EXTRA_CREW": 0}
        self.assertEqual(se._event_notes(foreman_only), "Foreman: Bob")
        changed = {**row, "CREW_LIST": ["Bob", "Jane Doe"]}
        self.assertNotEqual(se._field_hash(pd.Series(row)), se._field_hash(pd.Series(changed)))  # crew edit updates

    def test_tracking_from_properties_or_legacy_body(self):
        new = {"singleValueExtendedProperties": [{"id": se.KEY_PROP.replace("GES_KEY", "ges_key"), "value": "K"},
                                                 {"id": se.HASH_PROP, "value": "h"}]}
        self.assertEqual(se._tracking(new), ("K", "h"))
        self.assertEqual(se._tracking({"body": {"content": "GES_ID:LV-0001|GES_HASH:abc\nnotes"}}), ("legacy:LV-0001", ""))
        self.assertEqual(se._tracking({"body": {"content": "typed by hand"}}), ("", ""))

    def test_old_events_are_replaced(self):
        self.cal = {"test@x.com": {"legacy:LV-0001": {"graph_id": "g1", "hash": ""}}}
        stats, _, _ = se.sync_rows("t", pd.DataFrame([_shift("K1")]))
        self.assertEqual(stats["created"], 1)
        se._delete_removed("t", {"K1": "test@x.com"}, {"test@x.com"})
        self.assertEqual(self.deleted, [("test@x.com", "g1")])

    def files(self):
        return {"Las Vegas/a.xlsx": pd.DataFrame([_shift("LV-1"), _shift("LV-OLD", PAST)]),
                "Chicago/c.xlsx": pd.DataFrame([_shift("CHI-1", calendar="CHI")]),
                "Orlando - Lowes/o.xlsx": pd.DataFrame([_shift("ORL-1", calendar="ORL LOEWS")]),
                "Orlando Marriott/m.xlsx": pd.DataFrame([_shift("ORLM-1", calendar="ORL MARRIOTT")])}

    def test_removed_and_moved_to_past_are_deleted(self):
        self.cal = {"test@x.com": {"LV-1": {"graph_id": "g1"}, "LV-GONE": {"graph_id": "g2"},
                                   "LV-OLD": {"graph_id": "g3"}},   # row now dated in the past
                    "loews@x.com": {"ORL-1": {"graph_id": "g4"}}}
        removed, problem = se.remove_deleted_shifts("t", self.files(), {})
        self.assertEqual(problem, "")
        self.assertEqual(sorted(self.deleted), [("test@x.com", "g2"), ("test@x.com", "g3")])

    def test_no_deletes_when_a_file_cannot_be_read(self):
        self.cal = {"test@x.com": {"LV-GONE": {"graph_id": "g2"}}}
        removed, problem = se.remove_deleted_shifts("t", self.files(), {"Chicago/c.xlsx": "bad"})
        self.assertEqual((removed, self.deleted), ([], []))
        self.assertIn("could not read: Chicago/c.xlsx", problem)

    def test_blank_files_delete_old_events(self):
        blank = pd.DataFrame(columns=[*se._SHIFT_COLS]).astype({"DATE": "datetime64[ns]"})
        files = {p: blank for p in self.files()}           # starting from scratch: every file is blank
        self.cal = {"test@x.com": {"LV-1": {"graph_id": "g1"}}, "loews@x.com": {"ORL-1": {"graph_id": "g4"}}}
        removed, problem = se.remove_deleted_shifts("t", files, {})
        self.assertEqual(problem, "")
        self.assertEqual(sorted(self.deleted), [("loews@x.com", "g4"), ("test@x.com", "g1")])

    def test_calendar_without_files_protects_its_mailbox(self):
        files = self.files()
        del files["Chicago/c.xlsx"]   # Chicago folder empty: test@x.com (shared with LV) is not cleaned
        self.cal = {"test@x.com": {"LV-GONE": {"graph_id": "g2"}}, "loews@x.com": {"ORL-GONE": {"graph_id": "g5"}}}
        se.remove_deleted_shifts("t", files, {})
        self.assertEqual(self.deleted, [("loews@x.com", "g5")])

    def test_same_mailbox_under_two_addresses(self):
        ev = {"LV-1": {"graph_id": "g1"}, "LV-2": {"graph_id": "g2"}}
        self.cal = {"a@x.com": ev, "b@x.com": ev}
        se._delete_removed("t", {"LV-1": "b@x.com"}, {"a@x.com", "b@x.com"})
        self.assertEqual(self.deleted, [("a@x.com", "g2")])   # LV-1 kept; LV-2 deleted once, not twice

    def test_missing_permission_reports_but_does_not_raise(self):
        orig = se.requests
        se.requests = types.SimpleNamespace(get=lambda *a, **k: types.SimpleNamespace(status_code=403))
        try:
            err = se.ensure_outlook_categories("t", "loews@x.com")
        finally:
            se.requests = orig
        self.assertIn("MailboxSettings.ReadWrite", err)
        self.assertIn("Hard Rock (red)", err)

    def test_temporary_outlook_error_is_retried_and_not_reported(self):
        orig, orig_sleep, calls = se.requests, se.time.sleep, []
        se.requests = types.SimpleNamespace(get=lambda *a, **k: calls.append(1) or types.SimpleNamespace(status_code=503))
        se.time.sleep = lambda s: None
        try:
            err = se.ensure_outlook_categories("t", "loews@x.com")
        finally:
            se.requests, se.time.sleep = orig, orig_sleep
        self.assertEqual((err, len(calls)), ("", 3))

    def test_temporary_sharepoint_error_is_retried(self):
        orig, orig_sleep, calls = se.requests, se.time.sleep, []
        resp = types.SimpleNamespace(status_code=503, raise_for_status=lambda: None, content=b"x")
        se.requests = types.SimpleNamespace(get=lambda *a, **k: calls.append(1) or resp)
        se.time.sleep = lambda s: None
        try:
            se.download_sharepoint_file("t", "d", "i")
        finally:
            se.requests, se.time.sleep = orig, orig_sleep
        self.assertEqual(len(calls), 3)

    def test_sharepoint_timeout_is_retried(self):
        import requests
        orig, orig_sleep, calls = se.requests, se.time.sleep, []
        ok = types.SimpleNamespace(status_code=200, raise_for_status=lambda: None, content=b"x")
        def get(*a, **k):
            calls.append(1)
            if len(calls) < 3:
                raise requests.ReadTimeout("Read timed out. (read timeout=30)")
            return ok
        se.requests = types.SimpleNamespace(get=get, Timeout=requests.Timeout, ConnectionError=requests.ConnectionError)
        se.time.sleep = lambda s: None
        try:
            self.assertEqual(se.download_sharepoint_file("t", "d", "i"), b"x")
        finally:
            se.requests, se.time.sleep = orig, orig_sleep
        self.assertEqual(len(calls), 3)


class OutlookView(unittest.TestCase):
    PAGE1 = {"value": [
        {"subject": "Show A - SET", "isAllDay": False, "categories": ["SET"],
         "start": {"dateTime": "2027-01-05T07:00:00.0000000"}, "end": {"dateTime": "2027-01-05T15:00:00.0000000"},
         "location": {"displayName": "Hall C"}, "lastModifiedDateTime": "2027-01-02T18:30:00.1234567Z",
         "body": {"content": "GES_ID:LV-0001|GES_HASH:abc\r\nForeman: Bob. Bring lifts"}}],
        "@odata.nextLink": "next"}
    PAGE2 = {"value": [
        {"subject": "Show B - STRIKE", "isAllDay": True, "categories": [],
         "start": {"dateTime": "2027-01-05T00:00:00.0000000"}, "end": {"dateTime": "2027-01-07T00:00:00.0000000"},
         "body": {"content": "typed in Outlook"}}]}

    def read(self, pages):
        calls, orig = [], se.requests
        def get(url, headers=None, params=None, timeout=None):
            calls.append((url, headers, params))
            p = pages.pop(0)
            return types.SimpleNamespace(status_code=p.get("status", 200), json=lambda: p)
        se.requests = types.SimpleNamespace(get=get)
        try:
            out = se.read_calendar_events("t", "lv@x.com", pd.Timestamp("2027-01-01"), pd.Timestamp("2027-01-31"),
                                          "Pacific Standard Time")
        finally:
            se.requests = orig
        return out, calls

    def test_reads_all_pages_in_the_calendar_time_zone(self):
        (events, err), calls = self.read([dict(self.PAGE1), dict(self.PAGE2)])
        self.assertEqual(err, "")
        self.assertEqual(len(calls), 2)
        self.assertIn('outlook.timezone="Pacific Standard Time"', calls[0][1]["Prefer"])
        self.assertIsNone(calls[1][2])  # the next page link already has the query
        a, b = events
        self.assertEqual((a["EVENT_ID"], a["NOTES"], a["LOCATION"]),
                         ("legacy:LV-0001", "Foreman: Bob. Bring lifts", "Hall C"))
        self.assertEqual(a["START"], pd.Timestamp("2027-01-05 07:00"))
        self.assertEqual(str(a["MODIFIED"].tz), "UTC")
        self.assertEqual((b["EVENT_ID"], b["NOTES"], b["MODIFIED"]), ("", "typed in Outlook", None))

    def test_calendar_map_finds_evening_shift_on_last_day(self):
        # ORLM-0004: Jan 19 at 8 PM Eastern starts at 01:00 UTC on Jan 20
        calls, orig = [], se.requests
        def get(url, headers=None, params=None, timeout=None):
            calls.append(params)
            return types.SimpleNamespace(status_code=200, json=lambda: {"value": []})
        se.requests = types.SimpleNamespace(get=get)
        try:
            se.build_calendar_map("t", "orl@x.com", pd.Timestamp("2027-01-05"), pd.Timestamp("2027-01-19"))
        finally:
            se.requests = orig
        self.assertGreater(calls[0]["endDateTime"], "2027-01-20T01:00:00Z")

    def test_calendar_map_raises_when_outlook_cannot_be_read(self):
        orig = se.requests
        se.requests = types.SimpleNamespace(get=lambda *a, **k: types.SimpleNamespace(status_code=500))
        try:
            with self.assertRaises(RuntimeError):
                se.build_calendar_map("t", "orl@x.com", pd.Timestamp("2027-01-05"), pd.Timestamp("2027-01-19"))
        finally:
            se.requests = orig

    def test_error_is_reported(self):
        (events, err), _ = self.read([{"status": 403}])
        self.assertEqual(events, [])
        self.assertIn("403", err)

    def test_events_on_day(self):
        (events, _), _ = self.read([dict(self.PAGE1), dict(self.PAGE2)])
        day5 = se.events_on_day(events, "2027-01-05")
        self.assertEqual([e["SUBJECT"] for e in day5], ["Show B - STRIKE", "Show A - SET"])  # all-day first
        self.assertEqual([e["SUBJECT"] for e in se.events_on_day(events, "2027-01-06")], ["Show B - STRIKE"])
        self.assertEqual(se.events_on_day(events, "2027-01-07"), [])  # all-day end is exclusive


class SharePointLocation(unittest.TestCase):
    def test_library_and_paths(self):
        orig = (se.requests, se.SP_FOLDER)
        def get(url, headers=None, timeout=None):
            body = ({"value": [{"name": "Documents", "id": "d0"}, {"name": se.SP_LIBRARY, "id": "d1"}]}
                    if url.endswith("/drives") else {"id": "site"})
            return types.SimpleNamespace(raise_for_status=lambda: None, json=lambda: body)
        se.requests = types.SimpleNamespace(get=get)
        try:
            self.assertEqual(se._drive_id("t"), "d1")              # the named library, not the default one
            se.SP_FOLDER = ""
            self.assertEqual(se._sp_path("Chicago"), "Chicago")
            se.SP_FOLDER = "Top/Sub"
            self.assertEqual(se._sp_path("Chicago", "a.xlsx"), "Top/Sub/Chicago/a.xlsx")
        finally:
            se.requests, se.SP_FOLDER = orig


class AdminAlerts(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.orig = (se.ALERTS_SENT_FILE, se.ALERTS_SEEN_FILE, se.requests)
        se.ALERTS_SENT_FILE, se.ALERTS_SEEN_FILE = self.tmp / "sent.json", self.tmp / "seen.json"
        self.sent, self.status = [], 202

        def post(url, headers=None, json=None, timeout=None):
            self.sent.append((url, json))
            return types.SimpleNamespace(status_code=self.status)
        se.requests = types.SimpleNamespace(post=post)

    def tearDown(self):
        se.ALERTS_SENT_FILE, se.ALERTS_SEEN_FILE, se.requests = self.orig
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_only_new_problems_are_emailed(self):
        se.alert_admins("t", ["a", "b"])                                # first seen: wait for the next sync
        self.assertIn("Emailed 2", se.alert_admins("t", ["a", "b"]))
        url, body = self.sent[0]
        self.assertIn("/users/test@x.com/sendMail", url)
        self.assertEqual([r["emailAddress"]["address"] for r in body["message"]["toRecipients"]],
                         ["admin1@x.com", "admin2@x.com"])
        self.assertEqual(se.alert_admins("t", ["a", "b"]), "")         # same problems: no email
        self.assertEqual(se.alert_admins("t", ["b", "c"]), "")         # c is new: wait for the next sync
        self.assertIn("Emailed 1", se.alert_admins("t", ["b", "c"]))   # only c is new
        html = self.sent[-1][1]["message"]["body"]["content"]
        self.assertIn("<li>c</li>", html)
        self.assertNotIn("<li>b</li>", html)
        se.alert_admins("t", [])                                        # all fixed
        se.alert_admins("t", ["a"])
        self.assertIn("Emailed 1", se.alert_admins("t", ["a"]))         # a came back: emailed again

    def test_problem_gone_by_next_sync_is_not_emailed(self):
        self.assertEqual(se.alert_admins("t", ["blip"]), "")
        self.assertEqual(se.alert_admins("t", []), "")                 # cleared by itself
        self.assertEqual(se.alert_admins("t", ["blip"]), "")           # back again: counts as new
        self.assertEqual(self.sent, [])

    def test_calendar_alert_emails(self):
        t = {k: (list(cols), [list(r) for r in rows]) for k, (cols, rows) in ADMIN.items()}
        t["Calendars"][0].append("ALERT EMAILS")
        for r, emails in zip(t["Calendars"][1], ["chi1@x.com, chi2@x.com", "lv@x.com;oops", "", ""]):
            r.append(emails)
        t["Calendars"][1][2][2] = "loews@x.com"
        cal, warn = (lambda r: (r[0], r[5]))(schedule_config.load(_tables(t)))
        self.assertEqual((cal["CHI"]["alert_emails"], cal["LV"]["alert_emails"]), (["chi1@x.com", "chi2@x.com"], ["lv@x.com"]))
        self.assertTrue(any("'oops'" in w for w in warn))              # bad address skipped, calendar still loads
        _install(t)
        try:
            problems = ["Chicago/a.xlsx: K1 - not pushed: x", "Chicago: folder for calendar CHI could not be read (404)",
                        "Las Vegas/b.xlsx: could not be read - x", "Orlando - Lowes/c.xlsx: K2 - Failed: x",
                        "Admin workbook: something"]
            se.alert_admins("t", problems)
            self.assertIn("Emailed 5", se.alert_admins("t", problems))
            got = {tuple(r["emailAddress"]["address"] for r in body["message"]["toRecipients"]):
                   body["message"]["body"]["content"].count("<li>") for _, body in self.sent}
            self.assertEqual(got, {("chi1@x.com", "chi2@x.com"): 2, ("lv@x.com",): 1,
                                   ("admin1@x.com", "admin2@x.com"): 2})   # Loews has none: goes to the admins
        finally:
            _install()

    def test_failed_email_is_retried(self):
        self.status = 403
        se.alert_admins("t", ["a"])
        self.assertIn("Mail.Send", se.alert_admins("t", ["a"]))
        self.status = 202
        self.assertIn("Emailed 1", se.alert_admins("t", ["a"]))


class SweepDeletes(unittest.TestCase):
    """run_sweep checks for deleted shifts only when a file changed, or until the check last succeeded."""

    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        names = ("SWEEP_STATE_FILE", "SWEEP_STATUS_FILE", "SWEEP_CONFIG_FILE", "get_graph_token", "load_all",
                 "ensure_outlook_categories", "sync_rows", "remove_deleted_shifts", "alert_admins")
        self.orig = {n: getattr(se, n) for n in names}
        for n in names[:3]:
            setattr(se, n, Path(self.tmp) / f"{n}.json")
        self.files = [{"path": "Las Vegas/a.xlsx", "modified": "1"}]
        self.checks, self.delete_ok = 0, True
        se.get_graph_token = lambda: "t"
        se.load_all = lambda t: (self.files, {f["path"]: pd.DataFrame([_shift("K1")]) for f in self.files}, {}, "adm")
        se.ensure_outlook_categories = lambda t, m: ""
        se.sync_rows = lambda t, df, d: ({"created": 0, "updated": 0, "skipped": 1, "failed": 0, "past": 0}, [], [])
        se.alert_admins = lambda t, p: ""

        def remove(t, parsed, errors):
            self.checks += 1
            return [("K0", "m", self.delete_ok)], ""
        se.remove_deleted_shifts = remove

    def tearDown(self):
        for n, f in self.orig.items():
            setattr(se, n, f)
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_skipped_until_a_file_changes(self):
        se.run_sweep()
        se.run_sweep()
        self.assertEqual(self.checks, 1)                       # nothing changed: second sweep skips it
        self.files = [{"path": "Las Vegas/a.xlsx", "modified": "2"}]
        se.run_sweep()
        self.assertEqual(self.checks, 2)                       # file saved again
        self.files.append({"path": "Chicago/b.xlsx", "modified": "1"})
        se.run_sweep()
        self.files.pop()
        se.run_sweep()
        self.assertEqual(self.checks, 4)                       # file added, then removed
        self.assertIsNone(se.sweep_status()["error"])

    def test_temporary_read_error_is_not_emailed(self):
        sent = []
        se.alert_admins = lambda t, p: sent.extend(p) or ""
        err = {"Chicago/c.xlsx": "503 Server Error: Service Unavailable for url: x"}
        se.load_all = lambda t: (self.files + [{"path": "Chicago/c.xlsx", "modified": "1"}],
                                 {"Las Vegas/a.xlsx": pd.DataFrame([_shift("K1")])}, err, "adm")
        se.remove_deleted_shifts = self.orig["remove_deleted_shifts"]
        se.run_sweep()
        self.assertEqual(sent, [])
        err["Chicago/c.xlsx"] = "File is not a zip file"
        se.run_sweep()
        self.assertEqual(len(sent), 2)                         # real read error + deletes skipped
        err["Chicago/c.xlsx"] = ("HTTPSConnectionPool(host='graph.microsoft.com', port=443): "
                                 "Read timed out. (read timeout=30)")
        sent.clear()
        se.run_sweep()
        self.assertEqual(sent, [])

    def test_temporary_sweep_error_is_not_emailed(self):
        import requests
        sent, msg = [], "HTTPSConnectionPool(host='graph.microsoft.com', port=443): Read timed out. (read timeout=10)"
        se.alert_admins = lambda t, p: sent.extend(p) or ""
        def load(t):
            raise requests.ReadTimeout(msg)
        se.load_all = load
        se.run_sweep()
        self.assertEqual((sent, se.sweep_status()["error"]), ([], msg))   # shown in the app, not emailed
        se.load_all = lambda t: 1 / 0
        se.run_sweep()
        self.assertEqual(len(sent), 1)                         # a real error is still emailed

    def test_temporary_admin_download_error_is_not_emailed(self):
        sent = []
        se.alert_admins = lambda t, p: sent.extend(p) or ""
        path = "Attachments/ElectricalSchedule/z_Electrical Scheduling App Admin/Electrical Scheduling Admin.xlsx"
        try:
            for err in ("HTTPSConnectionPool(host='graph.microsoft.com', port=443): Read timed out. (read timeout=10)",
                        "503 Server Error: Service Unavailable for url: x"):
                se.CONFIG_WARNINGS[:] = [f"Could not download the admin workbook {path} ({err}); "
                                         "using the last settings that loaded."]
                se.run_sweep()
                self.assertEqual(sent, [])
                self.assertTrue(any("Could not download" in l for l in se.sweep_status()["log"]))  # still shown
            se.CONFIG_WARNINGS[:] = ["Calendars sheet row 3: no MAILBOX"]
            se.run_sweep()
            self.assertEqual(len(sent), 1)                     # a real admin workbook problem is still emailed
        finally:
            se.CONFIG_WARNINGS[:] = []

    def test_failed_delete_is_retried(self):
        self.delete_ok = False
        se.run_sweep()
        se.run_sweep()
        self.assertEqual(self.checks, 2)
        self.delete_ok = True
        se.run_sweep()
        se.run_sweep()
        self.assertEqual(self.checks, 3)


class Overtime(unittest.TestCase):
    def ot(self, rows):
        return compute_overtime(pd.DataFrame(rows))

    def test_shift_span(self):
        self.assertEqual(shift_span("08:00 - 16:45"), (480, 8.75))
        self.assertEqual(shift_span("22:00 - 02:00")[1], 4.0)
        self.assertEqual(shift_span(""), (None, 0.0))

    def test_weekday_over_8(self):  # Wed 2027-01-06
        r = self.ot([_row("2027-01-06", "06:00 - 16:00", ["Ann"])]).iloc[0]
        self.assertEqual((r.HOURS, r.REG_HOURS, r.OT_HOURS), (10.0, 8.0, 2.0))
        self.assertTrue(r.OT_SHIFT)

    def test_weekday_exactly_8_no_ot(self):
        r = self.ot([_row("2027-01-06", "08:00 - 16:00", ["Ann"])]).iloc[0]
        self.assertEqual(r.OT_HOURS, 0.0)
        self.assertFalse(r.OT_SHIFT)

    def test_two_shifts_same_day_ot_on_later_shift(self):
        ps = self.ot([_row("2027-01-06", "14:00 - 18:00", ["Ann"], facility="HELIOS"),
                      _row("2027-01-06", "07:00 - 13:00", ["Ann"], facility="HARROC")])
        by_fac = ps.set_index("FACILITY")["OT_HOURS"]
        self.assertEqual(by_fac["HARROC"], 0.0)   # first 6 hrs
        self.assertEqual(by_fac["HELIOS"], 2.0)   # hrs 7-10 -> 2 OT
        self.assertEqual(ps["OT_HOURS"].sum(), 2.0)

    def test_saturday_sunday_all_hours(self):
        sat = self.ot([_row("2027-01-09", "06:00 - 16:00", ["Ann"])]).iloc[0]
        sun = self.ot([_row("2027-01-10", "08:00 - 12:00", ["Ann"])]).iloc[0]
        self.assertEqual((sat.OT_HOURS, sat.OT_REASON), (10.0, "Saturday"))  # not 10 + 2
        self.assertEqual((sun.OT_HOURS, sun.OT_REASON), (4.0, "Sunday"))

    def test_holidays(self):
        for d in HOLIDAYS["ORL"]:
            r = self.ot([_row(d, "08:00 - 12:00", ["Ann"])]).iloc[0]
            self.assertEqual((r.OT_HOURS, r.OT_REASON), (4.0, "Holiday"), d)

    def test_holiday_on_weekend_counted_once(self):
        HOLIDAYS["ORL"].append("2027-01-09")  # a Saturday
        try:
            r = self.ot([_row("2027-01-09", "06:00 - 16:00", ["Ann"])]).iloc[0]
        finally:
            _install()
        self.assertEqual((r.OT_HOURS, r.OT_REASON), (10.0, "Holiday"))

    def test_marriott_calendar_uses_orlando_rules(self):
        r = self.ot([_row("2027-01-09", "06:00 - 16:00", ["Ann"], facility="", calendar="ORL MARRIOTT")]).iloc[0]
        self.assertEqual((r.OT_HOURS, r.OT_REASON), (10.0, "Saturday"))

    def test_calendar_without_rules(self):
        r = self.ot([_row("2027-01-09", "06:00 - 16:00", ["Ann"], facility="SHECHI", calendar="CHI")]).iloc[0]
        self.assertEqual((r.OT_HOURS, r.STATUS), (0.0, "no OT rules"))

    def test_untimed_saturday_is_ot_shift_without_hours(self):
        r = self.ot([_row("2027-01-09", "", ["Ann"])]).iloc[0]
        self.assertTrue(r.OT_SHIFT)
        self.assertEqual((r.OT_HOURS, r.STATUS), (0.0, "no TIME"))

    def test_unnamed_crew_counted_per_shift(self):
        ps = self.ot([_row("2027-01-06", "07:00 - 13:00", [], extra=2),
                      _row("2027-01-06", "14:00 - 18:00", [], extra=1)])
        self.assertEqual(len(ps), 3)
        self.assertEqual(ps["OT_HOURS"].sum(), 0.0)  # not merged into one 10-hr day

    def test_team_summary(self):
        ps = self.ot([_row("2027-01-06", "06:00 - 16:00", ["Ann", "Bob"]),
                      _row("2027-01-09", "08:00 - 12:00", ["Ann"])])
        s = ot_summary(ps, "PERSON").set_index("PERSON")
        self.assertEqual(s.loc["Ann", "Shifts"], 2)
        self.assertEqual(s.loc["Ann", "OT Hours"], 6.0)
        self.assertEqual(s.loc["Ann", "OT Hours: Saturday"], 4.0)
        self.assertEqual(s.loc["Bob", "OT Hours"], 2.0)
        self.assertEqual(s["OT Hours"].sum(), ps["OT_HOURS"].sum())


if __name__ == "__main__":
    unittest.main()
