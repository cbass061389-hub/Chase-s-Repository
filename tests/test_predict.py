"""Tests for the predictive HIE production schedule.

The headline test plants a cause in a simulated factory and checks the engine
names it. If attribution cannot recover a known cause from synthetic data, its
verdict on real data is not worth reading.
"""

from __future__ import annotations

import shutil
import tempfile
import unittest
from dataclasses import replace
from pathlib import Path

try:
    import pandas as pd

    HAS_PANDAS: bool = True
except ImportError:  # pragma: no cover
    HAS_PANDAS = False

from sc.configuration import load_config

AS_OF = "2026-12-08"


def _settings(tmp: Path, po: Path, hie: Path):
    from sc.predict.settings import load_settings

    return replace(load_settings(load_config()), po_file=po, hie_file=hie, source="netsuite",
                   capacity_pool="family", output_dir=tmp / "out", history_dir=tmp / "history")


def _pipeline(tmp: Path, **sim):
    from sc.predict.batches import capacity_profiles
    from sc.predict.forecast import forecast
    from sc.predict.history import build_history
    from sc.predict.inputs import load_inputs
    from tests.make_predict_fixtures import write

    po, hie = write(tmp / "in", **sim)
    settings = _settings(tmp, po, hie)
    as_of = pd.Timestamp(AS_OF)
    inputs = load_inputs(settings, load_config().canonical, as_of)
    profiles, _ = capacity_profiles(inputs.hie_rows, as_of, settings)
    history = build_history(inputs.po_lines, inputs.hie_rows, profiles, as_of, settings)
    fc = forecast(history.lines, inputs.hie_rows, profiles, history.behaviour, as_of, settings)
    return settings, inputs, history, fc


@unittest.skipUnless(HAS_PANDAS, "pandas not installed")
class TestAttributionRecoversPlantedCause(unittest.TestCase):
    """Each world has one dominant cause by construction."""

    def setUp(self) -> None:
        self.tmp = Path(tempfile.mkdtemp())

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _shares(self, **sim) -> dict:
        _, _, history, _ = _pipeline(self.tmp, **sim)
        s = history.summary
        return {"ours": s["share_ours"], "overload": s["share_overload"], "hie": s["share_hie"]}

    def test_rush_orders_jumping_the_queue_are_ours(self) -> None:
        shares = self._shares(rush_rate=0.7, hie_stall_rate=0.0)
        self.assertEqual(max(shares, key=shares.get), "ours", shares)

    def test_hie_losing_capacity_on_its_own_is_hie(self) -> None:
        # HIE's bad weeks must not hide inside "measured throughput" and
        # resurface as overload — that was the first version's bug.
        shares = self._shares(rush_rate=0.0, hie_stall_rate=0.35)
        self.assertEqual(max(shares, key=shares.get), "hie", shares)

    def test_ordering_beyond_capacity_is_overload(self) -> None:
        shares = self._shares(load=1.3, rush_rate=0.1, hie_stall_rate=0.0)
        self.assertEqual(max(shares, key=shares.get), "overload", shares)


@unittest.skipUnless(HAS_PANDAS, "pandas not installed")
class TestLineHistory(unittest.TestCase):
    """A hand-built line where every date is known."""

    def setUp(self) -> None:
        self.tmp = Path(tempfile.mkdtemp())
        po = pd.DataFrame([
            # The line under test: 400 units, PI 1 Mar.
            {"Date": "01/05/2026", "Document Number": "PO100", "Name": "HIE", "Item": "CUES : SP2 PNK",
             "Product Category": "Playing Cues", "Quantity": 400, "Quantity Fulfilled/Received": 0,
             "Original PI Date": "03/01/2026", "Expected Receipt Date": "03/01/2026", "Closed": "F", "Status": ""},
            # Similar, placed while PO100 was open, built first.
            {"Date": "01/20/2026", "Document Number": "PO101", "Name": "HIE", "Item": "SP2 BLU",
             "Product Category": "Playing Cues", "Quantity": 200, "Quantity Fulfilled/Received": 0,
             "Original PI Date": "03/15/2026", "Expected Receipt Date": "03/15/2026", "Closed": "F", "Status": ""},
            # Similar, placed after PO100 finished: not an interference.
            {"Date": "04/01/2026", "Document Number": "PO102", "Name": "HIE", "Item": "SP2 BLU",
             "Product Category": "Playing Cues", "Quantity": 100, "Quantity Fulfilled/Received": 0,
             "Original PI Date": "06/01/2026", "Expected Receipt Date": "06/01/2026", "Closed": "F", "Status": ""},
            # Other vendor: excluded.
            {"Date": "01/05/2026", "Document Number": "PO900", "Name": "Jingdian", "Item": "CASE",
             "Product Category": "Cases", "Quantity": 50, "Quantity Fulfilled/Received": 0,
             "Original PI Date": "03/01/2026", "Expected Receipt Date": "03/01/2026", "Closed": "F", "Status": ""},
        ])
        hie_rows = [{"PO": "101", "SKU": "SP2 BLU", "Date": f"2026-02-{d:02d}", "Qty": 50, "Status": "Completed",
                     "B Grade": 0} for d in (2, 3, 4, 5)]
        hie_rows += [{"PO": "100", "SKU": "SP2 PNK", "Date": f"2026-03-{d:02d}", "Qty": 100, "Status": "Completed",
                      "B Grade": 0} for d in (9, 10, 11, 12)]
        self.po_path, self.hie_path = self.tmp / "po.csv", self.tmp / "hie.csv"
        po.to_csv(self.po_path, index=False)
        pd.DataFrame(hie_rows).to_csv(self.hie_path, index=False)

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _history(self):
        from sc.predict.batches import capacity_profiles
        from sc.predict.history import build_history
        from sc.predict.inputs import load_inputs

        settings = _settings(self.tmp, self.po_path, self.hie_path)
        as_of = pd.Timestamp(AS_OF)
        inputs = load_inputs(settings, load_config().canonical, as_of)
        profiles, _ = capacity_profiles(inputs.hie_rows, as_of, settings)
        return inputs, build_history(inputs.po_lines, inputs.hie_rows, profiles, as_of, settings)

    def test_vendor_filter_and_po_key_join(self) -> None:
        inputs, history = self._history()
        self.assertNotIn("900", set(history.lines["po_key"]))
        # "PO100" in NetSuite and "100" on HIE's sheet are one line.
        self.assertTrue(inputs.hie_rows["matched_po"].all())

    def test_milestones_and_slip(self) -> None:
        _, history = self._history()
        line = history.lines.set_index("po_key").loc["100"]
        self.assertEqual(line["status"], "complete")
        self.assertEqual(line["start_actual"], pd.Timestamp("2026-03-09"))
        self.assertEqual(line["actual_25"], pd.Timestamp("2026-03-09"))
        self.assertEqual(line["actual_75"], pd.Timestamp("2026-03-11"))
        self.assertEqual(line["completion_date"], pd.Timestamp("2026-03-12"))
        self.assertEqual(line["slip_vs_pi_days"], 11)
        self.assertEqual(line["queue_days"], 63)

    def test_similar_orders_placed_while_open(self) -> None:
        _, history = self._history()
        pairs = history.similar_orders[history.similar_orders["po_key"] == "100"]
        self.assertEqual(list(pairs["later_po_key"]), ["101"])     # PO102 came after it finished
        self.assertEqual(float(pairs["later_units_built_first"].sum()), 200.0)

    def test_late_days_split_adds_up(self) -> None:
        _, history = self._history()
        line = history.lines.set_index("po_key").loc["100"]
        self.assertGreater(line["our_days"], 0)
        self.assertAlmostEqual(line["our_days"] + line["overload_days"] + line["hie_days"], line["late_days"], 1)


@unittest.skipUnless(HAS_PANDAS, "pandas not installed")
class TestForecast(unittest.TestCase):

    @classmethod
    def setUpClass(cls) -> None:
        cls.tmp = Path(tempfile.mkdtemp())
        cls.settings, cls.inputs, cls.history, cls.fc = _pipeline(cls.tmp)

    @classmethod
    def tearDownClass(cls) -> None:
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def test_every_open_line_is_forecast(self) -> None:
        open_lines = self.history.lines[self.history.lines["status"].isin(["in_production", "scheduled", "unscheduled"])]
        self.assertEqual(len(self.fc.lines), len(open_lines))
        self.assertTrue(self.fc.lines["A_expected_100"].notna().all())

    def test_business_as_usual_is_never_earlier_than_plan_frozen(self) -> None:
        self.assertTrue((self.fc.lines["cost_of_changes_days"] >= 0).all())

    def test_conservative_is_never_earlier_than_expected(self) -> None:
        for name in ("A", "B"):
            gap = (self.fc.lines[f"{name}_conservative_100"] - self.fc.lines[f"{name}_expected_100"]).dt.days
            self.assertTrue((gap >= 0).all(), name)

    def test_milestones_are_ordered(self) -> None:
        L = self.fc.lines
        self.assertTrue((L["A_expected_25"] <= L["A_expected_75"]).all())
        self.assertTrue((L["A_expected_75"] <= L["A_expected_100"]).all())

    def test_unscheduled_units_are_built_in_hie_batch_sizes(self) -> None:
        a = self.fc.batches[(self.fc.batches["scenario"] == "A") & (self.fc.batches["band"] == "expected")]
        unscheduled = self.fc.lines["qty_unscheduled"].sum()
        self.assertAlmostEqual(float(a["qty"].sum()), float(unscheduled), delta=len(a))  # rounding per batch
        self.assertTrue((a["start"] >= pd.Timestamp(AS_OF)).all())


@unittest.skipUnless(HAS_PANDAS, "pandas not installed")
class TestSnapshotsAndRun(unittest.TestCase):

    def setUp(self) -> None:
        self.tmp = Path(tempfile.mkdtemp())

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_second_run_logs_qty_change_and_hie_redate(self) -> None:
        from sc.predict.pipeline import run
        from tests.make_predict_fixtures import write

        po, hie = write(self.tmp / "in")
        settings = _settings(self.tmp, po, hie)
        first = run(load_config(), as_of=pd.Timestamp("2026-12-01"), settings=settings)
        self.assertTrue(first.workbook.is_file() and first.report.is_file())

        # Next week: we raise one scheduled order; HIE pushes another out a week.
        frame_po, frame_hie = pd.read_csv(po), pd.read_csv(hie)
        sched = frame_hie[frame_hie["Status"] == "Scheduled"]
        raised_po, moved_po = sched["PO"].iloc[0], sched["PO"].iloc[-1]
        raised_sku = sched["SKU"].iloc[0]
        target = (frame_po["Document Number"] == f"PO{raised_po}") & (frame_po["Item"].str.endswith(raised_sku))
        frame_po.loc[target, "Quantity"] += 100
        moved = (frame_hie["PO"] == moved_po) & (frame_hie["Status"] == "Scheduled")
        frame_hie.loc[moved, "Date"] = (pd.to_datetime(frame_hie.loc[moved, "Date"])
                                        + pd.Timedelta(days=7)).dt.strftime("%Y-%m-%d")
        frame_po.to_csv(po, index=False)
        frame_hie.to_csv(hie, index=False)

        run(load_config(), as_of=pd.Timestamp("2026-12-08"), settings=settings)
        log = pd.read_csv(settings.history_dir / "change_log.csv")
        self.assertIn("qty_changed", set(log["event"]))
        self.assertIn("hie_redated", set(log["event"]))
        self.assertTrue(log.loc[log["event"] == "qty_changed", "detail"].str.contains("after HIE had it on plan").any())

    def test_missing_column_fails_loudly(self) -> None:
        from sc.predict.inputs import InputError, load_inputs
        from tests.make_predict_fixtures import write

        po, hie = write(self.tmp / "in")
        pd.read_csv(po).drop(columns=["Original PI Date"]).to_csv(po, index=False)
        with self.assertRaises(InputError) as ctx:
            load_inputs(_settings(self.tmp, po, hie), load_config().canonical, pd.Timestamp(AS_OF))
        self.assertIn("Original PI Date", str(ctx.exception))


if __name__ == "__main__":
    unittest.main()


@unittest.skipUnless(HAS_PANDAS, "pandas not installed")
class TestLaunchTest(unittest.TestCase):
    """What-if launches dropped into the simulated queue."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.tmp = Path(tempfile.mkdtemp())
        cls.settings, cls.inputs, cls.history, cls.fc = _pipeline(cls.tmp, rush_rate=0.3, hie_stall_rate=0.1)
        cls.family = str(cls.history.lines.loc[cls.history.lines["status"] == "unscheduled", "family"].mode().iat[0])

    @classmethod
    def tearDownClass(cls) -> None:
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def _run(self, priority: str, qty: float = 300, launch: str = "2027-06-01"):
        from sc.predict.launch_test import launch_test

        props = pd.DataFrame([{"name": "NEW ONE", "family": self.family, "qty": qty, "launch_date": launch,
                               "distribution_days": 42}])
        return launch_test(self.history.lines, self.inputs.hie_rows, self._profiles(), self.history.behaviour,
                           pd.Timestamp(AS_OF), self.settings, props, priority=priority, baseline=self.fc.lines)

    def _profiles(self):
        from sc.predict.batches import capacity_profiles

        return capacity_profiles(self.inputs.hie_rows, pd.Timestamp(AS_OF), self.settings)[0]

    def test_back_of_queue_pushes_nobody(self) -> None:
        res = self._run("back")
        self.assertEqual(res.summary["existing_lines_pushed"], 0)
        row = res.proposals.iloc[0]
        self.assertTrue(pd.notna(row["hie_finish_leave_alone"]))
        self.assertGreaterEqual(row["hie_finish_as_usual"], row["hie_finish_leave_alone"])

    def test_front_is_never_later_than_back_and_pushes_someone(self) -> None:
        back, front = self._run("back"), self._run("front")
        self.assertLessEqual(front.proposals.iloc[0]["hie_finish_leave_alone"],
                             back.proposals.iloc[0]["hie_finish_leave_alone"])
        self.assertGreater(front.summary["existing_lines_pushed"], 0)

    def test_ready_date_and_verdict(self) -> None:
        row = self._run("back", launch="2030-01-01").proposals.iloc[0]
        self.assertEqual(row["ready_leave_alone"], row["hie_finish_leave_alone"] + pd.Timedelta(days=42))
        self.assertEqual(row["verdict"], "makes launch")
        late = self._run("back", launch="2026-12-15").proposals.iloc[0]
        self.assertTrue(late["verdict"].startswith("late"))

    def test_bad_input_fails_loudly(self) -> None:
        from sc.predict.inputs import InputError
        from sc.predict.launch_test import launch_test

        with self.assertRaises(InputError):
            launch_test(self.history.lines, self.inputs.hie_rows, self._profiles(), self.history.behaviour,
                        pd.Timestamp(AS_OF), self.settings, pd.DataFrame([{"name": "X", "qty": 10}]))

    def test_report_page_is_written(self) -> None:
        from sc.predict.launch_report import write_launch_html

        res = self._run("front")
        page = write_launch_html(res, self.tmp / "launch.html", pd.Timestamp(AS_OF))
        text = page.read_text(encoding="utf-8")
        self.assertIn("NEW ONE", text)
        self.assertIn("Who a rush pushes", text)
