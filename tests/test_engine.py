"""
Offline tests for the CANSLIM engine.

Deliberately no network. Every data endpoint this engine uses can throttle, go
down, or change shape — a suite that depended on them would fail for reasons
unrelated to the code, and people would learn to ignore it.

So these cover the parts that are pure functions of their input: symbol
construction, the market gate, distribution-day counting, accumulation vs
distribution, market-cap banding, RS new-high detection, and formatting. Live
retrieval is exercised by actually running the engine, which the README shows.

Row dicts use the engine's own compact keys: o/h/l/c/v.
"""

import os
import re
import sys
import unittest

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "scripts"))

import canslim_cn as engine  # noqa: E402


def bars(spec):
    """(open, high, low, close, volume) tuples -> the engine's row shape."""
    return [{"o": o, "h": h, "l": lo, "c": c, "v": v} for o, h, lo, c, v in spec]


class TestSymbolMapping(unittest.TestCase):
    """Exchange prefixes silently corrupt every downstream request if wrong —
    a Shenzhen code sent as Shanghai returns a different company's data."""

    def test_shanghai_codes_get_sh(self):
        self.assertEqual(engine.sina_sym("688017"), "sh688017")
        self.assertEqual(engine.sina_sym("603915"), "sh603915")
        self.assertEqual(engine.em_sec("688017"), "SH688017")

    def test_shenzhen_codes_get_sz(self):
        self.assertEqual(engine.sina_sym("300124"), "sz300124")
        self.assertEqual(engine.sina_sym("002472"), "sz002472")
        self.assertEqual(engine.sina_sym("000001"), "sz000001")
        self.assertEqual(engine.em_sec("300124"), "SZ300124")

    def test_a_suffixed_code_is_tolerated(self):
        # Codes are sometimes pasted as 688017.SH.
        self.assertEqual(engine.sina_sym("688017.SH"), "sh688017")
        self.assertEqual(engine.em_sec("300124.SZ"), "SZ300124")


class TestMarketGate(unittest.TestCase):
    """M overrides everything else, so its three states have to be exact."""

    def test_above_both_averages_is_offence(self):
        self.assertIn("进攻", engine.market_gate([100 + i for i in range(260)]))

    def test_below_both_averages_is_defence(self):
        self.assertIn("防守", engine.market_gate([400 - i for i in range(260)]))

    def test_no_data_says_so_rather_than_guessing(self):
        # A retrieval failure must never be reported as a green light.
        self.assertIn("⚪", engine.market_gate([]))

    def test_short_series_does_not_raise(self):
        for length in (1, 5, 49, 199):
            with self.subTest(length=length):
                self.assertIsInstance(engine.market_gate([100.0] * length), str)


class TestDistributionDays(unittest.TestCase):
    """A distribution day is a ≥0.2% down close on higher volume than the prior
    day — institutional selling. Three to five within 25 sessions is the warning."""

    def test_counts_down_closes_on_rising_volume(self):
        rows = bars([(0, 0, 0, 100, 1000), (0, 0, 0, 98, 1500), (0, 0, 0, 96, 2000)])
        self.assertEqual(engine.distribution_days(rows), 2)

    def test_ignores_down_closes_on_falling_volume(self):
        # Falling price on falling volume is a healthy shakeout, not distribution.
        rows = bars([(0, 0, 0, 100, 3000), (0, 0, 0, 98, 2000), (0, 0, 0, 96, 1000)])
        self.assertEqual(engine.distribution_days(rows), 0)

    def test_ignores_up_closes_even_on_heavy_volume(self):
        rows = bars([(0, 0, 0, 96, 1000), (0, 0, 0, 98, 2000), (0, 0, 0, 100, 3000)])
        self.assertEqual(engine.distribution_days(rows), 0)

    def test_a_drop_shallower_than_the_threshold_does_not_count(self):
        # -0.1% on rising volume is noise, not distribution.
        rows = bars([(0, 0, 0, 100.0, 1000), (0, 0, 0, 99.95, 5000)])
        self.assertEqual(engine.distribution_days(rows), 0)

    def test_empty_input_is_zero(self):
        self.assertEqual(engine.distribution_days([]), 0)

    def test_window_is_respected(self):
        # 100 down-on-volume days, but only the last `window` are considered.
        rows = bars([(0, 0, 0, 1000 - i, 1000 + i * 10) for i in range(100)])
        self.assertLessEqual(engine.distribution_days(rows, window=25), 25)


class TestAccumulationDistribution(unittest.TestCase):
    """Where a bar closes within its range, on heavy volume, separates
    institutional accumulation from distribution. Volume alone tells half of it."""

    def test_heavy_volume_closing_near_the_high_is_accumulation(self):
        rows = bars([(100, 101, 99, 100, 1000)] * 60 + [(100, 110, 99, 109.5, 9000)] * 3)
        acc, dis = engine.acc_dist(rows)
        self.assertEqual((acc, dis), (3, 0))

    def test_heavy_volume_closing_near_the_low_is_distribution(self):
        rows = bars([(100, 101, 99, 100, 1000)] * 60 + [(110, 111, 100, 100.5, 9000)] * 3)
        acc, dis = engine.acc_dist(rows)
        self.assertEqual((acc, dis), (0, 3))

    def test_a_closing_high_on_ordinary_volume_is_neither(self):
        # Without the volume, position in range means nothing.
        rows = bars([(100, 101, 99, 100, 1000)] * 60 + [(100, 110, 99, 109.5, 1000)] * 3)
        self.assertEqual(engine.acc_dist(rows), (0, 0))

    def test_too_few_bars_returns_none_rather_than_a_misleading_zero(self):
        # None means "could not measure"; (0, 0) would mean "measured, found none".
        self.assertIsNone(engine.acc_dist([]))
        self.assertIsNone(engine.acc_dist(bars([(1, 1, 1, 1, 1)] * 10)))


class TestRelativeStrengthNewHigh(unittest.TestCase):
    """The RS line making a new high before price does is O'Neil's leading
    confirmation. It compares the stock against the index, not against itself."""

    def test_outperforming_the_index_makes_an_rs_new_high(self):
        stock = [100 * (1.02**i) for i in range(150)]
        index = [100 * (1.001**i) for i in range(150)]
        self.assertTrue(engine.rs_new_high(stock, index))

    def test_underperforming_the_index_does_not(self):
        stock = [100 * (1.001**i) for i in range(150)]
        index = [100 * (1.02**i) for i in range(150)]
        self.assertFalse(engine.rs_new_high(stock, index))

    def test_a_stock_rising_slower_than_the_index_is_not_a_leader(self):
        # Both up, but the ratio is falling — the classic laggard.
        stock = [100 + i * 0.5 for i in range(150)]
        index = [100 + i * 2.0 for i in range(150)]
        self.assertFalse(engine.rs_new_high(stock, index))

    def test_insufficient_history_returns_none(self):
        self.assertIsNone(engine.rs_new_high([], []))
        self.assertIsNone(engine.rs_new_high([100.0] * 5, [100.0] * 5))


class TestMarketCapBanding(unittest.TestCase):
    """Float size drives elasticity. Bands are in 亿元, matching the report."""

    def test_bands_are_ordered_by_size(self):
        self.assertEqual(engine.band(20), "微盘")
        self.assertEqual(engine.band(50), "小盘")
        self.assertEqual(engine.band(150), "中盘")
        self.assertEqual(engine.band(500), "大盘")
        self.assertEqual(engine.band(2000), "超大盘")

    def test_boundaries_land_on_the_larger_band(self):
        self.assertEqual(engine.band(30), "小盘")
        self.assertEqual(engine.band(100), "中盘")
        self.assertEqual(engine.band(300), "大盘")
        self.assertEqual(engine.band(1000), "超大盘")

    def test_missing_value_renders_as_a_dash(self):
        self.assertEqual(engine.band(None), "—")


class TestFormatting(unittest.TestCase):
    """These render into every report cell. A missing value must read as missing,
    never as zero — the difference between 'not retrieved' and 'no growth'."""

    def test_percent_carries_a_sign(self):
        self.assertEqual(engine.pct(25.0), "+25.0%")
        self.assertEqual(engine.pct(-12.34, 2), "-12.34%")

    def test_missing_percent_is_a_dash_not_zero(self):
        self.assertEqual(engine.pct(None), "—")
        self.assertEqual(engine.pct("n/a"), "—")

    def test_yi_converts_to_hundred_millions(self):
        # A股 figures are conventionally read in 亿 (1e8).
        self.assertEqual(engine.yi(1.5e8), 1.5)
        self.assertEqual(engine.yi(557e8), 557.0)

    def test_missing_yi_is_none_not_zero(self):
        self.assertIsNone(engine.yi(None))
        self.assertIsNone(engine.yi("—"))


class TestSkillPackaging(unittest.TestCase):
    """The repo must stay installable as a skill and free of personal data."""

    def setUp(self):
        self.root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")

    def test_skill_manifest_has_the_required_frontmatter(self):
        path = os.path.join(self.root, "SKILL.md")
        self.assertTrue(os.path.exists(path), "SKILL.md is how the skill is discovered")
        with open(path, encoding="utf-8") as handle:
            text = handle.read()
        self.assertTrue(text.startswith("---"), "frontmatter must open the file")
        head = text.split("---")[1]
        self.assertRegex(head, r"name:\s*canslim")
        self.assertIn("description:", head)

    def test_templates_contain_no_real_holdings(self):
        # A six-digit A-share code in a template would mean positions leaked in.
        for name in ("positions.md", "investment-plan.md"):
            path = os.path.join(self.root, "templates", name)
            with open(path, encoding="utf-8") as handle:
                text = handle.read()
            self.assertIsNone(
                re.search(r"\b[036]\d{5}\b", text),
                f"{name} appears to contain real stock codes",
            )

    def test_no_absolute_home_paths_in_shipped_files(self):
        # These break the moment anyone else installs the skill.
        offenders = []
        for folder in ("scripts", "references", "templates"):
            directory = os.path.join(self.root, folder)
            for entry in sorted(os.listdir(directory)):
                if not entry.endswith((".py", ".md")):
                    continue
                with open(os.path.join(directory, entry), encoding="utf-8") as handle:
                    body = handle.read()
                if "/Users/" in body or "Desktop/piki" in body:
                    offenders.append(f"{folder}/{entry}")
        self.assertEqual(offenders, [], f"absolute paths found in: {offenders}")

    def test_engine_needs_no_third_party_import(self):
        # The claim is that scoring is stdlib-only; openpyxl is for Excel alone.
        path = os.path.join(self.root, "scripts", "canslim_cn.py")
        with open(path, encoding="utf-8") as handle:
            source = handle.read()
        for package in ("openpyxl", "requests", "pandas", "numpy"):
            self.assertNotIn(
                f"import {package}", source, f"the engine must not require {package}"
            )


if __name__ == "__main__":
    unittest.main(verbosity=2)
