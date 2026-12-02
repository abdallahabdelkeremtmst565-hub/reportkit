"""ReportKit harder tier: statistics invariants from property-based random data, a differential
mean against an exact Fraction oracle, and a large-input performance budget. Seeded, stdlib only.
"""
import csv, io, math, random, time, unittest
from decimal import Decimal
from fractions import Fraction

import reportkit as r

SEED = 20261202


def stats_of(vals):
    return r.numstats({"vals": vals})


class TestNumstatsInvariants(unittest.TestCase):
    def test_fuzz_nul_csv_and_bad_part_read(self):
        with self.assertRaises(ValueError): r.convert("o.csv", b"\x00")   # NUL hit the dialect peek, not the guarded main loop
        import io as _io, zipfile as _zf
        b = _io.BytesIO()
        with _zf.ZipFile(b, "w") as z: z.writestr("xl/sharedStrings.xml", "<sst/>")
        raw = bytearray(b.getvalue()); i = raw.find(b"xl/sharedStrings.xml")
        raw[i:i+4] = b"xl/x"   # local header name differs from the central directory
        with self.assertRaises(ValueError): r.convert("o.xlsx", bytes(raw))   # BadZipFile from the part READ, normalized
        b = _io.BytesIO()
        with _zf.ZipFile(b, "w", _zf.ZIP_BZIP2) as z: z.writestr("word/document.xml", "<w:document xmlns:w='x'><w:body/></w:document>" * 20)
        raw = bytearray(b.getvalue()); raw[70] ^= 0xFF   # smash the compressed payload: the decompressor fails mid-part
        with self.assertRaises(ValueError): r.convert("o.docx", bytes(raw))   # OSError from the decompressor, normalized
    def test_ordering_invariants_on_random_data(self):
        rng = random.Random(SEED)
        for trial in range(200):
            vals = [rng.uniform(-1e6, 1e6) for _ in range(rng.randrange(1, 400))]
            s = stats_of(vals)
            self.assertLessEqual(s["min"], s["q1"], trial)
            self.assertLessEqual(s["q1"], s["median"], trial)
            self.assertLessEqual(s["median"], s["q3"], trial)
            self.assertLessEqual(s["q3"], s["max"], trial)
            self.assertLessEqual(s["min"], s["mean"], trial)
            self.assertLessEqual(s["mean"], s["max"], trial)
            self.assertGreaterEqual(s["std"], 0, trial)
            self.assertTrue(all(math.isfinite(s[k]) for k in ("min", "max", "mean", "median", "std", "q1", "q3")))

    def test_permutation_invariance(self):
        rng = random.Random(SEED + 1)
        vals = [rng.uniform(-1e4, 1e4) for _ in range(1000)]
        base = stats_of(vals)
        shuffled = vals[:]
        rng.shuffle(shuffled)
        self.assertEqual(stats_of(shuffled), base, "stats must not depend on row order")

    def test_constant_column(self):
        s = stats_of([3.5] * 50)
        self.assertEqual(s["std"], 0)
        self.assertEqual(s["min"], s["max"])
        self.assertEqual(s["mean"], 3.5)
        self.assertEqual(s["median"], 3.5)
        self.assertEqual(s["outliers"], 0)

    def test_single_value(self):
        s = stats_of([42.0])
        self.assertEqual((s["min"], s["max"], s["mean"], s["median"], s["std"]), (42.0, 42.0, 42.0, 42.0, 0))

    def test_median_near_float_max_stays_finite(self):
        s = stats_of([1e308, 1e308])
        self.assertEqual(s["median"], 1e308)   # (a+b)/2 would overflow to inf
        s = stats_of([1e308, 9e307])
        self.assertTrue(math.isfinite(s["median"]))
        self.assertAlmostEqual(s["median"], 9.5e307, delta=1e294)

    def test_quantile_near_float_max_stays_finite(self):
        s = stats_of([1e308, 9e307, 8e307, 7e307])
        self.assertTrue(all(math.isfinite(s[k]) for k in ("q1", "median", "q3")))

    def test_mean_vs_exact_oracle(self):
        rng = random.Random(SEED + 2)
        for trial in range(100):
            vals = [rng.uniform(-1e8, 1e8) for _ in range(rng.randrange(2, 500))]
            want = sum((Fraction(Decimal(repr(v))) for v in vals), Fraction(0)) / len(vals)
            got = stats_of(vals)["mean"]
            diff = abs(Fraction(Decimal(repr(got))) - want)
            self.assertLessEqual(diff, max(Fraction(1), abs(want)) * Fraction(1, 10**12),
                                 f"trial {trial}: mean drifted from the exact average")


class TestAnalysePerformance(unittest.TestCase):
    def test_200k_row_analyse_budget(self):
        rows = [["id", "amount", "qty", "weight"]] + \
               [[str(i), f"{i % 9000}.{i % 100:02d}", str(i % 40), f"{i % 500}.5"] for i in range(200000)]
        b = io.StringIO()
        w = csv.writer(b, lineterminator="\n")
        for row in rows: w.writerow(row)
        grid = r.rows_from_csv(b.getvalue().encode())
        t0 = time.monotonic()
        result = r.analyse(grid, "big")
        el = time.monotonic() - t0
        kinds = {c["name"]: c["kind"] for c in result["cols"]}
        self.assertEqual(kinds["amount"], "number")
        self.assertLess(el, 60, f"200k-row analyse took {el:.1f}s (budget 60s)")
        print(f"\n200k-row analyse: {el:.2f}s")


if __name__ == "__main__":
    unittest.main(verbosity=1)
