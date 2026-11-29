# -*- coding: utf-8 -*-
"""Проверка ключевых контрольных сумм и научных инвариантов Этапа 1 НИР."""
import hashlib
import os
import re
import unittest
from pathlib import Path
import pandas as pd

REPO_ROOT = Path(__file__).resolve().parents[1]
AN = REPO_ROOT / "scripts" / "analysis"


class TestStage1TotalsAndInvariants(unittest.TestCase):
    def test_mass_and_reference_totals(self):
        df_mo = pd.read_csv(AN / "A3_final_by_mo.csv")
        df_ref = pd.read_csv(AN / "reference_official_by_mo.csv")
        self.assertEqual(len(df_mo), 23)
        self.assertEqual(len(df_ref), 26)
        self.assertAlmostEqual(float(df_mo["mass_model_t"].sum()), 312959.2, delta=0.5)
        self.assertAlmostEqual(float(df_ref["official_t"].sum()), 319424.4, delta=0.5)
        self.assertEqual(int(df_mo["строк"].sum()), 13010)

    def test_scenarios_and_milp_optimality_bounds(self):
        reg = pd.read_csv(AN / "scenario_register.csv").set_index("scenario_id")
        self.assertAlmostEqual(float(reg.loc["S0", "total_tkm_model"]), 5389694.0, delta=5.0)
        self.assertAlmostEqual(float(reg.loc["S2", "total_tkm_model"]), 5980876.0, delta=5.0)
        self.assertAlmostEqual(float(reg.loc["S3", "total_tkm_model"]), 6281688.0, delta=5.0)
        self.assertAlmostEqual(float(reg.loc["S4", "total_tkm_model"]), 5721780.0, delta=5.0)

        fact = pd.read_csv(AN / "A5_factorial_2x2_and_milp.csv").set_index("Код")
        self.assertEqual(int(fact.loc["S2", "Перегрузов_полиг"]), 0)
        self.assertEqual(int(fact.loc["S1_cap", "Перегрузов_полиг"]), 0)
        self.assertEqual(int(fact.loc["S1_cap", "Перегрузов_всего_ОИ"]), 1)  # островная МПС Кегостров 514,8 > 200 т
        self.assertLessEqual(float(fact.loc["S5_opt", "Работа_ткм"]), float(fact.loc["S2", "Работа_ткм"]))
        self.assertAlmostEqual(float(fact.loc["S5_opt_2leg_free", "Работа_ткм"]), float(fact.loc["S5_opt", "Работа_ткм"]), delta=1.0)
        self.assertLessEqual(float(fact.loc["S5_opt_2leg_free", "Работа_ткм"]), float(fact.loc["S5_opt_2leg_sort", "Работа_ткм"]))
        self.assertLessEqual(float(fact.loc["S5_opt_2leg_sort", "Работа_ткм"]), float(fact.loc["S1_cap", "Работа_ткм"]))
        self.assertGreaterEqual(float(fact.loc["S5_opt_2leg_sort", "Обработка_т"]), 79200.0)

        eff = pd.read_csv(AN / "A5_factorial_effects_2x2.csv").set_index("Эффект")
        self.assertLess(float(eff.loc["Взаимодействие (плечи × лимиты)", "Эффект_ткм"]), 0.0)
        self.assertAlmostEqual(float(eff.loc["DiD (S1_cap − S2 − S1 + S0)", "Эффект_ткм"]), -204975.0, delta=5.0)
        arcs = pd.read_csv(AN / "A5_S5opt_2leg_arcs.csv")
        self.assertEqual(len(arcs), 11609)
        self.assertAlmostEqual(float((arcs["cost_km"] * arcs["flow_free_t"]).sum()) + 1320.07, float(fact.loc["S5_opt_2leg_free", "Работа_ткм"]), delta=2.0)
        self.assertAlmostEqual(float((arcs["cost_km"] * arcs["flow_sort_t"]).sum()) + 1320.07, float(fact.loc["S5_opt_2leg_sort", "Работа_ткм"]), delta=2.0)
        sens = pd.read_csv(AN / "A5_cost_sensitivity.csv")
        self.assertEqual(len(sens), 5)
        ext = pd.read_csv(AN / "A5_extended_metrics_time_cost_co2.csv")
        self.assertEqual(len(ext), 9)

    def test_paired_montecarlo_and_dual_mode_dispersion(self):
        pair = pd.read_csv(AN / "A5_paired_S2_vs_S4.csv")
        self.assertEqual(len(pair), 2)
        self.assertTrue((pair["dW_p2_5"] > 0).all())
        mc = pd.read_csv(AN / "A5_montecarlo_uncertainty.csv")
        self.assertTrue((mc["mod_ci_pct"] < 1.0).all())
        self.assertTrue((mc["cal_ci_pct"] > 10.0).all())

    def test_no_hardcoded_local_drive_paths_in_scripts(self):
        pat = re.compile(r"""['"][eE]:[\\/]""")
        for p in (REPO_ROOT / "scripts").rglob("*.py"):
            txt = p.read_text(encoding="utf-8")
            self.assertIsNone(pat.search(txt), f"Hardcoded E: path left in {p}")

    def test_repo_sha256_checksums_standard_format(self):
        for manifest_name in ("CHECKSUMS.sha256", "CHECKSUMS_LOCAL_GPKG.sha256"):
            cs_path = REPO_ROOT / manifest_name
            self.assertTrue(cs_path.exists())
            lines = [ln for ln in cs_path.read_text(encoding="utf-8").splitlines() if ln.strip() and not ln.startswith("#")]
            self.assertGreater(len(lines), 0)
            for ln in lines:
                self.assertRegex(ln, r"^[0-9a-f]{64}  [^\s\\#]+$", f"Bad sha256sum line in {manifest_name}: {ln}")
                if manifest_name == "CHECKSUMS.sha256":
                    digest, rel = ln.split("  ", 1)
                    fpath = REPO_ROOT / rel
                    self.assertTrue(fpath.is_file(), f"Missing checksummed file: {rel}")
                    actual = hashlib.sha256(fpath.read_bytes()).hexdigest()
                    self.assertEqual(actual, digest, f"SHA-256 mismatch for {rel}")


if __name__ == "__main__":
    unittest.main()
