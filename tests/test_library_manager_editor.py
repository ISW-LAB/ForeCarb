# SPDX-License-Identifier: MIT
"""Equation Library Manager table editor: adding, editing and saving records.

The editor is driven through its real Qt widgets on the offscreen platform.
"""
from __future__ import annotations

import copy
import json
import os
import subprocess
import sys
import shutil
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import QApplication, QMessageBox

import updater_app as updater

REPOSITORY_ROOT = Path(__file__).resolve().parents[1]
SECTIONS = ("TREE_BASE", "SHRUB_SPECIES", "DOMESTIC_SPECIES", "FOREIGN_SPECIES")
EQUATION = "Y=0.0545*(X**2*H)**0.8630+0.0155*(X**2*H)**0.9"


class LibraryManagerEditorTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.app = QApplication.instance() or QApplication([])
        cls.library = json.loads(
            (REPOSITORY_ROOT / "species_data.json").read_text(encoding="utf-8"))

    def setUp(self) -> None:
        self._language = updater._LANG
        updater._LANG = "ko"
        self.editor = updater.SpeciesEditor()
        self.editor.load(copy.deepcopy(self.library))
        self.envs = list(self.editor._env_list)

    def tearDown(self) -> None:
        updater._LANG = self._language
        self.editor.deleteLater()

    # ── helpers ───────────────────────────────────────────────────
    def table(self, env_index: int = 0, kind: str = "tree"):
        return self.editor.env_tables[(self.envs[env_index], kind)]

    def add(self, kind: str = "tree") -> int:
        """Add a species on the first site tab; return its row number."""
        self.editor.tabs.setCurrentIndex(0)
        self.editor._inner_tabs[self.envs[0]].setCurrentIndex(1 if kind == "shrub" else 0)
        self.editor.add_row()
        return self.table(0, kind).rowCount() - 1

    def choose_origin(self, table, row: int, label: str) -> None:
        """Pick a category through the real delegate, as a click would."""
        index = table.model().index(row, updater._COL_ORIGIN)
        delegate = self.editor._origin_delegate
        combo = delegate.createEditor(table.viewport(), None, index)
        delegate.setEditorData(combo, index)
        combo.setCurrentIndex(combo.findText(label))
        delegate.setModelData(combo, table.model(), index)
        combo.deleteLater()

    def build(self) -> dict:
        errors, data = self.editor.validate_and_build()
        self.assertEqual(errors, [])
        return data

    def find(self, table, name: str) -> int:
        for row in range(table.rowCount()):
            if updater._get_true_name(table.item(row, updater._COL_NAME)) == name:
                return row
        self.fail(f"{name} not in table")

    @staticmethod
    def editable(item) -> bool:
        return bool(item.flags() & Qt.ItemIsEditable)

    # ── unchanged library ─────────────────────────────────────────
    def test_untouched_library_round_trips(self) -> None:
        data = self.build()
        for key in SECTIONS + ("SPECIES_EN", "SPECIES_GROWTH_TIERS",
                               "ENVIRONMENT_GROWTH_FACTORS"):
            with self.subTest(key=key):
                self.assertEqual(data[key], self.library[key])
        self.assertFalse(self.editor.is_dirty())

    def test_existing_row_kinds_keep_their_locked_columns(self) -> None:
        t = self.table()
        core = self.find(t, next(iter(self.library["TREE_BASE"])))
        self.assertEqual(t.item(core, updater._COL_ORIGIN).text(), "핵심")
        self.assertFalse(self.editable(t.item(core, updater._COL_ORIGIN)))
        self.assertFalse(self.editable(t.item(core, updater._COL_EQ)))
        self.assertTrue(self.editable(t.item(core, updater._COL_A)))
        # Typing into a core category cell through the model is reverted.
        t.item(core, updater._COL_ORIGIN).setText("국외")
        self.assertEqual(t.item(core, updater._COL_ORIGIN).text(), "핵심")
        self.assertEqual(self.build()["TREE_BASE"], self.library["TREE_BASE"])

    # ── adding a species ──────────────────────────────────────────
    def test_new_species_is_an_editable_equation_row_without_category(self) -> None:
        row = self.add()
        for index in range(len(self.envs)):
            t = self.table(index)
            with self.subTest(env=self.envs[index]):
                self.assertEqual(t.item(row, updater._COL_ORIGIN).text(), "")
                self.assertTrue(self.editable(t.item(row, updater._COL_ORIGIN)))
                for column in updater._COL_EQ_FIELDS + (updater._COL_NAME, updater._COL_TIER):
                    self.assertTrue(self.editable(t.item(row, column)), column)
                for column in updater._COL_CORE_ONLY:
                    self.assertFalse(self.editable(t.item(row, column)), column)
        self.assertTrue(self.editor.is_dirty())

    def test_save_is_blocked_until_a_category_is_chosen(self) -> None:
        row = self.add()
        self.table().item(row, updater._COL_EQ).setText("Y=0.1*X**2.5")
        errors, data = self.editor.validate_and_build()
        self.assertIsNone(data)
        self.assertEqual(len(errors), 1)          # reported once, not per site
        self.assertIn("구분", errors[0])

    def test_category_choice_decides_the_section_on_every_site(self) -> None:
        for label, section, other in (("국내", "DOMESTIC_SPECIES", "FOREIGN_SPECIES"),
                                      ("국외", "FOREIGN_SPECIES", "DOMESTIC_SPECIES")):
            with self.subTest(label=label):
                self.setUp()
                row = self.add()
                t = self.table()
                t.item(row, updater._COL_NAME).setText("시험나무")
                t.item(row, updater._COL_EQ).setText("Y=0.1*X**2.5")
                self.choose_origin(self.table(1), row, label)   # chosen on another site tab
                for index in range(len(self.envs)):
                    self.assertEqual(
                        self.table(index).item(row, updater._COL_ORIGIN).text(), label)
                data = self.build()
                self.assertEqual(list(data[section]["시험나무"]["by_env"]), self.envs)
                self.assertNotIn("시험나무", data[other])
                self.assertEqual(data["SPECIES_GROWTH_TIERS"]["시험나무"],
                                 {env: 1 for env in self.envs})
                for key in ("TREE_BASE", "SHRUB_SPECIES", other):
                    self.assertEqual(data[key], self.library[key])

    def test_new_species_values_fill_the_other_sites_unless_edited_there(self) -> None:
        row = self.add()
        t0, t1, t2 = (self.table(i) for i in range(3))
        t0.item(row, updater._COL_NAME).setText("시험나무")
        t1.item(row, updater._COL_DMAX).setText("40")           # site-specific value
        t0.item(row, updater._COL_EQ).setText(EQUATION)
        t0.item(row, updater._COL_V2).setText("수고 H (m)")
        t0.item(row, updater._COL_DMIN).setText("5")
        t0.item(row, updater._COL_DMAX).setText("30")
        t0.item(row, updater._COL_SCI).setText("Testus arborea")
        t2.item(row, updater._COL_TIER).setText("3")
        self.choose_origin(t0, row, "국외")
        data = self.build()
        by_env = data["FOREIGN_SPECIES"]["시험나무"]["by_env"]
        self.assertEqual([by_env[e]["equation"] for e in self.envs], [EQUATION] * 3)
        self.assertEqual([by_env[e]["range"] for e in self.envs], [[5, 30], [5, 40], [5, 30]])
        self.assertEqual(by_env[self.envs[2]]["var2"]["label"], "수고 H (m)")
        self.assertEqual(data["SPECIES_EN"]["시험나무"], "Testus arborea")
        self.assertEqual(list(data["SPECIES_GROWTH_TIERS"]["시험나무"].values()), [1, 1, 3])

    def test_edits_to_existing_species_stay_on_their_site(self) -> None:
        name = next(iter(self.library["FOREIGN_SPECIES"]))
        kind = updater._classify_kind(
            name, self.library["FOREIGN_SPECIES"][name]["by_env"][self.envs[0]]["var1"])
        t = self.table(0, kind)
        row = self.find(t, name)
        t.item(row, updater._COL_DMIN).setText("1")
        t.item(row, updater._COL_DMAX).setText("77")
        by_env = self.build()["FOREIGN_SPECIES"][name]["by_env"]
        original = self.library["FOREIGN_SPECIES"][name]["by_env"]
        self.assertEqual(by_env[self.envs[0]]["range"], [1, 77])
        self.assertEqual(by_env[self.envs[1]], original[self.envs[1]])
        self.assertEqual(by_env[self.envs[2]], original[self.envs[2]])

    def test_shrub_tab_species_returns_to_the_shrub_table_after_reload(self) -> None:
        row = self.add("shrub")
        t = self.table(0, "shrub")
        self.assertEqual(t.item(row, updater._COL_V1).text(), "RCD (cm)")
        t.item(row, updater._COL_NAME).setText("시험관목")
        t.item(row, updater._COL_EQ).setText("Y=0.05*X**2.1")
        self.choose_origin(t, row, "국내")
        data = self.build()
        self.editor.load(json.loads(json.dumps(data)))
        self.find(self.table(1, "shrub"), "시험관목")
        self.assertEqual(self.build()["DOMESTIC_SPECIES"], data["DOMESTIC_SPECIES"])

    def test_saved_library_reloads_unchanged_and_new_rows_keep_their_category(self) -> None:
        row = self.add()
        t = self.table()
        t.item(row, updater._COL_NAME).setText("시험나무")
        t.item(row, updater._COL_EQ).setText("Y=0.1*X**2.5")
        self.choose_origin(t, row, "국외")
        data = self.build()
        self.editor.load(json.loads(json.dumps(data)))
        again = self.build()
        self.assertEqual(json.dumps(again, ensure_ascii=False),
                         json.dumps(data, ensure_ascii=False))
        t = self.table(2)
        self.assertEqual(t.item(self.find(t, "시험나무"), updater._COL_ORIGIN).text(), "국외")

    def test_two_added_species_get_distinct_names_and_stay_independent(self) -> None:
        first, second = self.add(), self.add()
        t = self.table()
        names = [t.item(r, updater._COL_NAME).text() for r in (first, second)]
        self.assertEqual(len(set(names)), 2)
        t.item(first, updater._COL_EQ).setText("Y=0.1*X**2.5")
        self.assertEqual(self.table(1).item(first, updater._COL_EQ).text(), "Y=0.1*X**2.5")
        self.assertEqual(self.table(1).item(second, updater._COL_EQ).text(), "")

    # ── validation ────────────────────────────────────────────────
    def test_invalid_new_equations_are_rejected(self) -> None:
        cases = (
            ("", None),                                   # empty
            ("0.1*X**2.5", None),                         # no 'Y='
            ("Y=0.1*X**", None),                          # syntax
            ("Y=__import__('os').system('x')", None),     # not on the allowlist
            ("Y=0.1*(X**2*H)**0.9", None),                # H without a second variable
            ("Y=0.1*X**2.5", ("30", "5")),                # min > max
            ("Y=0.1*X**2.5", ("abc", "5")),               # not a number
        )
        for equation, limits in cases:
            with self.subTest(equation=equation, limits=limits):
                self.setUp()
                row = self.add()
                t = self.table()
                t.item(row, updater._COL_EQ).setText(equation)
                if limits:
                    t.item(row, updater._COL_DMIN).setText(limits[0])
                    t.item(row, updater._COL_DMAX).setText(limits[1])
                self.choose_origin(t, row, "국내")
                errors, data = self.editor.validate_and_build()
                self.assertIsNone(data)
                self.assertTrue(errors)

    def test_blank_or_invalid_tier_is_rejected(self) -> None:
        row = self.add()
        t = self.table()
        t.item(row, updater._COL_EQ).setText("Y=0.1*X**2.5")
        self.choose_origin(t, row, "국내")
        t.item(row, updater._COL_TIER).setText("4")
        errors, data = self.editor.validate_and_build()
        self.assertIsNone(data)
        self.assertTrue(errors)

    # ── names ─────────────────────────────────────────────────────
    def test_name_clash_is_reported_and_never_alters_the_other_species(self) -> None:
        existing = next(iter(self.library["TREE_BASE"]))
        row = self.add()
        t = self.table()
        t.item(row, updater._COL_EQ).setText("Y=0.1*X**2.5")
        self.choose_origin(t, row, "국내")
        t.item(row, updater._COL_NAME).setText(existing)
        errors, data = self.editor.validate_and_build()
        self.assertIsNone(data)
        self.assertTrue(any("중복" in e for e in errors))
        t.item(row, updater._COL_NAME).setText("시험나무")       # rename away again
        data = self.build()
        self.assertEqual(data["TREE_BASE"], self.library["TREE_BASE"])
        self.assertEqual(list(data["DOMESTIC_SPECIES"]["시험나무"]["by_env"]), self.envs)

    def test_same_name_in_tree_and_shrub_tables_is_rejected(self) -> None:
        shrub_name = next(iter(self.library["SHRUB_SPECIES"]))
        row = self.add("tree")
        t = self.table()
        t.item(row, updater._COL_NAME).setText(shrub_name)
        t.item(row, updater._COL_EQ).setText("Y=0.1*X**2.5")
        self.choose_origin(t, row, "국내")
        errors, data = self.editor.validate_and_build()
        self.assertIsNone(data)
        self.assertTrue(errors)

    def test_renaming_an_existing_species_applies_to_every_site(self) -> None:
        old = next(iter(self.library["TREE_BASE"]))
        t = self.table(1)
        t.item(self.find(t, old), updater._COL_NAME).setText("개명수종")
        data = self.build()
        self.assertNotIn(old, data["TREE_BASE"])
        self.assertEqual(data["TREE_BASE"]["개명수종"], self.library["TREE_BASE"][old])
        self.assertEqual(list(data["TREE_BASE"]), ["개명수종"] + list(self.library["TREE_BASE"])[1:])

    def test_empty_name_is_rejected(self) -> None:
        row = self.add()
        t = self.table()
        t.item(row, updater._COL_EQ).setText("Y=0.1*X**2.5")
        self.choose_origin(t, row, "국내")
        t.item(row, updater._COL_NAME).setText("  ")
        errors, data = self.editor.validate_and_build()
        self.assertIsNone(data)
        self.assertTrue(errors)

    # ── category of existing equation records ─────────────────────
    def test_existing_equation_record_can_change_category(self) -> None:
        name = next(iter(self.library["FOREIGN_SPECIES"]))
        kind = updater._classify_kind(
            name, self.library["FOREIGN_SPECIES"][name]["by_env"][self.envs[0]]["var1"])
        t = self.table(0, kind)
        self.choose_origin(t, self.find(t, name), "국내")
        data = self.build()
        self.assertNotIn(name, data["FOREIGN_SPECIES"])
        self.assertEqual(data["DOMESTIC_SPECIES"][name], self.library["FOREIGN_SPECIES"][name])

    def test_closing_the_category_list_without_a_choice_keeps_it_blank(self) -> None:
        row = self.add()
        t = self.table()
        index = t.model().index(row, updater._COL_ORIGIN)
        delegate = self.editor._origin_delegate
        combo = delegate.createEditor(t.viewport(), None, index)
        delegate.setEditorData(combo, index)
        self.assertEqual(combo.currentIndex(), -1)
        delegate.setModelData(combo, t.model(), index)
        combo.deleteLater()
        self.assertEqual(t.item(row, updater._COL_ORIGIN).text(), "")
        self.assertEqual(self.editor._row_kind(t, row), updater._ROW_UNSET)

    # ── deleting ──────────────────────────────────────────────────
    def test_deleting_a_new_species_removes_only_it(self) -> None:
        existing = next(iter(self.library["TREE_BASE"]))
        row = self.add()
        t = self.table()
        t.item(row, updater._COL_NAME).setText(existing)        # same name as a core species
        t.clearSelection()
        t.selectRow(row)
        with patch.object(QMessageBox, "question", return_value=QMessageBox.Yes):
            self.editor.delete_selected()
        data = self.build()
        for key in SECTIONS:
            self.assertEqual(data[key], self.library[key])

    def test_deleting_an_existing_species_removes_it_from_every_site(self) -> None:
        name = next(iter(self.library["TREE_BASE"]))
        self.editor.tabs.setCurrentIndex(2)
        t = self.table(2)
        t.clearSelection()
        t.selectRow(self.find(t, name))
        with patch.object(QMessageBox, "question", return_value=QMessageBox.Yes):
            self.editor.delete_selected()
        data = self.build()
        self.assertNotIn(name, data["TREE_BASE"])
        self.assertNotIn(name, data["SPECIES_GROWTH_TIERS"])
        self.assertEqual(len(data["TREE_BASE"]), len(self.library["TREE_BASE"]) - 1)

    # ── language switch ───────────────────────────────────────────
    def test_language_switch_keeps_new_rows_and_their_links(self) -> None:
        row = self.add()
        t = self.table()
        t.item(row, updater._COL_NAME).setText("시험나무")
        self.table(1).item(row, updater._COL_DMAX).setText("40")
        snapshot = self.editor.snapshot()

        updater._LANG = "en"
        english = updater.SpeciesEditor()
        try:
            english.restore(snapshot)
            self.editor, previous = english, self.editor
            previous.deleteLater()
            t = self.table()
            self.assertEqual(t.item(row, updater._COL_ORIGIN).text(), "")
            core = self.find(t, next(iter(self.library["TREE_BASE"])))
            self.assertEqual(t.item(core, updater._COL_ORIGIN).text(), "Core")
            t.item(row, updater._COL_EQ).setText("Y=0.1*X**2.5")
            t.item(row, updater._COL_DMIN).setText("5")
            t.item(row, updater._COL_DMAX).setText("30")
            self.choose_origin(t, row, "International")
            self.assertEqual(self.table(2).item(row, updater._COL_ORIGIN).text(),
                             "International")
            data = self.build()
        finally:
            updater._LANG = "ko"
        by_env = data["FOREIGN_SPECIES"]["시험나무"]["by_env"]
        self.assertEqual([by_env[e]["range"] for e in self.envs], [[5, 30], [5, 40], [5, 30]])
        for key in ("TREE_BASE", "SHRUB_SPECIES", "DOMESTIC_SPECIES"):
            self.assertEqual(data[key], self.library[key])

    # ── the assessment application reads the result ───────────────
    def test_assessment_application_loads_a_library_with_added_species(self) -> None:
        row = self.add()
        t = self.table()
        t.item(row, updater._COL_NAME).setText("시험나무")
        t.item(row, updater._COL_EQ).setText(EQUATION)
        t.item(row, updater._COL_V2).setText("수고 H (m)")
        self.choose_origin(t, row, "국외")
        srow = self.add("shrub")
        s = self.table(0, "shrub")
        s.item(srow, updater._COL_NAME).setText("시험관목")
        s.item(srow, updater._COL_EQ).setText("Y=0.05*X**2.1")
        self.choose_origin(s, srow, "국내")
        data = self.build()

        script = (
            "import json\n"
            "from carbon_calculator import data2, species_library as sl\n"
            "tree = data2.FOREIGN_SPECIES['시험나무']\n"
            "shrub = data2.DOMESTIC_SPECIES['시험관목']\n"
            "records = sl.all_records()\n"
            "print(json.dumps({'equation': tree.equation, 'var2': tree.var2_label,\n"
            "    'tree_kind': records['시험나무'].kind, 'shrub_kind': records['시험관목'].kind,\n"
            "    'total': len(records)}))\n"
        )
        with TemporaryDirectory() as temporary:
            root = Path(temporary)
            shutil.copytree(REPOSITORY_ROOT / "carbon_calculator", root / "carbon_calculator",
                            ignore=shutil.ignore_patterns("__pycache__"))
            shutil.copy2(REPOSITORY_ROOT / "translations_ko_en.json", root)
            (root / "species_data.json").write_text(
                json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
            (root / "probe.py").write_text(script, encoding="utf-8")
            env = dict(os.environ, PYTHONIOENCODING="utf-8", QT_QPA_PLATFORM="offscreen")
            result = subprocess.run([sys.executable, "probe.py"], cwd=root, env=env,
                                    capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(result.returncode, 0, result.stderr)
        loaded = json.loads(result.stdout.strip().splitlines()[-1])
        self.assertEqual(loaded["equation"], EQUATION)
        self.assertEqual(loaded["var2"], "수고 H (m)")
        self.assertEqual(loaded["tree_kind"], "tree")
        self.assertEqual(loaded["shrub_kind"], "shrub")
        total = sum(len(self.library[key]) for key in SECTIONS)
        self.assertEqual(loaded["total"], total + 2)


if __name__ == "__main__":
    unittest.main()
