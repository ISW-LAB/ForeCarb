# FORECAST-SW v1.1 build verification

Build and artifact verification: 2026-12-09 (Asia/Seoul), v1.1 rebuild from
the source of the tag `v1.1`.
Test suite re-verified: 2026-12-07 (Asia/Seoul), Python 3.10.9, Windows 11,
v1.1 source; run again on 2026-12-09 with Python 3.11.16 in the build
environment.

The 103-test suite passed. `python reproduce_examples.py --out <directory>`
reproduced all four bundled sites (Profiles 1–3 and the survival-adjusted Profile 1).
The checked-in Profile 1 XLSX was regenerated with the clarified audit label;
all numeric cells match the previous report. The equation library SHA-256 remains
`3a59adaa780d8f7e03c1400e18f45433edb5afb8968b79c746129b30c6a9e2d7`.

The 2026-12-07 validation used PyQt5 5.15.11, NumPy 2.2.6, Matplotlib 3.10.9 and openpyxl 3.1.5.
Qt ran off screen with the GPU renderer mocked by the existing tests.
For the local virtual environment in a non-ASCII Windows directory,
`QT_QPA_PLATFORM_PLUGIN_PATH` was set explicitly to PyQt5's `Qt5/plugins/platforms`
directory. This is a validation-environment setting; calculation code is unchanged.

The executable and installer checks below describe the v1.1 rebuild of 2026-12-09.
The executables and the installer were built from the source at commit `5c6d172`.
The tag `v1.1`, the source cited in the revised manuscript, was moved on
2026-12-09 from commit `03e8d9c` to the commit that holds this document. It
contains the same program code, equation library and build scripts as commit
`5c6d172`; the documentation was updated after the build. Compared with the tag
as first published on 2026-12-08, the only code change is in the Equation Library
Manager (`updater_app.py`: a species added in the Manager is an equation record
whose category the user chooses) and its tests; the code of the Assessment
Application and the equation library are unchanged. The installer replaces the
one of 2026-12-08 and is attached to the
[GitHub Release of that tag](https://github.com/ISW-LAB/ForeCarb/releases/tag/v1.1).
If the code or the equation library changes, rebuild the executables and the
installer and replace the checksums below before distributing binaries.

The v1.1 source suite also checks the category and whole-site annotations for records held at the upper fitted limit.
Figure 5 (3D stands of Profile 1) was rendered from the application with
PyVista off screen. Figure 6 contains values read from the regenerated
workbooks of Profiles 1–3.

## Environment (v1.1 build)

- Windows NT 10.0.26100, 64 bit
- Python 3.11.16
- PyInstaller 6.22.2
- Inno Setup 6.7.3
- Release dependencies from `requirements.txt` (PyQt5 5.15.11, NumPy 2.4.6,
  Matplotlib 3.11.1, openpyxl 3.1.5, VTK 9.6.2, PyVista 0.48.4)

## Checks performed

1. `python -m unittest discover -s tests -v`: 103 tests passed, including the
   English coverage of both UIs (the assessment app and the Equation Library
   Manager, which carries its own translation table), the
   shared-centimeter DBH/RCD contract, legacy shrub-equation equivalence,
   combined planting-area boundary and over-limit cases, area-normalized
   carbon density, normalized-density values exported to XLSX, the unified
   77-record species library (growth-form assignment from the predictor
   variable, 30-year projections for 22 records with stored increments plus
   55 records with explicit 2% annual assumptions, and a finite diameter-basis
   curve for every record), and
   site-category resolution (every species stores one record per category with
   no category-independent base, published per-category equations for
   *Pinus densiflora*, and nine growth factors — three site categories × growth
   tiers 1–3, chosen by each species' tier — that scale annual increments (or the
   2% assumed rate) on top of the selected record without moving year-0 stock,
   with legacy six-factor files mapped to tiers 1 and 2).
   Optional site latitude/longitude is validated and round-trips through the
   data workbook.
   Additional checks cover graph/3D/inspection carbon parity, auxiliary-variable
   fingerprint changes, nine tabs, the shared year slider, fixed diameter
   contributions, recalculation, playback at year 30, and clearing results.
   The UI test uses real Qt controls and Matplotlib with the GPU renderer mocked.
   Updater output-name validation and custom EXE copying in onefile/onedir modes
   are tested with the PyInstaller subprocess mocked.
   The Manager's table editor is tested through its Qt widgets: adding a species
   as an equation record, choosing its category, values carried to the other
   site categories, renaming, deleting, input validation, the language switch,
   and loading the saved library in the assessment application.
   The count above is checked by the suite itself: the test
   `test_build_verification_records_the_current_suite_size` discovers the tests
   at run time and fails if this document and the suite disagree, so adding or
   removing a test requires updating this line in the same change.
2. `python build_exe.py --onedir`: completed successfully.
3. `FORECAST-SW.exe` (built copy in `dist`): English-interface startup smoke
   test passed with no Python on the `PATH`.
4. `python build_updater.py`: completed successfully.
5. `FORECAST-SW-Equation-Library-Manager.exe` (built copy in `dist`): startup
   smoke test passed with no Python on the `PATH`.
6. `installer.iss`: compiled successfully with Inno Setup.
7. Windows product-version metadata: version 1.1 confirmed for the Assessment
   Application, Equation Library Manager, and installer.
8. `FORECAST-SW_Setup_1.1.exe`: the file downloaded from the GitHub Release has
   the SHA-256 given below. Silent per-user installation and uninstallation
   passed for the installer of 2026-12-08 and were not repeated for the rebuild.

## Locally reproduced artifacts

| Artifact | Bytes | SHA-256 |
|---|---:|---|
| `dist/FORECAST-SW/FORECAST-SW.exe` | 13,336,924 | `06A42BD61D8246C270D970520A71FA64FADBDC4985C974E56302B17C308D988D` |
| `dist/FORECAST-SW-Equation-Library-Manager.exe` | 47,896,748 | `E314298F4D3158EA99AC6C279C477F499DFC9BD992AB351255BFC8CC61DC5D58` |
| `installer_output/FORECAST-SW_Setup_1.1.exe` | 150,776,570 | `BA6CBA8ADF5AD1113B8AD07747308AE4375742F9FED57C641CEE48B13561E083` |

The executables and the installer are local build outputs and are not tracked in
Git; the installer is distributed as an asset of the GitHub Release named above,
together with `SHA256SUMS.txt`. The installer is not Authenticode-signed; users
should compare the SHA-256 of the downloaded file with the value in this table.
