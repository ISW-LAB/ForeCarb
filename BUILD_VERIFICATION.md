# FORECAST-SW v1.1 build verification

Build and artifact verification: 2026-12-08 (Asia/Seoul), v1.1 build from the
source of the tag `manuscript-20261207`.
Test suite re-verified: 2026-12-07 (Asia/Seoul), Python 3.10.9, Windows 11,
v1.1 source snapshot `manuscript-20261207`; run again on 2026-12-08 with
Python 3.11.16 in the build environment.

The 81-test suite passed. `python reproduce_examples.py --out <directory>`
reproduced all four bundled sites (Profiles 1–3 and the survival-adjusted Profile 1).
The checked-in Profile 1 XLSX was regenerated with the clarified audit label;
all numeric cells match the previous report. The equation library SHA-256 remains
`3a59adaa780d8f7e03c1400e18f45433edb5afb8968b79c746129b30c6a9e2d7`.

The 2026-12-07 validation used PyQt5 5.15.11, NumPy 2.2.6, Matplotlib 3.10.9 and openpyxl 3.1.5.
Qt ran off screen with the GPU renderer mocked by the existing tests.
For the local virtual environment in a non-ASCII Windows directory,
`QT_QPA_PLATFORM_PLUGIN_PATH` was set explicitly to PyQt5's `Qt5/plugins/platforms`
directory. This is a validation-environment setting; calculation code is unchanged.

The executable and installer checks below describe the v1.1 build of 2026-12-08.
The executables and the installer were built from a clean clone of the source of
7 December 2026. The tag `manuscript-20261207`, the source cited in the revised
manuscript, contains the same program code, equation library and build scripts;
the documentation and the CI workflow were updated after the build. The installer is
attached to the [GitHub Release of that tag](https://github.com/ISW-LAB/ForeCarb/releases/tag/manuscript-20261207).
If the code or the equation library changes, rebuild the executables and the
installer and replace the checksums below before distributing binaries.

The v1.1 source suite also checks the category and whole-site annotations for records held at the upper fitted limit.
Figure 5 (3D stands of Profile 1) was rendered from the application with
PyVista off screen. Figure 6 contains values read from the regenerated
workbooks of Profiles 1–3. The November source is tagged `v1.1`; the final manuscript source uses
`manuscript-20261207`. Binaries were built for `manuscript-20261207` only.

## Environment (v1.1 build)

- Windows NT 10.0.26100, 64 bit
- Python 3.11.16
- PyInstaller 6.22.2
- Inno Setup 6.7.3
- Release dependencies from `requirements.txt` (PyQt5 5.15.11, NumPy 2.4.6,
  Matplotlib 3.11.1, openpyxl 3.1.5, VTK 9.6.2, PyVista 0.48.4)

## Checks performed

1. `python -m unittest discover -s tests -v`: 81 tests passed, including the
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
   The count above is checked by the suite itself: the test
   `test_build_verification_records_the_current_suite_size` discovers the tests
   at run time and fails if this document and the suite disagree, so adding or
   removing a test requires updating this line in the same change.
2. `python build_exe.py --onedir`: completed successfully.
3. `FORECAST-SW.exe` (installed copy): English-interface startup smoke test
   passed with no Python on the `PATH`.
4. `python build_updater.py`: completed successfully.
5. `FORECAST-SW-Equation-Library-Manager.exe` (installed copy): startup smoke
   test passed with no Python on the `PATH`.
6. `installer.iss`: compiled successfully with Inno Setup.
7. Windows product-version metadata: version 1.1 confirmed for the Assessment
   Application, Equation Library Manager, and installer.
8. `FORECAST-SW_Setup_1.1.exe`: silent per-user installation and uninstallation
   passed; the installed `species_data.json` has the SHA-256 given above.

## Locally reproduced artifacts

| Artifact | Bytes | SHA-256 |
|---|---:|---|
| `dist/FORECAST-SW/FORECAST-SW.exe` | 13,336,924 | `30DFA86A90A96DC752824319ADF3D37BB5B7E87780D535344DB7675D8CB5D606` |
| `dist/FORECAST-SW-Equation-Library-Manager.exe` | 47,887,625 | `CAB8445527769C009894FB0316D671F0F503E703380B5579C11ACAD417775FCB` |
| `installer_output/FORECAST-SW_Setup_1.1.exe` | 150,764,104 | `9FA1D1D072AB1EA90967F6AB65ED9CEDDC5AE3B24213ECFAD426375D3ADBA7F6` |

The executables and the installer are local build outputs and are not tracked in
Git; the installer is distributed as an asset of the GitHub Release named above,
together with `SHA256SUMS.txt`. The installer is not Authenticode-signed; users
should compare the SHA-256 of the downloaded file with the value in this table.
