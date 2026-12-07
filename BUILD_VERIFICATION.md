# FORECAST-SW v1.1 build verification

Build and artifact verification: 2026-09-07 (Asia/Seoul), v1.0 build
Test suite re-verified: 2026-12-07 (Asia/Seoul), Python 3.10.9, Windows 11,
v1.1 source snapshot `manuscript-20261207`.

The 81-test suite passed. `python reproduce_examples.py --out <directory>`
reproduced all four bundled sites (Profiles 1–3 and the survival-adjusted Profile 1).
The checked-in Profile 1 XLSX was regenerated with the clarified audit label;
all numeric cells match the previous report. The equation library SHA-256 remains
`3a59adaa780d8f7e03c1400e18f45433edb5afb8968b79c746129b30c6a9e2d7`.

Validation used PyQt5 5.15.11, NumPy 2.2.6, Matplotlib 3.10.9 and openpyxl 3.1.5.
Qt ran off screen with the GPU renderer mocked by the existing tests.
For the local virtual environment in a non-ASCII Windows directory,
`QT_QPA_PLATFORM_PLUGIN_PATH` was set explicitly to PyQt5's `Qt5/plugins/platforms`
directory. This is a validation-environment setting; calculation code is unchanged.

The executable and installer checks below describe the v1.0 build; they have
not been repeated for v1.1. Rebuild the executables and the installer from the
exact source commit cited in the revised manuscript and replace the checksums below before distributing binaries.

The v1.1 source suite also checks the category and whole-site annotations for records held at the upper fitted limit.
Figure 5 (3D stands of Profile 1) was rendered from the application with
PyVista off screen. Figure 6 contains values read from the regenerated
workbooks of Profiles 1–3. The November source is tagged `v1.1`; the final manuscript source uses
`manuscript-20261207`. No binaries were built for either source snapshot.

## Environment (historical v1.0 build)

- Windows NT 10.0.26100, 64 bit
- Python 3.11.16
- PyInstaller 6.22.2
- Inno Setup 6.7.3
- Release dependencies from `requirements.txt`

## Checks performed (source suite current; binary checks historical)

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
3. `dist/FORECAST-SW/FORECAST-SW.exe`: English-interface startup smoke test
   passed.
4. `python build_updater.py`: completed successfully.
5. `dist/FORECAST-SW-Equation-Library-Manager.exe`: startup smoke test passed.
6. `installer.iss`: compiled successfully with Inno Setup.
7. Windows product-version metadata: version 1.0 confirmed for the Assessment
   Application, Equation Library Manager, and installer.

## Locally reproduced artifacts

| Artifact | Bytes | SHA-256 |
|---|---:|---|
| `dist/FORECAST-SW/FORECAST-SW.exe` | 13,194,908 | `D9FA13BA0C5E4E81803571524C7EBC8113B1144707850EFAA7A9C9AB554DFD2A` |
| `dist/FORECAST-SW-Equation-Library-Manager.exe` | 47,777,416 | `2BF4DEDD8F3C65BF097C06B310303F6339A28489D4567D48FFBC3010B9D1A409` |
| `installer_output/FORECAST-SW_Setup_1.0.exe` | 150,503,898 | `FC1B6AC150F61CC92C86F8F3CB75BBF33BA814CED396910ECF25471B854F6649` |

The executable and installer are reproducible local build outputs and are not
tracked in Git. The installer is not Authenticode-signed; users should verify
the release source tag and locally generated checksum when reproducing it.
