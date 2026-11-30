# XLRisk self tests

The self tests live inside the add-in (module `Source/SelfTests.bas`), so they run
in the same Excel where XLRisk is used.

## Run

1. Load the add-in you want to test (for example `dist\XLRisk.xlam`).
2. Press **Alt+F8**, type `XLRisk.xlam!XLRiskSelfTests` in "Macro name" and press **Run**.
3. A new workbook lists every check with PASS or FAIL, and a message gives the total.
   Nothing is saved. A full run takes several minutes.

### From a script

`build\selftest.ps1` does the same without opening Excel by hand: it starts a hidden Excel,
loads the add-in, runs the checks and writes every one to a CSV report. The Excel you have
open is not touched, and the add-in is not registered.

```powershell
powershell -ExecutionPolicy Bypass -File build\selftest.ps1 -Addin dist\XLRisk.xlam
powershell -ExecutionPolicy Bypass -File build\selftest.ps1 -Addin dist\XLRisk.xlam -Group "Version 1.3" -Retries 2
```

The exit code is 0 when everything passed. While working on one version, `-Group` runs only its
checks: `Generator`, `Latin Hypercube`, `Simulation`, `Version 1.2` or `Version 1.3`. If Excel
stops answering, `-Retries` repeats the run; the script always closes the Excel it started.

## Before a build

`python tests/lint_vba.py` checks the sources without Excel: Windows-1252 text with CRLF line
endings, every line continuation with its ` _`, and that every name in the lists of Risk functions
is a public function. A missing ` _` is a syntax error that leaves its whole module uncompiled,
and the import into Excel does not report it.

## What is checked

| Group | Check | Why |
| --- | --- | --- |
| Generator | Three published MRG32k3a values (six seeds 12345) | The generator is implemented exactly |
| Generator | Three values after `RngSeed 12345`; same seed gives the same 1,000 numbers | Seeding is deterministic |
| Generator | Mean, variance, lag-1 autocorrelation and chi-square of 200,000 uniforms | Basic statistical quality |
| Latin Hypercube | Shuffle keeps every value; chi-square of the final position of one value | The shuffle is an unbiased permutation |
| Simulation | Price x quantity model: mean profit 28,850 and probability of loss 35% (exact values) | A full simulation gives correct results |
| Simulation | `RiskNormal(100, 15)`: mean and standard deviation | Continuous distributions |
| Simulation | Correlation induced by `RiskCorrmat`, target 0.7 | Iman-Conover correlation |
| Simulation | Two runs with the same Seed give identical results | Reproducibility |
| Version 1.2 | `RiskDiscrete` in any order, `RiskBernoulli`, `RiskTriGen`, histogram for Excel 2013, Output Mean Tornado, Compare Runs, Swap Functions | The features of 1.2 |
| Version 1.3 | Poisson and negative binomial quantiles against the reference values | The inverse distributions are exact |
| Version 1.3 | The 8 new distributions: expected value, then mean, variance or share in a simulation of 5,000 iterations | The distributions are the ones they claim to be |
| Version 1.3 | `RiskPert` and `RiskTriang` with the mode at an end; `RiskCumul` and the other invalid parameters give an error value | Issue #38, and a VBA error that crashed Excel |
| Version 1.3 | Mode of the results sheet; the 8 statistics in cells against the simulated values | The statistics read the results correctly |
| Version 1.3 | `RiskSimtable`: one simulation per scenario, same random numbers, labels, errors reported; overwrite of the results sheet; Swap Functions with `RiskOutput`, `RiskSimtable` and statistics; About box | The features of 1.3 |

Simulation checks use 5,000 iterations (500 for the scenarios) and a tolerance of about 3 standard
errors.

## Reference values outside Excel

```bash
python tests/reference/mrg32k3a_reference.py
python tests/reference/distributions_reference.py
```

The first re-implements the exact arithmetic of `Rng.bas` and the shuffle of `Math.bas`, prints
every reference value used by the generator and shuffle checks and runs the same statistical
checks. The second prints the cumulative probabilities and the quantiles of the Poisson and the
negative binomial distributions and the exact moments of the models simulated by the version 1.3
checks. Both need Python 3 alone.
