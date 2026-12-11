# Changelog

All notable changes to this fork of XLRisk are documented here.
Versions follow [Semantic Versioning](https://semver.org). The original XLRisk by
pyscripter has no version numbers; its last change (19 March 2025, "Fix #29") is
treated as version 1.0.0.

## [1.4.0] - Unreleased

Compatibility with models built in @RISK, and a one-page summary of every run.

### Changed
- **`RiskLogNorm` takes the mean and standard deviation of the variable**, like `RiskLognorm` in @RISK,
  in workbooks set up with this version. A model copied from @RISK used to give other results without
  any warning, because XLRisk read them as the parameters of ln(X). The new setting *Lognormal
  parameters* of the XLRisk sheet (row 15) chooses: `@RISK` (default of a new sheet) or `LN` (the
  parameters of ln(X), as before). An XLRisk sheet made before 1.4 has no such setting and keeps `LN`,
  so existing workbooks give the same results. A workbook without an XLRisk sheet follows @RISK.
  `RiskLognorm2` always takes the parameters of ln(X).

### Added
- Property functions of @RISK, written as extra arguments of any distribution, in any order and
  together with `RiskCorrmat` (up to five):
  - `RiskTruncate([min], [max])` limits the values. As in @RISK it works on the cumulative
    probability: the sample of the cell is mapped between the probabilities of the limits, so Latin
    Hypercube and the correlations are kept. Outside a simulation the cell shows the mean of the
    truncated distribution.
  - `RiskShift(amount)` adds an amount to every value; the limits of `RiskTruncate` apply to the
    shifted values, as in @RISK.
  - `RiskName("name")` names the input in the results sheet and the tornado charts, before the
    defined name and the row label.
  - `RiskStatic(value)` is the value the cell shows outside a simulation, instead of the mean.
- **Results summary**: every run makes the sheet *Risk Summary N* next to *Risk Results N*, one landscape
  page ready to print or to paste into a deck, with a row per output: mean, standard deviation, P5, P50,
  P95, the probability of a value below zero, a target with its goal (`>=` for a profit, `<=` for a
  cost), the probability of reaching the target and a GO or NO-GO decision against a required
  probability (90% by default, cell B5). The numbers are formulas over the results sheet, so a new target
  recalculates at once. The targets, goals and required probability carry over to the next run, also
  with *Overwrite previous results*. The results sheet links to it under the navigation links.
- Self tests of version 1.4 (`-Group "Version 1.4"`) and `tests/reference/properties_reference.py`,
  which prints their reference values with Python alone. Self tests of the results summary
  (`-Group "Results Summary"`). 247 in total.

### Notes
- Without property functions the samples are the same as in 1.3.0 for the same seed.
- Any text in the extra arguments that is not a property function gives `#VALUE!` (before, the
  argument had to be a number and text gave `#VALUE!` too).

## [1.3.0] - 2026-11-29

### Added
- **Scenarios in one run** (`RiskSimtable`), as in @RISK. `=RiskNormal(RiskSimtable({10, 20, 30}), 5)`
  uses the value of the scenario in place of the table. With `All` in the new cell *Scenario to run*
  of the XLRisk sheet, **Run** simulates every scenario one after the other; each gets its own
  results sheet, labelled "Scenario k of n". All the scenarios use the same seed, that is the same
  random numbers, so they differ only by the values of RiskSimtable. A number in the cell simulates
  that scenario alone. Compare Runs names each run with its scenario. Every RiskSimtable of the
  model must have the same number of values, given as a range or an array; otherwise nothing is
  simulated and the message says why.
- 8 distributions with the names of @RISK: `RiskStudent`, `RiskLogistic`, `RiskExtValue` (Gumbel, with
  the location and scale of @RISK), `RiskChiSq`, `RiskIntUniform`, `RiskGeomet`, `RiskNegbin`,
  `RiskHistogrm`. 26 in total. `RiskStudentT`, `RiskGeometric` and `RiskNegBinomial` are other names
  of the same functions.
- 8 statistics in cells: `RiskMedian`, `RiskMode`, `RiskVariance`, `RiskSkewness`, `RiskKurtosis`,
  `RiskStdErrOfMean`, `RiskTrials`, `RiskSample`.
- Optional setting *Overwrite previous results* (issue #32 of the original XLRisk): with TRUE the
  run reuses the latest "Risk Results N" sheet, emptied first, instead of adding a sheet. The sheet
  keeps its name, so the formulas of other sheets that refer to it keep working. The scenarios of a
  run with RiskSimtable are all kept.
- `build/selftest.ps1`: runs the self tests from a script, in a hidden Excel it starts and closes
  itself, and writes a CSV report. `-Group` runs the checks of one version, `-Retries` repeats the
  run when Excel stops answering, and it stops its own Excel when a dialog would wait for a click.
  For that the self tests have an entry point without message boxes
  (`XLRiskSelfTestsUnattended`) and the engine keeps its messages in a variable for them.
- `tests/reference/distributions_reference.py`: the reference values of the new checks, outside Excel.
- `tests/lint_vba.py`: static checks of the sources before a build (encoding, line endings, line
  continuations and the lists of Risk functions), with Python 3 alone.
- `examples/XLRisk_Escenarios.xlsx`: three demand scenarios in one run, with the exact result of each.
- `ROADMAP.md` and `CONTRIBUTING.md`.
- 116 new self tests (174 in total).

### Fixed
- **Excel crashed** when the add-in was used in a session where its ribbon had not loaded, as it
  happens when Excel is started from a script: `GetRibbon` reused a ribbon pointer that the file
  had saved from another session. The pointer is now stored with the id of the process and only
  used in that process. A likely cause of issues #22 and #27 of the original XLRisk
  (Excel crashes on Run), which were never reproduced.
- The distribution functions were declared `As Double` and returned an error value with invalid
  parameters, which raises error 13 inside VBA. In a cell Excel shows it as `#VALUE!`, but a call
  from VBA with `Worksheet.Evaluate`, as Swap Functions does, stopped Excel on some computers.
  They are declared `Variant` and return `#VALUE!` properly. `RiskNormal` and `RiskLogNorm` reject
  a deviation of zero or less (negative, for `RiskLogNorm`).
- `RiskPert` and `RiskTriang` accept the mode equal to the minimum or to the maximum (issue #38 of
  the original XLRisk); `RiskPert(5, 5, 5)` is a fixed value.
- `RiskCumul` detects more values than cumulative probabilities: the check compared a count with itself.
- The **Mode** row of the results sheet is a number. MODE.SNGL gave `#N/A` when no value repeats,
  which is always the case with continuous outputs. The mode is now estimated as the center of the
  densest 5% of the values, the same value as `RiskMode`.
- **Swap Functions** also replaces `RiskOutput` (by 0), `RiskSimtable` and the statistics functions
  (by their last result, or `NA()` when the cell has none). Before, they stayed in the formulas and
  gave `#NAME!` on a computer without XLRisk.
- The **About** box showed the version "1.00".
- `RiskPoisson` with a large mean took one Excel call per unit of the mean. From a mean of 31 the
  inverse distribution is found by bisection on the gamma distribution.
- With the Seed setting at 0 (a random seed, the default) every scenario of a run with RiskSimtable
  drew its own random numbers, so the scenarios also differed by chance. The run now draws one
  random seed and uses it for every scenario.
- A workbook set up before version 1.3 has no cell *Scenario to run*: it runs every scenario, as a
  new XLRisk sheet does, instead of the first one only.
- `RiskStudentT` and `RiskChiSq` return `#VALUE!` with less than 1 degree of freedom, where Excel's
  inverse functions stop.

### Changed
- The tornado charts and their tables name each input as @RISK does, instead of by its cell: the
  defined name of the cell, or else its row label (the nearest text to the left), with the column
  header when two inputs share a row label ("Ventas - 2027", also with years written as numbers).
  Without any text the address is kept. Row 2 of the results sheet still holds the address (or the
  defined name), which the statistics functions use to find the cell.
- New XLRisk sheets have two more settings: *Overwrite previous results* (FALSE) and *Scenario to
  run (RiskSimtable)* (All). Workbooks set up before keep working; the settings can be added by hand.

## [1.2.0] - 2026-11-25

### Added
- **Output Mean Tornado** (new section of every Risk Results sheet). For each output and input the
  iterations are sorted by the input and split in 10 groups of the same size; the bars go from the
  lowest to the highest mean of the output among the groups, measured from the overall mean, so
  the tornado reads in the units of the output (soles, dollars), like the "change in output mean"
  tornado of @RISK. A table next to each chart lists both means, the swing and an approximate share
  of the variance (correlation squared, rescaled to 100%). Inputs that do not change the output
  are left out.
- **Compare Runs** button: overlays the cumulative distribution of one output from every
  "Risk Results N" sheet on a new "Risk Compare" sheet, with mean, standard deviation, minimum,
  5th percentile, median, 95th percentile, maximum and probability below 0 of each run.
- **Swap Functions** button: replaces every Risk distribution function of the workbook by its
  expected value (only the function call, the rest of the formula stays), so the file can be sent
  to people without XLRisk. The original formulas are kept in a hidden "XLRisk Swap" sheet; the
  second press puts them back. Run explains what to do while the functions are swapped out.
- `RiskTriGen(bottom, mostLikely, top, [bottomPerc], [topPerc])`: triangular distribution given
  two percentiles (10% and 90% by default) and the most likely value, as in @RISK.
- Histograms in Excel 2013 and older: a column chart of the counts in 20 equal bins (also used
  if the Excel 2016 histogram chart fails).
- 27 new self tests (58 in total).

### Fixed
- A simulation that fails now says why. The original stopped without any message on errors, for
  example when an output of the XLRisk sheet showed `#NAME?`; that case now names the cell and
  how to fix it.
- `RiskDiscrete` accepts the values in any order: it sorts them together with their
  probabilities. Before, unordered values gave `#VALUE!`. It also rejects a negative first
  probability, which was not checked.
- `RiskBernoulli` and `RiskBinomial` show their exact expected value outside a simulation
  (`RiskBernoulli(0.15)` shows 0.15, not a rounded 0; `RiskBinomial(10, 0.15)` shows 1.5, not 2).

### Changed
- "Calculate data tables during simulation" is off in new XLRisk sheets. Data tables recalculate in
  every iteration and made simulations of models with sensitivity tables much slower. Existing
  workbooks keep their setting.
- The Excel 2016 histogram chart type is written as a number, so the add-in also compiles in
  older Excel.

## Also in 1.2.0 (developed as 1.2.0-beta.2)

### Changed
- **Faster simulations.** `Application.Calculate` recalculates every open workbook in every
  iteration. During a simulation XLRisk now suspends the recalculation of the sheets of the other
  open workbooks (`Worksheet.EnableCalculation`) and restores exactly those sheets at the end, also
  when the run fails or is stopped. Add a cell named `RecalcOtherWorkbooks` with the value `TRUE`
  in the XLRisk sheet to keep the previous behaviour.
- The status bar is refreshed, and Excel processes the Stop button, about four times per second
  instead of in every iteration.

### Added
- **Functions with the same names and arguments as in @RISK:**
  - `RiskOutput("Name")`: marks a cell as an output from its formula, as in
    `=RiskOutput("Profit") + C17 - C18`. Returns 0. The Add Output button keeps working; a cell
    registered both ways counts once.
  - `RiskMean`, `RiskStdDev`, `RiskMin`, `RiskMax`, `RiskPercentile` (and `RiskPtoX`),
    `RiskTarget` (and `RiskXtoP`): statistics of an output or input cell in the latest simulation,
    read from the most recent "Risk Results N" sheet, so they work after reopening the workbook.
    They return `#N/A` while a simulation runs and for cells without results.
  - `RiskPoisson(lambda)` and `RiskLognorm2(mu, sigma)` (same as XLRisk's `RiskLogNorm`).
- Self tests for all of the above (31 checks).
- `ClsSimulation.LoopSeconds`: seconds taken by the iterations of the last run. The self tests
  report it (INFO row) and check that the other workbooks recalculate again after a run.

## [1.1.0] - 2026-11-25

### Changed
- **Random number generator.** VBA `Rnd()`, a 24-bit linear congruential generator
  with a period of about 16.7 million, is replaced by MRG32k3a (L'Ecuyer, 1999):
  period of about 2^191, passes the TestU01 BigCrush battery, and gives identical
  results on 32-bit Excel, 64-bit Excel and Excel for the Mac. The new `Rng` module
  holds the generator.
- Because the generator changed, a workbook with a fixed Seed gives different
  numbers than in XLRisk 1.0. To reproduce 1.0 results, add a cell named
  `LegacyRnd` with the value `TRUE` in the XLRisk sheet.

### Fixed
- **Seed did not reproduce simulations.** The random samples were drawn before the
  generator was seeded, so the first run of a session and any run after a
  recalculation with Show Samples gave different numbers for the same Seed. The
  generator is now seeded before any sample is drawn.
- **Latin Hypercube shuffle was not uniform.** `Shuffle` rounded the random index
  with `CLng`, which gave the first and last positions half the probability of the
  others. It is now a standard Fisher-Yates shuffle. In tests the old shuffle did not
  create measurable correlation between independent inputs, but the permutation
  was biased.

### Added
- `XLRiskVersion()` worksheet function and `XLRISK_VERSION` constant.
- Self tests (`SelfTests` module, macro `XLRiskSelfTests`): reference values of the
  generator, uniformity, shuffle, and a full simulation of a model with known exact
  results, including reproducibility with a fixed Seed. See `tests/README.md`.
- `tests/reference/mrg32k3a_reference.py`: regenerates every reference value of the
  self tests outside Excel.
- `build/build.ps1` builds `dist/XLRisk.xlam` from `Source/` and writes its SHA-256
  checksum; `build/export.ps1` exports code edited in the VBA editor back to `Source/`.
- `.gitattributes` keeps the VBA files with Windows line endings.
- Spanish user manual, as an Excel workbook with a runnable example model
  (`docs/XLRisk_Manual_ES.xlsx`) and as Markdown (`docs/manual-es.md`), both generated by
  `docs/build_manual.py`.
- README rewritten: download link, install steps, quick start and function reference.
- `XLRisk.xlam` at the repository root is now the 1.1.0 build (not digitally signed).

### Documented
- `RiskLogNorm(mu, sigma)` takes the mean and standard deviation of ln(X), like `RiskLognorm2`
  in @RISK, not those of X. The manual shows how to convert them.
