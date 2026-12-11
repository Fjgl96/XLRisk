# Roadmap

What this fork has and what it is missing, to become the free alternative to a commercial Monte Carlo
add-in. The list comes from comparing the code with the practical feature set of @RISK and from the open
issues of the original XLRisk. Completed items are kept, to see where each phase ended.

## Done

- **1.1.0** - MRG32k3a generator, reproducible seed, unbiased Latin Hypercube shuffle, self tests, build script, Spanish manual.
- **1.2.0** - Output Mean Tornado, Compare Runs, Swap Functions, `RiskOutput` and statistics in cells, `RiskTriGen`, `RiskPoisson`, `RiskLognorm2`, faster runs.
- **1.3.0** - Scenarios in one run (`RiskSimtable`), 8 distributions (26 in total), 8 statistics in cells
  (`RiskMedian`, `RiskMode`, `RiskVariance`, `RiskSkewness`, `RiskKurtosis`, `RiskStdErrOfMean`, `RiskTrials`,
  `RiskSample`), overwrite of the results sheet (issue #32), `RiskPert` with the mode at an end (issue #38),
  the crash of the ribbon pointer (a likely cause of issues #22 and #27), the About box, the Mode row, Swap Functions complete,
  self tests run from a script.
- **1.4.0** - Compatibility with @RISK models: `RiskLogNorm` with the mean and deviation of the variable (setting
  *Lognormal parameters*, old workbooks keep the parameters of the logarithm), property functions `RiskTruncate`,
  `RiskShift`, `RiskName` and `RiskStatic`.

## Next

Ordered by value for the people who use the add-in at work.

1. **Fitting distributions to data** (`RiskFit`). From a column of data, fit the candidate distributions
   by maximum likelihood, rank them with the Anderson-Darling statistic and return the parameters, so the
   model can use them. It is the most requested capability of the commercial add-in that is missing here.
2. **More sensitivity analysis.** Tornado by standardized regression coefficients (today: by rank
   correlation and by change in mean), spider chart, scatter plot of one input against one output, and a
   "goal seek" that tells which inputs have to move for an output to reach a target.
3. **More distributions** to read @RISK models without changes: `RiskEmp` (resampling of data), `RiskProbTable`, `RiskGeneral`,
   `RiskExtValue` for minima, non-central t, `RiskFit` distributions.
4. **Risk functions in defined names.** XLRisk finds the inputs in the cells; a distribution written in a
   defined name is not sampled. It needs another way to identify the sample of each function.
5. **Interface in Spanish.** The ribbon, the dialogs and the messages are in English; the manual is in
   Spanish. A language setting would need the ribbon to be rebuilt from the build script.
6. **Results summary.** A one-page sheet with the go/no-go numbers of each output (mean, P5, P50, P95,
   probability of loss, probability of reaching the target) ready to print or to paste into a deck.
7. **Export to PDF or PowerPoint** of the results sheet.

## Project

- **Continuous integration.** Excel does not run on the hosted runners, so the pipeline can check what
  does not need Excel: line endings and encoding of the VBA files, the reference scripts, the manual and
  the example workbooks, and a release with the `.xlam` and its SHA-256. The self tests would run on a
  self-hosted Windows runner with Excel.
- **English manual.** The Spanish manual is generated from `docs/build_manual.py`; the content is in
  Python lists, ready for a second language.
- **Issues enabled in the fork.** They are disabled today; the issues of the original project are the
  only channel.
- **Code signing.** The built add-in is not signed, so Excel warns before loading it. A certificate
  would remove the warning for everybody.
- **Excel for Mac.** Issue #35 of the original: `Application.MacroOptions` has no `ArgumentDescriptions`
  argument in Excel 2019 for Mac, and the add-in does not compile there. `Shapes.AddChart2` does not exist
  on the Mac either. Both have a workaround (late binding, `ChartObjects.Add`); they need a Mac to test.
- **Options dialog for the new settings.** *Overwrite previous results* and *Scenario to run* are edited
  in the XLRisk sheet; the dialog would need its form rebuilt.
- **Installer.** A script that copies the add-in to the add-ins folder and registers it, instead of five
  steps by hand.
- **Badge, screenshots and GIFs of this fork** in the README; today it shows the ribbon of the original.

## Known limitations

- One risk function per cell. XLRisk reads the formulas to find the inputs.
- With *Overwrite previous results* on, running all the scenarios keeps one sheet per scenario; the
  option only replaces the results that existed before.
- The ribbon keeps the links to the wiki of the original project.
