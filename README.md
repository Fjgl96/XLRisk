# XLRisk
XLRisk is an Excel add-in for [Monte Carlo simulation](https://en.wikipedia.org/wiki/Monte_Carlo_method).
It is **free and open source** and **compatible with Excel for the Mac**. It works in a similar fashion to
commercial add-ins such as @RISK.

**[⬇ Download XLRisk 1.3.0](https://github.com/Fjgl96/XLRisk/raw/master/XLRisk.xlam)** ·
**[Manual en español](docs/manual-es.md)** ([Excel](docs/XLRisk_Manual_ES.xlsx)) ·
**Test workbooks** ([basic](examples/XLRisk_Prueba_Basica.xlsx),
[multi-variable](examples/XLRisk_Prueba_Multivariable.xlsx),
[scenarios in one run](examples/XLRisk_Escenarios.xlsx)) ·
[Changelog](CHANGELOG.md) · [Roadmap](ROADMAP.md)

*Requires Excel 2013 or later. Excel 2016 or newer is recommended.*

![The XLRisk Ribbon Tab](https://github.com/pyscripter/XLRisk/wiki/Images/XLRisk_Ribbon.jpg)

## About this fork
This fork, maintained by [Fjgl96](https://github.com/Fjgl96), extends the original
[XLRisk by pyscripter](https://github.com/pyscripter/XLRisk) towards the practical feature set of
commercial Monte Carlo add-ins, while keeping it free, open source and compatible with existing XLRisk
workbooks.

**What is new in 1.3.0**
* **Scenarios in one run** (`RiskSimtable`): `=RiskNormal(RiskSimtable({10, 20, 30}), 5)` simulates one
  scenario per value, each with its own results sheet, all with the same seed.
* 8 more distributions with the names of @RISK: `RiskStudent`, `RiskLogistic`, `RiskExtValue`,
  `RiskChiSq`, `RiskIntUniform`, `RiskGeomet`, `RiskNegbin`, `RiskHistogrm` (26 in total). `RiskStudentT`,
  `RiskGeometric` and `RiskNegBinomial` are accepted as other names of the same functions.
* 8 more statistics in cells: `RiskMedian`, `RiskMode`, `RiskVariance`, `RiskSkewness`, `RiskKurtosis`,
  `RiskStdErrOfMean`, `RiskTrials`, `RiskSample`.
* The tornado charts name each input by its row label or defined name ("Ventas - 2027"), not by its cell.
* Optional overwrite of the results sheet (issue #32 of the original).
* Fixes: Excel no longer crashes when the add-in is used without its ribbon (a likely cause of issues #22 and #27 of the original); Swap Functions also replaces `RiskOutput` and the statistics; `RiskPert` accepts the mode
  at an end (issue #38); the Mode row is a number; the About box shows the version; `RiskPoisson` is
  fast with large means.
* 174 self tests, and they can run from a script (`build/selftest.ps1`).

**1.2.0**: Output Mean Tornado, Compare Runs, Swap Functions, functions with the names of @RISK
(`RiskOutput`, statistics in cells, `RiskTriGen`, `RiskPoisson`, `RiskLognorm2`), about 3 times faster
runs when other workbooks are open.

**1.1.0**: professional random number generator (MRG32k3a), a fixed Seed reproduces the whole simulation,
unbiased Latin Hypercube shuffle, build script and a Spanish manual.

## Features
* Free and open source (MIT license)
* Excel for Windows and Excel for Mac
* 26 distributions, plus correlated inputs with the
  [Iman-Conover method](https://www.uio.no/studier/emner/matnat/math/STK4400/v05/undervisningsmateriale/A%20distribution-free%20approach%20to%20rank%20correlation.pdf)
* [Latin Hypercube sampling](https://en.wikipedia.org/wiki/Latin_hypercube_sampling) for faster convergence
* Statistics, percentiles, histograms, cumulative distributions, tornado diagrams and the change in
  output mean
* Scenarios in one run (`RiskSimtable`) and comparison of runs (Compare Runs)
* A one-page summary of every run (sheet *Risk Summary*): mean, P5, P50, P95, probability of a loss and a
  GO / NO-GO decision against a target you type
* Results that can be read from cells (`RiskMean`, `RiskPercentile`, `RiskTarget`, ...) and a model
  that can be shared without XLRisk (Swap Functions)

## Install
1. Download [`XLRisk.xlam`](https://github.com/Fjgl96/XLRisk/raw/master/XLRisk.xlam) (SHA-256 `416161d9fa82d0d46645e99b0dd47063c4ca74c35d3e72833fc39bcab7145153`).
2. Windows: right click the file > Properties > tick **Unblock** > OK. Otherwise Excel opens it in
   Protected View and it does not load.
3. Copy it to `%APPDATA%\Microsoft\AddIns` (a trusted location for Excel).
4. In Excel: File > Options > Add-ins > Manage: Excel Add-ins > Go > Browse > select `XLRisk.xlam` > OK.
   Untick any older XLRisk first and keep a single copy of the file on your computer.
5. Check: `=XLRiskVersion()` in any cell returns `1.3.0`. Optionally run the self tests
   (Alt+F8, `XLRisk.xlam!XLRiskSelfTests`).

## Quick start
1. Build your model as usual.
2. Replace each uncertain assumption with a risk function, one per cell, for example `=RiskTriang(45, 50, 56)`.
   XLRisk finds the inputs by scanning the formulas of the workbook.
3. Select the result cell and press **Add Output**.
4. Press **Setup** to choose the Seed and options, set the iterations and press **Run**.
5. Read the new results sheet: statistics, percentiles, histogram, cumulative distribution, tornado and
   output mean tornado. Run again with other assumptions and press **Compare Runs** to overlay the runs.
6. For several scenarios in one run, put a `RiskSimtable` in the formula that changes
   (`=RiskDiscrete(B2:B4, C2:C4) * RiskSimtable({0.9, 1, 1.1})`) and leave *Scenario to run* in `All`
   in the XLRisk sheet: Run simulates every scenario, one after the other.

Outside a simulation every risk function returns its expected value, so the model keeps showing a base case.

## Risk functions
| Function | Parameters | Typical use |
| --- | --- | --- |
| `RiskTriang(min, mode, max)` | min < max; the mode may be an end | Three-point expert estimate |
| `RiskPert(min, mode, max)` | min < max; the mode may be an end | Like triangular, less weight on the extremes |
| `RiskNormal(mean, stdev)` | stdev > 0 | Symmetric variables |
| `RiskStudent(df, [mean], [scale])` (also `RiskStudentT`) | df >= 1 (whole part used); df > 1 for the mean | Like the normal, with heavier tails |
| `RiskLogNorm(mean, stdev)` | since 1.4, **mean and stdev of X**, like @RISK's `RiskLognorm`, in a new XLRisk sheet; those of ln(X) with the setting *Lognormal parameters* = `LN` and in workbooks set up before 1.4 | Positive, right-skewed variables |
| `RiskLogistic(mean, scale)` | | Symmetric, heavier tails than the normal |
| `RiskExtValue(alpha, beta)` | location (the mode) and scale, as in @RISK; mean alpha + 0.5772 x beta | Gumbel: the largest of many observations |
| `RiskUniform(min, max)` | | Only the range is known |
| `RiskTriGen(bottom, mode, top, [p_bottom], [p_top])` | values at two percentiles (10% and 90% by default) | Expert estimates of P10, most likely and P90 |
| `RiskDiscrete(values, probabilities)` | values in any order, probabilities sum to 1 | Scenarios with their probability |
| `RiskDUniform(values)` | | Equally likely options |
| `RiskIntUniform(min, max)` | integers | A random integer, both ends included |
| `RiskBernoulli(p)`, `RiskBinomial(n, p)`, `RiskPoisson(lambda)` | | Events that happen or not; counts |
| `RiskGeomet(p)`, `RiskNegbin(successes, p)` (also `RiskGeometric`, `RiskNegBinomial`) | failures before the first or the n-th success | Counts with more spread than a Poisson |
| `RiskExpon(mean)`, `RiskGamma(alpha, beta)`, `RiskErlang(k, lambda)`, `RiskWeibull(alpha, beta)` | beta and lambda are scale parameters | Times, sizes, lifetimes |
| `RiskBeta(alpha, beta, [A], [B])` | A, B default to 0, 1 | Rates and proportions |
| `RiskChiSq(df)` | | Chi-square |
| `RiskHistogrm(min, max, weights)` | weights: range or array | A histogram or a frequency table as a distribution |
| `RiskCumul(min, max, xValues, cumProbs)` | ranges or arrays of the same size | Expert percentiles |
| `RiskLognorm2(mu, sigma)` | mean and stdev of ln(X), always | Name used by @RISK |
| `RiskCorrmat(matrix, position)` | extra argument of any distribution | Correlated inputs |
| `RiskSimtable(values, [position])` | one value per scenario, in any formula | Scenarios in one run |

Outputs and results: `RiskOutput("Name")` marks an output from its formula (`=RiskOutput("NPV") + ...`);
`RiskMean`, `RiskMedian`, `RiskMode`, `RiskStdDev`, `RiskVariance`, `RiskSkewness`, `RiskKurtosis`,
`RiskStdErrOfMean`, `RiskMin`, `RiskMax`, `RiskPercentile` (`RiskPtoX`), `RiskTarget` (`RiskXtoP`),
`RiskTrials` and `RiskSample` read the latest simulation.

Property functions (1.4), extra arguments of any distribution, in any order and together with `RiskCorrmat`:
`RiskTruncate([min], [max])` limits the values (applied to the cumulative probability, as @RISK, so Latin
Hypercube and correlations are kept), `RiskShift(amount)` adds an amount, `RiskName("name")` names the input
in the results and the tornado charts, `RiskStatic(value)` is the value shown outside a simulation.
Example: `=RiskNormal(100, 30, RiskTruncate(0, ), RiskName("Precio"))`.

Results summary (1.4): every run also makes the sheet *Risk Summary N* next to *Risk Results N*, one
landscape page ready to print or paste into a deck. For each output: mean, standard deviation, P5, P50,
P95 and P(< 0). Type a target, choose `>=` (profit, NPV) or `<=` (cost, time) and the sheet shows the
probability of reaching it and **GO** or **NO-GO** against the required probability (90% by default).
The targets carry over to the next run.

Helpers: `RiskIsValidCorrmat`, `RiskCorrectCorrmat`, `RiskSCorrel`, `XLRiskVersion`.
Full detail, settings and examples in the [Spanish manual](docs/manual-es.md) and in the
[original wiki](https://github.com/pyscripter/XLRisk/wiki).

## Original documentation (wiki of pyscripter/XLRisk)
* [Ribbon tab](https://github.com/pyscripter/XLRisk/wiki/Ribbon_Tab) ·
  [Options dialog](https://github.com/pyscripter/XLRisk/wiki/OptionsDialog) ·
  [Usage](https://github.com/pyscripter/XLRisk/wiki/Usage) ·
  [Risk functions](https://github.com/pyscripter/XLRisk/wiki/RiskFunctions)
* [Worked example](https://github.com/pyscripter/XLRisk/wiki/WorkedExample) ·
  [Simulation results](https://github.com/pyscripter/XLRisk/wiki/SimResults) ·
  [Correlated inputs example](https://github.com/pyscripter/XLRisk/wiki/CorrelatedInputsExample)
* Tutorials: [article by Zhijing Eu](https://medium.com/analytics-vidhya/building-a-probabilistic-risk-estimate-using-monte-carlo-simulations-cf904b1ab503) ·
  [video](https://www.youtube.com/watch?v=0RiEquwDjNg)

## Developers
The VBA code lives as text in `Source/`. Build the add-in with [`build/build.ps1`](build/README.md) and
check it with the self tests: from Excel (`tests/README.md`) or from a script
(`build/selftest.ps1`, without opening Excel). The Spanish manual is generated by
`docs/build_manual.py` and the example workbooks by `examples/build_examples.py`.
[CONTRIBUTING.md](CONTRIBUTING.md) has the checks to run before a pull request and the ways of VBA
that cost hours; [ROADMAP.md](ROADMAP.md) what is missing.

## En español
XLRisk es un complemento gratuito y open source para simulación Monte Carlo en Excel, compatible con los
libros del XLRisk original. **[Descarga la versión 1.3.0](https://github.com/Fjgl96/XLRisk/raw/master/XLRisk.xlam)**
y sigue el **[manual en español](docs/manual-es.md)**, que también está como
**[libro de Excel](docs/XLRisk_Manual_ES.xlsx)** con un modelo de ejemplo listo para simular.
Para probarlo hay tres libros listos para correr (solo abrir y pulsar Run): uno
**[básico](examples/XLRisk_Prueba_Basica.xlsx)**, uno **[multivariable](examples/XLRisk_Prueba_Multivariable.xlsx)**
y uno de **[escenarios en una corrida](examples/XLRisk_Escenarios.xlsx)**.

La versión 1.3.0 trae **escenarios en una corrida** (`RiskSimtable`), 8 distribuciones nuevas (26 en
total), 8 estadísticas nuevas para las celdas y la opción de sobrescribir los resultados.

## Credits
XLRisk was created by [pyscripter](https://github.com/pyscripter) (Kiriakos Vlahos). He thanks the
[ESMT](https://www.esmt.org/) students for providing an incentive for building this add-in and helping to
improve it, and Howard Rudd for his
[series of posts](https://www.howardrudd.net/how-tos/vba-monte-carlo-risk-analysis-spreadsheet-with-correlation-part-1/)
on Monte Carlo simulation; XLRisk uses some of his code. @RISK is a trademark of Lumivero; this project is
independent.
