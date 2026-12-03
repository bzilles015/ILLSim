# ILLSim: Monte Carlo add-in for Excel (SPEC v0.1, 2026-12-02)

Working name: **ILLSim** (alternatives: ILLRisk, ILLXL Monte). Rename is a one-line change.
Status: phases 0 to 5 built 2026-12-02/03 (v0.5, 195/195 tests; see README.md). Decisions locked 2026-12-02 (section 17).
Build note: Excel only recalculates dirty cells, so `Application.Calculate` in manual mode is already limited to the inputs' dependents. The 'Recalc scope' setting in section 8 is therefore deferred; 5,000 iterations on a tiny model take about 1 s.

## 1. Goal
A separate VBA add-in (`ILLSim.xlam`) that runs Monte Carlo simulation on any Excel model.
First use cases: headcount, attrition, and cost for the company, then revenue.
It must look and behave like ILLXL (same logo style, ribbon pattern, settings window, dark-mode friendly) but install and load independently.

## 2. Non-goals (v1)
- No external data connections, no Power BI, no cloud.
- No optimization or goal seek (that is Solver's job).
- No time-series forecasting models (ARIMA etc.). Time dependence comes from the user's own model.

## 3. How a run works
1. User marks **input cells** with a distribution and parameters.
2. User marks **output cells** to track (e.g., FY27 total comp, ending headcount, revenue).
3. Run N iterations (default 5,000):
   - Draw a value for every input (respecting correlations).
   - Write the draw into the input cell.
   - Recalculate (only the dependency chain, see section 8).
   - Record every output.
4. Restore all original input values (always, even on cancel or error).
5. Write a results workbook sheet set: summary, histogram, tornado, raw iterations.

## 4. Setup model (how inputs and outputs are tagged)
Stored **inside the workbook** (hidden very-hidden sheet `_ILLSim`), so the setup travels with the model and survives sharing. Nothing is stored in names (house rule: minimal named ranges).

Input table columns: Sheet, Cell, Label, Distribution, P1, P2, P3, Min clip, Max clip, Correlation group, Enabled.
Output table columns: Sheet, Cell, Label, Enabled.

Ways to add an input:
- Select cell(s), press the shortcut or ribbon button **Add Input**, a small dialog asks for distribution and parameters. The current cell value is pre-filled as the mean or mode.
- Bulk add: select a range, apply the same distribution with parameters as a percent of the current value (e.g., +/-10% triangular).
- Inputs are shown with a light-purple marker and outputs with light green, built as conditional formats (not cell fills) so the user's own formatting is untouched and removal is exact. Setting `ShowMarkers`, ribbon toggle. (Built phase 2.)

Rule: an input cell must be a hard-coded constant, not a formula. The add-in refuses formulas (offers to wrap: "use this cell's value as the base").

## 5. Distributions (v1)
| Distribution | Params | Typical use |
|---|---|---|
| Normal | mean, sd | revenue growth, cost inflation |
| Lognormal | mean, sd (of the value) | price, spend (cannot go negative) |
| Triangular | min, mode, max | quick expert estimate |
| PERT | min, mode, max | hiring timing, project cost |
| Uniform | min, max | no-information range |
| Discrete (custom) | values + probabilities | scenarios (e.g., 3 FX rates) |
| Bernoulli | p | event happens or not (a key hire, a deal closing) |
| Binomial | n, p | attrition: of N employees, how many leave |
| Poisson | lambda | count of events (incidents, backfills) |
| Beta | alpha, beta | rates bounded 0 to 1 (attrition %, close rate) |

Optional per-input: clip to min/max, round to integer (for headcount).

**Headcount and attrition note:** the natural model is Binomial per month (each employee leaves with probability p). For a large population this is nearly Normal, so we offer a "Attrition helper" that turns annual attrition % and headcount into the right monthly Binomial and writes the draw to one cell.

## 6. Correlation
- Correlation groups: inputs in the same group share a user-set correlation matrix (simple version: one correlation value per group; v1.1 full matrix editor).
- Method: Gaussian copula. Draw correlated standard normals via Cholesky decomposition, convert to uniforms, then through each distribution's inverse CDF. Works for every distribution above.
- Validation: warn if the matrix is not positive semi-definite and offer the nearest fix.

## 7. Random numbers
- Own Mersenne Twister in VBA (do not use Rnd; it repeats after ~16M values and is low quality).
- Seed: fixed (reproducible, default 12345) or random. Seed is stored with the results.
- Latin Hypercube sampling option (better coverage at lower N). Default Simple Monte Carlo, LHS as a checkbox.
- Inverse CDFs: implemented in VBA (normal via Acklam or Wichura AS241). Gamma/Beta/Poisson/Binomial via standard algorithms. Unit-tested against the Excel worksheet functions (`NORM.INV`, `BETA.INV`, `BINOM.INV`, etc.).

## 8. Performance
This is the main risk: each iteration is a full recalc of the model.
- Set `Calculation = manual`, `ScreenUpdating = False`, `EnableEvents = False` during the run, restore after.
- Recalculate only the dependent range: `Range.Calculate` on the sheets in the dependency chain, not `Application.Calculate`. Setting: "Recalc scope" = Whole workbook / Selected sheets / Smart (default: sheets that contain inputs or outputs plus precedents).
- Dry-run timer: before the real run, time 20 iterations and show "estimated N minutes". Warn if over 5 minutes and suggest lowering N or pointing at a lean model tab.
- Batch writes: all outputs of an iteration read in one array `.Value2` call; results held in memory arrays, written to the sheet once at the end.
- Escape key and a Cancel button stop the run cleanly, keeping partial results.
- Guidance in the Help page: use a lean model tab. The 4.8M-row Power BI data is not a Monte Carlo target; simulate the FP&A model sheets.
- If VBA proves too slow for a real model, a v2 option is an Excel-DNA (.NET) engine behind the same UI. The spec keeps the engine behind one interface (`modEngine.RunSim`) so that swap does not change the UI.

## 9. Results
New workbook sheets (placed in a new workbook by default, or "this workbook" as a setting):
1. **Summary**: per output: mean, std dev, min, max, P5/P10/P25/P50/P75/P90/P95, probability of exceeding a user target (e.g., P(total comp > budget)), 90% interval. Formatted with ILLXL conventions (numbers, unit tags, sum bars).
2. **Histogram**: native Excel chart per output with P10/P50/P90 lines and optional target line. Styled per the swd-excel rules (takeaway title, no clutter, no default look).
3. **Cumulative (S-curve)**: percent chance of being at or below each value.
4. **Tornado / sensitivity**: rank inputs by rank correlation (Spearman) with the output, plus contribution to variance. Bar chart sorted by impact.
5. **Raw data**: iteration number, every input draw, every output. Capped at 100k rows.
6. **Run log**: date, N, seed, distributions, runtime, add-in version. Makes a run reproducible.

## 10. Functions (worksheet UDFs, optional v1.1)
`=SIM.Normal(mean, sd)`, `=SIM.PERT(min, mode, max)` etc. as in-cell alternatives for people who prefer formulas. When the add-in is not loaded they return the mean/mode, so the model still opens clean. Off by default; the tagging approach in section 4 is primary because it does not put macros-dependent formulas in a shared model.

## 11. UI and look (match ILLXL)
- **Ribbon tab "ILLSim"** (separate from "ILLXL"), groups:
  - *Setup*: Add Input, Add Output, Input/Output Manager, Clear Markers
  - *Run*: Run Simulation, Quick Run (1,000), Stop
  - *Results*: Open Last Results, Compare Runs (v1.1)
  - *Tools*: Attrition Helper, Settings, Help
- Same custom-UI XML injection approach as ILLXL (`tools/inject_ribbon.py` pattern), icons built with the same System.Drawing script, must read on **dark mode** and a collapsed ribbon.
- **Logo:** same tile family as ILLXL (navy-to-blue) with "ILL" over "SIM" and a small histogram/bell glyph.
- **Settings window (UserForm built at runtime like frmSettings)**, pages: General (N, seed, LHS, recalc scope), Appearance (marker color, chart colors, number formats), Output (where results go, raw-data cap), Shortcuts, Presets, About/Update.
- Settings saved per user in `%APPDATA%\ILLSim\settings.ini`, reset to defaults, import/export. Same pattern as modSettings in ILLXL.
- Progress bar and ETA during a run (a modeless form, updates every 1% to avoid slowing the loop).
- **Ribbon only for v1, no OnKey shortcuts.** ILLXL already owns Ctrl+Alt+M and nearly every Ctrl+Alt+Shift+letter, so a key series would collide. Instead use ribbon KeyTips (Alt, then a letter on the ILLSim tab), which cannot collide. Shortcut remapping can be added later in Settings.
- **Iterations box on the ribbon** (editable, default 5,000) so N can be changed without opening Settings. Results destination (new workbook / this workbook) is a Settings dropdown, default new workbook.

### 11a. Distribution guide (added 2026-12-02)
- v0.1: a **Which Distribution?** button in the Setup group (KeyTip WD) shows a one-screen cheat sheet, then optional detail on one distribution (`modGuide.bas`: when to use it, FP&A example, watch-outs).
- Phase 2: the Add Input window shows the same text live as you pick a distribution, plus a small shape preview (the curve drawn from the parameters you typed) and the mean / P10 / P90 they imply, so you can sanity-check before accepting.
- Every new distribution (Bernoulli, binomial, Poisson, beta) ships with its guide entry in the same phase.

## 12. Code layout (mirrors ILLXL)
```
C:\Claude\ILLSim\
  src\  modEngine.bas  modRandom.bas  modDist.bas  modCorr.bas
        modSetup.bas  modResults.bas  modCharts.bas  modSettings.bas
        modUi.bas (RunCmd entry point)  frmSettings.vba  frmInput.vba  frmProgress.vba
        clsUiEvents.cls  ribbon.xml
  tools\  inject_ribbon.py  make-icons.ps1  make-pdf.py
  tests\  run-tests.ps1  (hidden Excel instance)  dist-checks.ps1  screenshots.ps1
  build.ps1  install.ps1  README.md  docs\
```
Source stays UTF-8 in `src\`, `build.ps1` converts to cp1252 and imports into a blank workbook, same as ILLXL.

## 13. Testing
- Distribution accuracy: 1M draws per distribution; compare mean, sd, and several percentiles against theory within tolerance.
- Correlation: sample correlation matches target within 0.02.
- Reproducibility: same seed gives identical results.
- Safety: inputs are restored after normal run, cancel, and a forced error mid-run (including when the workbook is protected or the input cell is merged).
- Known-answer models: a tiny workbook where the answer is analytic (sum of two normals, headcount binomial) must match.
- Compile check and the keys/ribbon tests as in ILLXL's matrix.

## 14. Safety rules
- Never leaves the model altered: original input values are saved to the `_ILLSim` sheet before the first draw, so even a crash can be repaired with **Restore Inputs**.
- Refuses to run on a workbook with external links being refreshed, or if calculation is mid-run.
- Does not touch any cell outside the tagged inputs and its own sheets.
- Warns before running on a file that is not saved.

## 15. Worked example: FP&A use case (first acceptance test)
Headcount and cost model, FY27:
- Inputs: annual attrition % (Beta around 12%), time-to-hire in months (PERT 1/2/4), merit % (Triangular 2/3/4), backfill-at-risk flag (Bernoulli), new-hire start-date slip (Discrete).
- Outputs: ending headcount, total comp cost, comp vs. budget variance.
- Result to show: "90% chance total comp lands between X and Y; 62% chance we beat budget; attrition and time-to-hire drive 70% of the variance" as one summary table, one histogram, one tornado.
Revenue example (v1.1): growth % Normal, churn % Beta, price uplift Triangular, with correlation between growth and churn.

## 16. Build plan
| Phase | Deliverable | Rough size |
|---|---|---|
| 0 | Repo skeleton, build.ps1, ribbon with stub buttons, tests harness | half a day (DONE) |
| 1 | Engine: Mersenne Twister, Normal/Triangular/PERT/Uniform/Discrete, run loop, restore, summary table | 1 day (DONE) |
| 2 | Setup UI (add input/output, manager), settings.ini, markers | 1 day (DONE 2026-12-02) |
| 3 | Results: histogram, S-curve, percentiles, run log | 1 day |
| 4 | Tornado/Spearman, remaining distributions, attrition helper | 1 day (DONE 2026-12-02) |
| 5 | Correlation (Cholesky copula), LHS, progress/ETA, dry-run timer | 1 day (DONE 2026-12-03) |
| 6 | Settings window, presets, logo/icons, PDF guide, README, release | 1 day (DONE 2026-12-03; release pending name decision) |
MVP (phases 0 to 3) is a working simulator in about 3 days of work. All phases about a week.

## 17. Decisions (Bruce, 2026-12-02)
1. Name: ILLSim is fine for now; alternatives are listed in chat (ILLCarlo, ILLOdds, ILLRisk, ILLRoll). Revisit before the public release.
2. Public release on GitHub like ILLXL.
3. Pilot on a small synthetic model first, then the real FY27 headcount/comp workbook.
4. Default 5,000 iterations, changeable from an editable box on the ribbon.
5. Results go to a new workbook by default; a Settings option lets the user pick this workbook instead.
6. Ribbon only for now. Shortcut ideas parked (see section 11): KeyTips now, optional keys later.
