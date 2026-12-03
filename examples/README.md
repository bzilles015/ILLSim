# Example workbooks

Six small models, each with its inputs and outputs **already set up**. Open one, click **Run Simulation** on the ILLSim tab, and you get the numbers below (the seed is fixed at 12345 and iterations are 10,000, so results repeat).

New to Monte Carlo? Read "What the add-in does" first, then work through the examples in order. The two PDFs in `docs\` go deeper: the **User Guide** (every button) and the **FP&A Cookbook** (these examples with charts and how to talk about the results).

## What the add-in does

A normal model gives one answer from single-number assumptions. Real assumptions are uncertain. ILLSim:

1. **Draws** a random value for every uncertain input (the purple cells), following a shape you choose (Normal, PERT, Binomial, ...).
2. **Recalculates** your workbook with those values and **records** the result cells (green).
3. **Repeats** thousands of times, then builds a results workbook: statistics, charts and a ranking of which input matters most.
4. **Puts your original numbers back**, always.

Your model is plain Excel formulas. ILLSim only changes the input cells during the run, so it works with any model that has typed-in assumptions feeding formulas.

## What the results mean

| You see | It means |
|---|---|
| **Mean** | The average of all outcomes. |
| **P50** | The median: half of the outcomes are below it. |
| **P10 / P90** | 10% of outcomes are below P10, 10% above P90. **80% land between them.** Quote this range. |
| **Std dev** | How spread out the outcomes are. Bigger = more uncertainty. |
| **Target (type your budget)** | "Chance at or below" and "Chance above" are the odds of beating that number. |
| **Histogram** | How often each range of outcomes happened. Dashed lines P10/P90, dark line P50, red line Target. |
| **S-curve** | The chance of landing at or below each value. Read contingency off it: find 90%, read across. |
| **Sensitivity (tornado)** | Which inputs drive the answer. Rank correlation from -1 to +1 (negative = higher input, lower output) and each input's share of the influence. Fix the top bar first. |
| **Run Log** | Seed, iterations, sampling: everything needed to repeat the run. |

A simulation reports what **your model** says given **your assumed ranges**. If the ranges are wrong, so is the answer, which is why the Sensitivity ranking is the most useful sheet: it shows which assumptions deserve a second opinion.

## The examples

| Workbook | The question | Distributions | Headline result |
|---|---|---|---|
| `00 Starter - price x volume` | Revenue = price x volume; what is the range? | Normal, Uniform | 80% between 80,835 and 120,799; volume drives more than price |
| `01 Headcount and attrition` | Year-end headcount vs a budget of 425 | Binomial, PERT | median 423; 43% chance of reaching budget; time to hire drives 91% of the uncertainty, attrition only 9% |
| `02 Comp cost vs budget` | Chance comp lands within $47.5M | Triangular, Normal, Discrete | 35% chance of staying within budget; benefits load is the top driver |
| `03 Vendor spend and renewal` | Cloud bill vs $2.0M | Lognormal, Uniform, Triangular | usage uncertainty (89%) outweighs price |
| `04 Revenue growth and churn` | ARR vs $23.5M, with growth and churn correlated at -0.5 | Normal, Beta, Triangular + correlation | linking growth and churn widens the P10-P90 range of ending ARR (sd $1.31M to $1.52M) |
| `05 Risk events and contingency` | How much contingency? | Bernoulli, Discrete, Normal, Triangular | a $0.8M contingency gives 85% confidence; P90 needs $1.02M |

Every input cell has a note beside it saying which distribution it uses and why. Open **Manager** to see them all.

## Using one as a template
1. Save a copy of the example closest to your model.
2. Replace the typed-in numbers and formulas with yours. Keep inputs as typed numbers.
3. In **Manager**, Edit each input to your own ranges. Add or remove inputs and outputs.
4. **Quick Run** (1,000 iterations) to check the picture, then run for real and type your target on the Summary.

## If you did not write this add-in (or the code)
That is fine. Everything is checked against Excel itself: the test suite (`tests\run-tests.ps1`, 214 checks) compares the distributions with Excel's own BINOM.INV, BETA.INV, NORM.S.DIST and POISSON.DIST, rank correlations with RANK.AVG + CORREL, and counts with COUNTIFS. The code is in `src\`, commented in plain English above every procedure. SPEC.md explains the design decisions, and the User Guide section "How it works under the hood" explains the math in a page.
