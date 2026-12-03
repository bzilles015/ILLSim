"""Builds docs/ILLSim_User_Guide.pdf  (python tools/build_user_guide.py)"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docs_common import *

S = R['00-starter']
b = []
b.append(f"""
<div class='cover'><div class='band'>
<h1>ILLSim</h1><div class='sub'>Monte Carlo simulation for Excel</div>
<div class='sub' style='margin-top:18px'>User Guide</div></div>
<div class='meta'>Version 0.6 &nbsp;|&nbsp; A separate add-in from ILLXL, same look and feel, its own ribbon tab.<br>
Companion document: <b>ILLSim FP&amp;A Cookbook</b> (worked examples for headcount, attrition, cost and revenue).</div></div>
""")

b.append("""<div class='pb'></div><h2>What is in this guide</h2><ol class='toc'>
<li><b>The idea in plain English</b> and what you get out of it</li>
<li><b>Install</b> in two minutes</li>
<li><b>Your first simulation</b>, step by step, in about five minutes</li>
<li><b>The ribbon</b>, button by button</li>
<li><b>Reading the results</b>: Summary, Charts, Sensitivity, Raw Data, Run Log</li>
<li><b>Choosing a distribution</b> for each uncertain number</li>
<li><b>Going further</b>: correlations, Latin Hypercube, seeds, how many iterations</li>
<li><b>Settings</b></li>
<li><b>Rules, limits and troubleshooting</b></li>
<li><b>How it works under the hood</b> (for the curious) and a glossary</li></ol>
<div class='note'>Everything in this guide is on the ribbon. There are no keyboard shortcuts to learn: press <span class='kbd'>Alt</span>, then <span class='kbd'>I</span> <span class='kbd'>S</span> to open the ILLSim tab, then the letters shown on each button.</div>""")

b.append(f"""<h2>1. The idea in plain English</h2>
<p>A normal Excel model gives you <b>one answer</b>: next year's comp cost is $47.5M. But the inputs behind it are guesses. Merit might be 2% or 4.5%. Hires might start on time or slip two months. Benefits load moves around. One answer hides all of that.</p>
<p>A Monte Carlo simulation asks the model the question <b>thousands of times</b>. Each time, ILLSim picks a random value for every uncertain input (following the shape you describe, like "usually about 3%, never below 2% or above 4.5%"), lets Excel recalculate, and writes down the results. At the end you have thousands of possible outcomes, and you can say things like:</p>
<div class='say'>"There is a 65% chance comp lands over budget, and a 9 in 10 chance it lands between $46.8M and $48.7M."</div>
<p>That is a more honest and more useful statement than a single number, and it tells you <b>which assumption to worry about</b>.</p>
<h3>The three things you do</h3>
<div class='steps'>
<div class='step'><b>Mark inputs.</b> Pick the cells that are uncertain (they must hold typed-in numbers) and say how each one varies.</div>
<div class='step'><b>Mark outputs.</b> Pick the result cells you care about (total cost, ending headcount, revenue). They are normal formulas in your model.</div>
<div class='step'><b>Run.</b> ILLSim recalculates your model thousands of times and builds a results workbook with statistics, charts and a "what drives it" ranking.</div></div>
<div class='note'><b>Your model is never changed permanently.</b> During a run ILLSim temporarily writes random values into the input cells. When it finishes, or you press Esc, or anything goes wrong, the original numbers are put back. (If Excel itself crashes mid-run, the <b>Restore Inputs</b> button repairs it.)</div>
""")

b.append("""<h2>2. Install</h2>
<div class='steps'>
<div class='step'>Close Excel. Copy <code>ILLSim.xlam</code> into <code>%APPDATA%\\Microsoft\\AddIns</code> (paste that into the File Explorer address bar).</div>
<div class='step'>If the file came from the internet or email: right-click it, choose <b>Properties</b>, tick <b>Unblock</b> at the bottom, OK. (Skipping this is the number one reason an add-in "does nothing".)</div>
<div class='step'>Open Excel. <b>File &gt; Options &gt; Add-ins</b>. At the bottom, <b>Manage: Excel Add-ins &gt; Go...</b> Click <b>Browse...</b>, pick <code>ILLSim.xlam</code>, make sure its box is ticked, OK.</div>
<div class='step'>An <b>ILLSim</b> tab appears on the ribbon. It loads automatically every time Excel starts.</div></div>
<p>Prefer a script? <code>install.ps1</code> (included) does steps 1 to 3 for you: <code>pwsh -File install.ps1</code> with Excel closed. <code>install.ps1 -Uninstall</code> stops Excel loading it.</p>
<div class='note'>To remove ILLSim later: untick it in <b>File &gt; Options &gt; Add-ins</b>. Your workbooks keep their ILLSim setup (stored on a hidden sheet) and it just sits there; <b>Clear Setup</b> removes it.</div>
""")

b.append("""<h2>3. Your first simulation (about five minutes)</h2>
<p>We will use the smallest possible model: <b>Revenue = Price &times; Volume</b>, where both are uncertain. Open <code>examples\\00 Starter - price x volume.xlsx</code> to see it already set up, or build it yourself below so you learn the buttons.</p>
<h3>Build it</h3>
<p>On a blank sheet type: A2 <code>Price</code>, B2 <code>100</code>; A3 <code>Volume</code>, B3 <code>1000</code>; A4 <code>Revenue</code>, B4 <code>=B2*B3</code>.</p>
<div class='steps'>
<div class='step'>Click <b>B2</b> (Price). On the ILLSim tab click <b>Add Input</b>. The window opens with a live preview.</div></div>""")
b.append(fig('img/shots/input-pert.png', 'The Add Input window. Left: pick a distribution and type its numbers. Right: a live histogram of what that choice means, the mean and P10 / P50 / P90, and plain-English advice on when to use it.', '78%'))
b.append("""<div class='steps' style='counter-reset: s 1'>
<div class='step'>Choose <b>Normal</b>, mean <code>100</code>, standard deviation <code>10</code>. Watch the preview move as you type. Click <b>Add Input</b>. B2 turns purple (an input).</div>
<div class='step'>Click <b>B3</b> (Volume), <b>Add Input</b>, choose <b>Uniform</b>, minimum <code>800</code>, maximum <code>1200</code>. (Uniform means "anywhere in this range, no favorite".)</div>
<div class='step'>Click <b>B4</b> (Revenue), then <b>Add Output</b>. B4 turns green (an output).</div>
<div class='step'>Click <b>Run Simulation</b>. A small progress window shows the count and the time left. A new workbook opens with your results.</div></div>
<h3>What you will see</h3>
""")
b.append(f"""<p>With 10,000 iterations the starter model gives a mean revenue of <b>{n(S['mean'])}</b>, with the middle 80% of outcomes between <b>{n(S['p10'])}</b> (P10) and <b>{n(S['p90'])}</b> (P90). The Summary sheet has these in a table; the Charts sheet draws them:</p>""")
b.append(fig('img/00-starter-hist.png', 'Histogram of revenue. Each bar counts iterations. Dashed lines are P10 and P90 (the middle 80%), the dark line is the median (P50). The red line is the Target, if you type one.', '85%'))
b.append(f"""<p>Now try the <b>Target</b>: on the results <b>Summary</b> sheet, in the blue <b>Target</b> column, type <code>100000</code>. Next to it, <b>Chance at or below</b> reads {pc(S['below'],1)} and <b>Chance above</b> reads {pc(S['above'],1)}, and a red target line appears on both charts. Change the target and everything updates.</p>
<h3>Which input matters more?</h3>
<p>The <b>Sensitivity</b> sheet ranks the inputs by how strongly they move the result.</p>""")
b.append(fig('img/00-starter-tornado.png', 'Sensitivity (tornado) chart. Longer bar = bigger driver. Here Volume matters more than Price, even though both look equally "uncertain", because Volume swings by 11.5% and Price by 10%.', '75%'))
b.append("""<div class='note'><b>Congratulations, that is the whole workflow.</b> Everything else in this guide is detail: more distributions, linking inputs together, and reading the output with confidence.</div>""")

b.append("""<h2>4. The ribbon, button by button</h2>
<p>Press <span class='kbd'>Alt</span> then <span class='kbd'>I</span><span class='kbd'>S</span>, then the letters in the last column.</p>""")
b.append(fig('img/shots/ribbon.png', 'The ILLSim tab (dark theme). Icons are chosen to read on light and dark Office themes.'))
b.append("""<table><tr><th>Group</th><th>Button</th><th>What it does</th><th>Keys</th></tr>
<tr><td rowspan=7>Setup</td><td><b>Add Input</b></td><td>Make the selected typed-in cell(s) random. Select a block to set many at once; "scale to each cell" keeps +/-10% meaning +/-10% for each. On an existing input it edits it.</td><td>AI</td></tr>
<tr><td><b>Add Output</b></td><td>Track the selected result cell(s) in every iteration (up to 100 at a time).</td><td>AO</td></tr>
<tr><td><b>Which Distribution?</b></td><td>A plain-English cheat sheet, then details on any one distribution.</td><td>WD</td></tr>
<tr><td><b>Manager</b></td><td>One list of every input and output: Go To the cell, Edit, Turn On / Off (keeps the setup but skips it in runs), Remove.</td><td>MG</td></tr>
<tr><td><b>Clear Setup</b></td><td>Remove all ILLSim setup from this workbook after asking. Your cells and numbers are not changed.</td><td>CS</td></tr>
<tr><td><b>Correlations</b></td><td>Link two inputs so they move together or against each other.</td><td>CO</td></tr>
<tr><td><b>Markers</b></td><td>Show or hide the purple (input) and green (output) cell colors. They are conditional formats, so your own formatting stays.</td><td>MK</td></tr>
<tr><td rowspan=4>Run</td><td><b>Iterations</b> box</td><td>How many times to recalculate. Type a whole number (2 to 1,000,000). Default 5,000.</td><td>IT</td></tr>
<tr><td><b>Latin Hypercube</b></td><td>Tick to spread the draws evenly; results settle with fewer iterations.</td><td>LH</td></tr>
<tr><td><b>Run Simulation</b></td><td>Runs on the active workbook. Esc or the Stop button ends it early and still reports.</td><td>RN</td></tr>
<tr><td><b>Quick Run</b></td><td>A fast 1,000-iteration test whatever the box says. Use it to check your setup.</td><td>QR</td></tr>
<tr><td>Results</td><td><b>Open Last Results</b></td><td>Jump to the results from the last run.</td><td>OR</td></tr>
<tr><td rowspan=4>Tools</td><td><b>Restore Inputs</b></td><td>Put every input back to its value before the last run (only needed if Excel crashed mid-run).</td><td>RI</td></tr>
<tr><td><b>Attrition Helper</b></td><td>Headcount + annual attrition % become whole-number Binomial inputs: one cell for the year, or 12 cells for the months.</td><td>AT</td></tr>
<tr><td><b>Settings</b></td><td>Iterations, seed, sampling, where results go, markers, presets.</td><td>ST</td></tr>
<tr><td><b>Help</b></td><td>A short how-to.</td><td>HP</td></tr></table>
<h3>The Manager</h3>""")
b.append(fig('img/shots/manager.png', 'The Manager lists everything set up in this workbook. Turn On / Off lets you ask "what if this were certain?" without losing its settings.', '70%'))

b.append(f"""<h2>5. Reading the results</h2>
<p>By default every run opens a <b>new workbook</b> (your model is never touched). Tip: <b>Settings &gt; Put results in this workbook</b> adds the sheets to your model instead, named <code>ILLSim ...</code> and replaced on every run.</p>
<h3>Summary</h3>
<p>One row per output: iterations, errors (iterations where the output was an error), mean, standard deviation, min, P5, P10, P25, P50, P75, P90, P95, max. Below it, a table of your random inputs showing the distribution, its numbers, the original value, and the mean / min / max that were actually drawn (a quick sanity check that the inputs behaved).</p>
<table><tr><th>Term</th><th>Plain English</th></tr>
<tr><td><b>P50</b> (median)</td><td>Half of the outcomes are below this, half above. The "typical" result.</td></tr>
<tr><td><b>P10 and P90</b></td><td>10% of outcomes are below P10 and 10% are above P90, so <b>80% land between them</b>. This is the range to quote.</td></tr>
<tr><td><b>P5 and P95</b></td><td>The same idea for a 90% range. Needs more iterations to be steady (10,000 or more).</td></tr>
<tr><td><b>Std Dev</b></td><td>The typical distance from the mean. Bigger = more uncertainty.</td></tr>
<tr><td><b>Target</b></td><td>Type your budget or goal. <b>Chance at or below</b> and <b>Chance above</b> tell you the odds. For a cost you want "at or below budget"; for revenue you want "above target".</td></tr></table>
<h3>Charts</h3>
<p>For each output: a <b>histogram</b> with P10, P50, P90 and Target lines and a title that states the takeaway, and an <b>S-curve</b> ("the chance of landing at or below this value"). To read the S-curve, find a value on the bottom and go up to the curve: the height is the probability of coming in at or below it. The S-curve is also how you set a <b>contingency</b>: find 80% on the side, read across to the curve, and the value below is the number you can be 80% sure not to exceed.</p>""")
b.append(fig('img/00-starter-scurve.png', 'S-curve for the starter model. At the target (100,000) the curve is at about 52%.', '70%'))
b.append("""<h3>Sensitivity</h3>
<p>For each output, every input is ranked by its <b>rank correlation</b> with the output, from -1 to +1. Positive means the output rises when the input rises; negative means it falls. The <b>share of influence</b> column is each input's squared correlation as a share of the total, a rough guide to who drives the spread. Use it to decide where to spend your time: <b>tighten the estimate of the top driver first</b>; the small ones barely matter.</p>
<div class='note'>Correlation here is about <i>ranks</i> (Spearman), so it catches curved relationships too, not just straight lines.</div>
<h3>Raw Data, Chart Data, Run Log</h3>
<ul><li><b>Raw Data</b>: every iteration, every input and output value (up to 100,000 rows). Use it for your own pivot tables, charts or extra statistics.</li>
<li><b>Chart Data</b>: the numbers behind the charts, so you can restyle them.</li>
<li><b>Run Log</b>: date, version, iterations, seed, sampling method, number of correlated pairs, run time. Keep it with the results so a run can be repeated exactly.</li></ul>""")

b.append("""<h2>6. Choosing a distribution</h2>
<p>A distribution is just a description of <b>how an uncertain number behaves</b>. Click <b>Which Distribution?</b> any time for this in a message box; the Add Input window also shows advice live as you pick.</p>
<table><tr><th>If you know...</th><th>Use</th><th>Numbers it needs</th><th>FP&amp;A example</th></tr>
<tr><td>Only a best guess plus a low and a high</td><td><b>PERT</b> (smooth) or <b>Triangular</b></td><td>min, most likely, max</td><td>Time to hire 1 / 2.5 / 5 months</td></tr>
<tr><td>The average and the spread; symmetric</td><td><b>Normal</b></td><td>mean, standard deviation</td><td>Merit %, benefits load, FX rate</td></tr>
<tr><td>It cannot go below zero and has big surprises up</td><td><b>Lognormal</b></td><td>mean, standard deviation (of the value itself)</td><td>Cloud usage, vendor spend, deal size</td></tr>
<tr><td>Only a range, no favorite</td><td><b>Uniform</b></td><td>min, max</td><td>Renewal price still being negotiated</td></tr>
<tr><td>A few specific scenarios with odds</td><td><b>Discrete</b></td><td>value:probability pairs, adding to 1</td><td>Hire slips 0, 1, 2 or 4 months</td></tr>
<tr><td>Did it happen, yes or no</td><td><b>Bernoulli</b></td><td>probability (0 to 1)</td><td>Key customer lost? 15%</td></tr>
<tr><td>How many of N people do something</td><td><b>Binomial</b></td><td>trials N, probability each</td><td>Leavers: 400 people, 12% each</td></tr>
<tr><td>A count of random events in a period</td><td><b>Poisson</b></td><td>average count</td><td>Backfill requests per quarter</td></tr>
<tr><td>A rate between 0% and 100%</td><td><b>Beta</b></td><td>alpha, beta</td><td>Churn %, close rate, utilization</td></tr></table>
<div class='note'><b>When unsure, use PERT.</b> It is the safest default for any "low / likely / high" estimate from someone who knows the work. If you only have the average and spread of history, use Normal (or Lognormal if it cannot go negative).</div>
<h3>A few worked pictures</h3>
<div class='two'>""")
b.append(fig('img/shots/input-lognormal.png', 'Lognormal: never below zero, long tail up.'))
b.append(fig('img/shots/input-discrete.png', 'Discrete: your own scenarios and odds.'))
b.append("</div>")
b.append("""<h3>Limits and rounding on any input</h3>
<ul><li><b>Minimum / Maximum limit</b> (optional): any drawn value outside is pulled back to the limit. Use it to stop a Normal going negative.</li>
<li><b>Round to whole numbers</b>: for headcount. 3.4 people becomes 3.</li>
<li><b>Scale to each cell</b> (several cells selected): the numbers you type apply to the first cell; each other cell gets them scaled by its own value. Mark twelve monthly salaries at once, each +/-10% around its own number.</li></ul>
<h3>The Attrition Helper</h3>
<p>For leavers, do not guess a Normal. Each person either leaves or stays, which is exactly a <b>Binomial</b>. Select one cell (leavers for the year) or twelve in a row (leavers per month), click <b>Attrition Helper</b>, type headcount and annual attrition %, done.</p>""")
b.append(fig('img/shots/attrition.png', 'The Attrition Helper. Monthly rate = 1 - (1 - annual)^(1/12). It holds headcount at its starting value every month, a small overstatement noted on the window.', '60%'))

b.append(f"""<h2>7. Going further</h2>
<h3>Correlations: inputs that move together</h3>
<p>By default every input varies on its own. Real life is not like that: in a strong year growth is higher <i>and</i> churn is lower. Treating them as independent <b>understates the risk</b> (the good and bad years do not line up).</p>
<p>Click <b>Correlations</b>, pick two inputs, type a <b>rank correlation</b> between -1 and +1 (0.3 weak, 0.6 strong, negative means "opposite"), and Add.</p>""")
b.append(fig('img/shots/correlations.png', 'The Correlations window. Add the same pair again to change it; a correlation of 0 removes it.', '70%'))
I = R['04-revenue-independent']; C = R['04-revenue']
b.append(f"""<p>Each input keeps its own distribution; only the pairing changes. The effect can be large. In the revenue example in the Cookbook, linking growth and churn at -0.5 widens the spread of ending ARR from a standard deviation of <b>{m(I['sd'],2)}</b> to <b>{m(C['sd'],2)}</b>, and the P10 to P90 range from {m(I['p10'])}-{m(I['p90'])} to {m(C['p10'])}-{m(C['p90'])}.</p>
<div class='warn'>Correlations must be able to be true together. A-B 0.9, B-C 0.9 and A-C -0.9 cannot all hold. ILLSim checks this and refuses the run with an explanation; lower one of them. <b>Start modest</b> (0.3 to 0.6) and only for pairs you can defend.</div>
<h3>Latin Hypercube sampling</h3>
<p>Plain random sampling can, by chance, over-sample one region and miss another. <b>Latin Hypercube</b> divides each input's range into as many equal-probability slices as there are iterations and draws exactly one value from each slice (in a shuffled order). The effect is much steadier results for the same number of iterations. Tick <b>Latin Hypercube</b> on the ribbon. It is off by default and works fine with correlations. (Above about 40 million iterations-times-inputs it quietly falls back to simple sampling, and the Run Log says so.)</p>
<h3>Seeds: repeatable results</h3>
<p>Random numbers are really a fixed sequence started from a number called the <b>seed</b>. With <b>Repeatable results</b> ticked in Settings (the default, seed 12345), the same setup gives <b>identical</b> results every time, so a number you quoted can be reproduced. Untick it and every run uses a fresh seed. A great stability check: change the seed and re-run. If P90 jumps around, you need more iterations.</p>
<h3>How many iterations?</h3>
<table><tr><th>Iterations</th><th>Good for</th></tr>
<tr><td>1,000 (Quick Run)</td><td>Checking that your setup works and looks sensible.</td></tr>
<tr><td>5,000 (default)</td><td>Solid P10 / P50 / P90 for most models.</td></tr>
<tr><td>10,000 to 25,000</td><td>Steady P5 / P95, tail probabilities, anything you will quote to leadership.</td></tr>
<tr><td>100,000+</td><td>Rarely needed; use Latin Hypercube first. Slow if your model is heavy.</td></tr></table>
<p>Time scales with your model: each iteration is one Excel recalculation. The progress window shows time left. If a run is estimated at over 5 minutes, ILLSim asks before continuing.</p>""")

b.append("""<h2>8. Settings</h2>""")
b.append(fig('img/shots/settings.png', 'Settings (Tools > Settings). Saved per user in %APPDATA%\\ILLSim\\settings.ini.', '58%'))
b.append("""<table><tr><th>Setting</th><th>What it does</th></tr>
<tr><td><b>Presets</b></td><td>Quick = 1,000 iterations. Standard = 5,000. Deep = 25,000 with Latin Hypercube. They only change iterations and sampling.</td></tr>
<tr><td><b>Iterations</b></td><td>Same as the ribbon box.</td></tr>
<tr><td><b>Repeatable results / Seed</b></td><td>Fixed seed gives identical results each run. Seed is any whole number from 0 to 4,294,967,295.</td></tr>
<tr><td><b>Latin Hypercube</b></td><td>Same as the ribbon tick box.</td></tr>
<tr><td><b>Put results in this workbook</b></td><td>Adds six sheets named <code>ILLSim ...</code> to your model (replaced on every run) instead of opening a new workbook. Keeps model and results together; makes the file bigger.</td></tr>
<tr><td><b>Color input and output cells</b></td><td>The purple / green markers.</td></tr></table>
<p>Settings are stored per user, not in your model. The <b>setup</b> (which cells are inputs and outputs, their distributions, correlations) is stored <i>in your workbook</i> on a hidden sheet, so it travels with the file when you share it. Anyone with ILLSim can run it.</p>

<h2>9. Rules, limits and troubleshooting</h2>
<h3>The rules for a good model</h3>
<ul><li><b>Inputs must be typed-in numbers</b>, not formulas. ILLSim writes values into them. If you want an uncertain formula, make its <i>driver</i> the input instead (for example make "growth %" random, not "revenue = last year x (1 + growth)").</li>
<li><b>Outputs should be formulas</b> that depend on your inputs. An output that does not depend on any input will show no variation.</li>
<li>Change <b>one thing at a time</b> and use Quick Run to check the picture looks sensible before the big run.</li>
<li>Do not make everything random. Pick the 5 to 10 assumptions that actually matter; the Sensitivity sheet will tell you if you picked wrong.</li></ul>
<h3>Limits</h3>
<table><tr><th>Item</th><th>Limit</th></tr>
<tr><td>Iterations</td><td>2 to 1,000,000</td></tr>
<tr><td>Raw Data sheet</td><td>First 100,000 iterations (all statistics, charts and sensitivity use every iteration)</td></tr>
<tr><td>Add Input at once</td><td>500 cells</td></tr>
<tr><td>Add Output at once</td><td>100 cells</td></tr>
<tr><td>Correlations</td><td>Any number of pairs, as long as they can all be true together</td></tr></table>
<h3>Troubleshooting</h3>
<table><tr><th>Symptom</th><th>Fix</th></tr>
<tr><td>No ILLSim tab</td><td>Unblock the file (Properties &gt; Unblock), then File &gt; Options &gt; Add-ins &gt; Go and tick it. Make sure it is not in Disabled Items (Manage: Disabled Items).</td></tr>
<tr><td>"is a formula" when adding an input</td><td>Inputs must be typed numbers. Point the input at the driver instead.</td></tr>
<tr><td>An output shows no spread</td><td>It does not depend on any input, or the dependency is broken (a pasted value, a hard-coded number). Trace precedents (Ctrl+[).</td></tr>
<tr><td>Output shows errors in some iterations</td><td>The Summary "Errors" column counts them. Often a divide by zero when an input hits an edge. Add a Minimum limit to the input or guard the formula.</td></tr>
<tr><td>The run is very slow</td><td>Each iteration is a full recalculation. Close other workbooks, avoid volatile functions (OFFSET, INDIRECT) in the chain, use Quick Run to estimate, use Latin Hypercube with fewer iterations.</td></tr>
<tr><td>"sheet is protected" or the run fails at once</td><td>Unprotect the sheet holding an input cell. ILLSim never edits formulas, but it must write to the input cells.</td></tr>
<tr><td>Excel crashed mid-run and inputs look odd</td><td>Open the model and click <b>Restore Inputs</b>. The original values were saved on the hidden setup sheet.</td></tr>
<tr><td>"These correlations can't all be true"</td><td>Lower one of the correlations in the Correlations window.</td></tr>
<tr><td>Stop a run</td><td>Press Esc or click Stop in the progress window. You still get results for the iterations done, and your inputs are put back.</td></tr>
<tr><td>Results in a new workbook but I want them in my model</td><td>Settings &gt; Put results in this workbook.</td></tr></table>
<div class='warn'><b>Two caveats worth knowing.</b> (1) A simulation tells you what your <i>model</i> says given your <i>assumed</i> uncertainty. Garbage in, garbage out: the answer is only as good as the ranges you gave it. (2) Excel data tables, scenario manager and external data refreshes inside the chain can slow or confuse a run; keep the chain simple.</div>""")

b.append("""<h2>10. How it works under the hood</h2>
<p>For the curious. None of this is needed to use the tool.</p>
<ul><li><b>Random numbers:</b> a Mersenne Twister (MT19937), the same generator behind Python and R. VBA's own random function repeats too soon and is lower quality, so ILLSim brings its own. The same seed always gives the same stream.</li>
<li><b>Shapes:</b> each input turns a uniform random number between 0 and 1 into a value using that distribution's <i>inverse CDF</i> ("quantile function"). Normal uses a high-precision approximation; PERT uses an inverse Beta; Binomial and Poisson search their cumulative probabilities. Tests compare these to Excel's own NORM.S.INV, BETA.INV, BINOM.INV and POISSON.DIST.</li>
<li><b>Running the model:</b> Excel is set to manual calculation. Each iteration writes the drawn values into the input cells, calls <i>Calculate</i> (Excel only recomputes cells downstream of what changed), and reads the outputs. Calculation mode, screen updating and your original values are always restored.</li>
<li><b>Correlation:</b> a Gaussian copula. ILLSim draws independent normals, mixes them with the Cholesky factor of the correlation matrix, turns each into a uniform with the normal CDF, and pushes that through each input's own inverse CDF. Your rank correlation r is converted to the normal scale with 2&middot;sin(&pi;r/6).</li>
<li><b>Percentiles:</b> the same method as Excel's PERCENTILE.INC; the standard deviation is the sample standard deviation (STDEV.S).</li>
<li><b>Sensitivity:</b> Spearman rank correlation, the Pearson correlation of ranks, with ties sharing their average rank.</li>
<li><b>Where the setup lives:</b> on a very hidden sheet called <code>_ILLSim</code> in your workbook. No named ranges, no add-in files needed to open the workbook.</li></ul>
<h2>Glossary</h2>
<table><tr><th>Word</th><th>Meaning</th></tr>
<tr><td>Iteration</td><td>One pass: draw all inputs, recalculate, record outputs.</td></tr>
<tr><td>Distribution</td><td>The pattern of how an uncertain number behaves.</td></tr>
<tr><td>Percentile (P10, P50, P90)</td><td>The value below which that percent of outcomes fall.</td></tr>
<tr><td>Seed</td><td>The starting number of the random sequence. Same seed, same results.</td></tr>
<tr><td>Rank correlation</td><td>How consistently two things rise and fall together, from -1 to +1, based on order not size.</td></tr>
<tr><td>Latin Hypercube</td><td>A way of sampling that spreads draws evenly, so fewer iterations are needed.</td></tr>
<tr><td>Tornado chart</td><td>Bars of input importance sorted longest to shortest.</td></tr>
<tr><td>S-curve</td><td>The cumulative probability: the chance of landing at or below each value.</td></tr>
<tr><td>Copula</td><td>The method used to link inputs without changing each one's own shape.</td></tr></table>""")

body = ''.join(b)
out = os.path.join(DOCS, 'ILLSim_User_Guide.html')
open(out, 'w', encoding='utf-8').write(page('ILLSim User Guide', body))
to_pdf(out, os.path.join(DOCS, 'ILLSim_User_Guide.pdf'))
print('ok')
