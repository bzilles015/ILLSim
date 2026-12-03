"""Builds docs/ILLSim_FPA_Cookbook.pdf  (python tools/build_cookbook.py)
Every number in the recipes comes from docs/results.json, which tools/build-examples.ps1 produces by really running each example."""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docs_common import *

def input_table(rows):
    t = "<table><tr><th>Uncertain input</th><th>Distribution</th><th>Numbers</th><th>Why this shape</th></tr>"
    for r in rows:
        t += f"<tr><td>{r[0]}</td><td><b>{r[1]}</b></td><td>{r[2]}</td><td>{r[3]}</td></tr>"
    return t + "</table>"

def stats_table(o, fmt, label2=None):
    t = "<table><tr><th>Output</th><th class='num'>Mean</th><th class='num'>Std dev</th><th class='num'>P10</th><th class='num'>P50</th><th class='num'>P90</th></tr>"
    t += f"<tr><td>{o['output']}</td><td class='num'>{fmt(o['mean'])}</td><td class='num'>{fmt(o['sd'])}</td><td class='num'>{fmt(o['p10'])}</td><td class='num'>{fmt(o['p50'])}</td><td class='num'>{fmt(o['p90'])}</td></tr></table>"
    return t

def drivers(o):
    t = "<table><tr><th>Driver</th><th class='num'>Rank correlation</th><th class='num'>Share of influence</th></tr>"
    for d in o['drivers']:
        t += f"<tr><td>{d['input']}</td><td class='num'>{d['rho']:+.2f}</td><td class='num'>{pc(d['share'])}</td></tr>"
    return t + "</table>"

b = []
b.append("""<div class='cover'><div class='band'><h1>ILLSim</h1><div class='sub'>FP&amp;A Cookbook</div>
<div class='sub' style='margin-top:18px'>Worked examples: headcount, attrition, compensation, vendor spend, revenue and risk</div></div>
<div class='meta'>Version 0.6 &nbsp;|&nbsp; Every example is a real workbook in the <code>examples</code> folder, already set up. Open it, press <b>Run Simulation</b>, and you get exactly the numbers printed here (the seed is fixed, so the results repeat).<br>
Companion document: <b>ILLSim User Guide</b> (how every button works).</div></div>""")

b.append("""<div class='pb'></div><h2>How to use this cookbook</h2>
<p>Each recipe has the same shape so you can skim: <b>the question</b>, <b>the setup</b> (what is uncertain and why that shape), <b>the result</b> (charts and numbers), <b>how to read it</b>, a <b>sentence you can say to leadership</b>, and <b>variations</b> to try.</p>
<table><tr><th>#</th><th>Workbook</th><th>The question</th><th>Distributions used</th></tr>
<tr><td>0</td><td>00 Starter - price x volume</td><td>Revenue = price x volume. What is the range?</td><td>Normal, Uniform</td></tr>
<tr><td>1</td><td>01 Headcount and attrition</td><td>How many people will we have at year end?</td><td>Binomial, PERT</td></tr>
<tr><td>2</td><td>02 Comp cost vs budget</td><td>What is the chance comp lands under budget?</td><td>Triangular, Normal, Discrete</td></tr>
<tr><td>3</td><td>03 Vendor spend and renewal</td><td>What will the cloud bill be, and what matters?</td><td>Lognormal, Uniform, Triangular</td></tr>
<tr><td>4</td><td>04 Revenue growth and churn</td><td>Where does ARR land, and what do correlations change?</td><td>Normal, Beta, Triangular + correlation</td></tr>
<tr><td>5</td><td>05 Risk events and contingency</td><td>How much contingency should we hold?</td><td>Bernoulli, Discrete, Normal, Triangular</td></tr></table>
<div class='note'><b>All recipes use the same four moves.</b> (1) Select a typed-in cell and click <b>Add Input</b>. (2) Select the result formula and click <b>Add Output</b>. (3) <b>Run Simulation</b>. (4) On the Summary sheet type your budget in the blue <b>Target</b> column.</div>

<h2>Part A. Thinking before clicking</h2>
<h3>1. Turn a modeling question into inputs and outputs</h3>
<ol><li><b>Write the decision.</b> "Do we hold contingency?", "Do we approve the hire plan?" The output is the number that decision depends on.</li>
<li><b>List the assumptions behind that number.</b> Everything typed in that you are not sure of.</li>
<li><b>Keep the ones that matter.</b> Be generous at first; the Sensitivity sheet will tell you which three or four actually move the answer.</li>
<li><b>Leave known things alone.</b> Contracted prices, signed salaries and starting headcount stay as plain numbers.</li></ol>
<h3>2. Getting the numbers for a distribution</h3>
<table><tr><th>You have</th><th>Do this</th><th>Excel help</th></tr>
<tr><td>12 to 36 months of history of the thing</td><td>Normal (or Lognormal if it cannot go negative): use the average and spread</td><td><code>=AVERAGE(range)</code> and <code>=STDEV.S(range)</code></td></tr>
<tr><td>A person who knows the work</td><td>PERT: ask "lowest sensible, most likely, highest sensible". Aim for roughly the 5th and 95th percentile feelings, not absolute worst case</td><td>Ask for three numbers, not a single number plus "give or take"</td></tr>
<tr><td>A count of events out of a number of chances</td><td>Beta for the rate: alpha = events + 1, beta = non-events + 1. 24 customers lost out of 200 = Beta(25, 177)</td><td>More history gives a tighter Beta</td></tr>
<tr><td>Headcount and an attrition rate</td><td>Binomial (or the Attrition Helper): trials = headcount, probability = annual rate</td><td>Rate = leavers / average headcount</td></tr>
<tr><td>Average number of events per period</td><td>Poisson with that average</td><td><code>=AVERAGE(counts)</code></td></tr>
<tr><td>A handful of named scenarios</td><td>Discrete: value:probability pairs adding to 1</td><td>Probabilities are judgment; write the reasoning in a cell note</td></tr>
<tr><td>A one-off event (lose a customer, win a deal)</td><td>Bernoulli for the yes/no, multiplied by its impact in your model</td><td>Keep the impact as a plain number so it is visible</td></tr></table>
<h3>3. Say it like this</h3>
<div class='say'>"We expect about X (the median). There is an 80% chance it lands between P10 and P90."</div>
<div class='say'>"There is a N% chance we come in under the budget of B."</div>
<div class='say'>"The biggest driver is A, about S% of the uncertainty. Tightening that one assumption narrows the range the most."</div>
<div class='say'>"To be 90% confident we do not exceed budget, we would need B plus C of contingency."</div>
<h3>4. Before you share a result</h3>
<ul><li>Run at least <b>10,000</b> iterations (or Latin Hypercube at 5,000) for numbers you will quote.</li>
<li>Change the seed once. If P10 / P90 move more than a rounding error, add iterations.</li>
<li>On the Summary sheet, check the <b>Errors</b> column is 0 and each input's <b>Drawn mean</b> is where you expected.</li>
<li>Write the assumptions (the Random inputs table on Summary) next to the answer. A range without its assumptions is just a bigger number.</li>
<li>Send the results workbook; the <b>Run Log</b> records the seed and settings so anyone can repeat it.</li></ul>""")

# ---------- recipe 0 ----------
S = R['00-starter']
b.append(f"""<h2 class='pb'>Recipe 0. The starter: price x volume</h2>
<p><b>Workbook:</b> <code>00 Starter - price x volume.xlsx</code>. Smallest possible model, ideal for learning.</p>
{input_table([['Price','Normal','mean 100, sd 10','We know the average and the spread; it is symmetric'],['Volume','Uniform','800 to 1,200','We only know the range, no favorite']])}
<p><b>Output:</b> Revenue = Price &times; Volume. Typing a target of <b>100,000</b> gives a {pc(S['below'],0)} chance of landing at or below it.</p>
{stats_table(S, lambda v: n(v))}
<div class='two'>{fig('img/00-starter-hist.png','Histogram','100%')}{fig('img/00-starter-tornado.png','What drives it','100%')}</div>
<p><b>How to read it.</b> The average is about 100,000 (unsurprising: 100 &times; 1,000), but the <i>range</i> is the news: 80% of outcomes fall between {n(S['p10'])} and {n(S['p90'])}. Volume is the bigger driver ({pc(S['drivers'][0]['share'])} of the influence) because 800 to 1,200 is a wider relative swing than 10% on price.</p>""")

# ---------- recipe 1 ----------
H = R['01-headcount']
d0, d1 = H['drivers'][0], H['drivers'][1]
b.append(f"""<h2 class='pb'>Recipe 1. Headcount and attrition</h2>
<p><b>The question.</b> We start at 400 people and plan 60 hires. People leave and backfills take time to land. <b>How many people will we have at year end, and will we reach the budgeted {n(H['target'])}?</b></p>
<p><b>Workbook:</b> <code>01 Headcount and attrition.xlsx</code></p>
{input_table([
 ['Leavers in the year','Binomial','400 people, 12% each (whole numbers)','Each person independently leaves or stays. Set up with the <b>Attrition Helper</b>'],
 ['Time to hire (months)','PERT','1 / 2.5 / 5','Recruiters can give a low, likely and high; PERT trusts the likely value'] ])}
<p>Formulas (no randomness in them): hires landed = planned hires &times; (12 &minus; time to hire)/12; backfills landed = leavers &times; policy 90% &times; (6 &minus; time to hire)/6 (leavers leave mid-year on average, so six months minus the delay is what is left to fill them); <b>ending headcount = start &minus; leavers + hires landed + backfills landed</b>.</p>
<h3>Steps</h3><div class='steps'>
<div class='step'>Select the Leavers cell, click <b>Attrition Helper</b>, headcount 400, attrition 12%, Set Up Inputs.</div>
<div class='step'>Select Time to hire, <b>Add Input</b>, choose PERT, type 1, 2.5, 5.</div>
<div class='step'>Select Ending headcount and Gap to budget, <b>Add Output</b> on each (green).</div>
<div class='step'>Run 10,000 iterations. On the Summary type <b>{n(H['target'])}</b> in the Target column for Ending headcount.</div></div>
<h3>Result</h3>
{stats_table(H, lambda v: n(v,1))}
<div class='two'>{fig('img/01-headcount-hist.png','Ending headcount','100%')}{fig('img/01-headcount-tornado.png','What drives it','100%')}</div>
{drivers(H)}
<p><b>How to read it.</b> The average ending headcount is about {n(H['mean'])}, and 80% of outcomes are between {n(H['p10'])} and {n(H['p90'])}. The chance of reaching at least {n(H['target'])} is <b>{pc(H['above'])}</b>. The Sensitivity sheet is the surprise: <b>time to hire drives {pc(d0['share'])} of the influence</b> and attrition only {pc(d1['share'])}. The rank correlation for time to hire is <b>negative</b> ({d0['rho']:+.2f}): the longer hiring takes, the fewer people we have.</p>
<div class='say'>"We expect to end the year around {n(H['p50'])} people; there is only a {pc(H['above'])} chance of reaching the budgeted {n(H['target'])}. Recruiting speed, not attrition, is what decides it."</div>
<h3>Variations</h3>
<ul><li>Improve recruiting: edit the PERT to 1 / 1.5 / 3 and re-run. The whole distribution shifts up.</li>
<li>Model attrition monthly: select 12 cells in a row and use the Attrition Helper (leavers per month), then sum them.</li>
<li>Add a hiring freeze scenario as a <b>Discrete</b> input on planned hires.</li></ul>""")

# ---------- recipe 2 ----------
Cm = R['02-comp']
dd = Cm['drivers']
over = 1 - Cm['below']
b.append(f"""<h2 class='pb'>Recipe 2. Compensation cost vs budget</h2>
<p><b>The question.</b> 300 existing employees get a merit increase on April 1, 20 new hires are planned, and benefits cost a percentage on top. The budget is {m(Cm['target'])}. <b>What is the chance we are over?</b></p>
<p><b>Workbook:</b> <code>02 Comp cost vs budget.xlsx</code></p>
{input_table([
 ['Merit increase %','Triangular','2% / 3% / 4.5%','Policy gives a range with a most likely value'],
 ['Benefits and tax load %','Normal','mean 22%, sd 1.5%','History moves around an average; symmetric'],
 ['New hire start slip (months)','Discrete','0 (30%), 1 (30%), 2 (25%), 4 (15%)','Specific outcomes with odds: a slipped start is not smooth'] ])}
<p>Formulas: existing cost = 300 &times; 120,000 &times; (1 + merit &times; 75% of the year); new hire cost = 20 &times; 130,000 &times; (12 &minus; slip)/12; <b>total comp = (existing + new hires) &times; (1 + load)</b>; variance = total &minus; budget.</p>
<h3>Result</h3>
{stats_table(Cm, lambda v: m(v,2))}
<div class='two'>{fig('img/02-comp-hist.png','Total comp cost','100%')}{fig('img/02-comp-tornado.png','What drives it','100%')}</div>
{drivers(Cm)}
<p><b>How to read it.</b> The plan number is {m(Cm['target'])}, but the <i>average</i> outcome is {m(Cm['mean'],2)}, about {m(Cm['mean']-Cm['target'],2)} over. The chance of being under budget is only <b>{pc(Cm['below'])}</b>, so there is a <b>{pc(over)}</b> chance of overspend. The biggest driver is the benefits load ({pc(dd[0]['share'])}). The start slip has a <b>negative</b> rank correlation ({dd[1]['rho']:+.2f}): slipped starts <i>reduce</i> cost, which is why delays can mask an overspend. Merit, the assumption everyone argues about, is the smallest of the three ({pc(dd[2]['share'])}).</p>
<div class='say'>"There is a {pc(over)} chance comp lands over the {m(Cm['target'])} budget. To be 90% sure we stay within it we would need about {m(Cm['p90'],1)}, or {m(Cm['p90']-Cm['target'],1)} of room. The benefits load assumption drives most of the uncertainty, so let's pin that down first."</div>
<h3>Variations</h3>
<ul><li>Ask Benefits for a tighter load estimate (sd 0.75%) and re-run: the range shrinks sharply because it was the top driver.</li>
<li>Turn the start slip off in the <b>Manager</b> (Turn On / Off) to see cost with perfect hiring.</li>
<li>Add attrition savings with the Attrition Helper and a vacancy-factor formula.</li></ul>""")

# ---------- recipe 3 ----------
V = R['03-vendor']
vd = V['drivers']
b.append(f"""<h2 class='pb'>Recipe 3. Vendor spend and renewal</h2>
<p><b>The question.</b> Our cloud usage is unpredictable and the renewal price is still being negotiated. The budget is {m(V['target'])}. <b>What will the bill be, and what should we spend our time on: negotiating price or controlling usage?</b></p>
<p><b>Workbook:</b> <code>03 Vendor spend and renewal.xlsx</code></p>
{input_table([
 ['Monthly usage (units)','Lognormal','mean 8,000, sd 2,000','Cannot go below zero and has occasional big months'],
 ['Renewal price per unit','Uniform','$18 to $24','Still negotiating; no favorite'],
 ['Commit discount %','Triangular','5% / 10% / 15%','Depends on the commitment tier we sign'] ])}
<p>Formula: <b>annual spend = fixed fee + 12 &times; usage &times; price &times; (1 &minus; discount)</b>.</p>
<h3>Result</h3>
{stats_table(V, lambda v: m(v,2))}
<div class='two'>{fig('img/03-vendor-hist.png','Annual cloud spend','100%')}{fig('img/03-vendor-tornado.png','What drives it','100%')}</div>
{drivers(V)}
<p><b>How to read it.</b> The histogram leans right: the long tail on the high side is what Lognormal usage does (a few heavy months). The chance of staying within {m(V['target'])} is <b>{pc(V['below'])}</b>, and the middle 80% runs from {m(V['p10'],2)} to {m(V['p90'],2)}. Usage drives <b>{pc(vd[0]['share'])}</b> of the influence and the price only {pc(vd[1]['share'])}: <b>with these ranges, controlling usage is worth far more than winning the last dollar of price</b>.</p>
<div class='say'>"Spend lands between {m(V['p10'],1)} and {m(V['p90'],1)} (80% range). Usage uncertainty, not price, is most of the risk, so usage governance deserves attention as much as the renewal negotiation."</div>
<h3>Variations</h3>
<ul><li>Sign a bigger commitment: raise the discount triangle and lower the usage sd (committed usage is steadier).</li>
<li>Compare two vendors: copy the workbook, change the numbers, and compare the two P50 / P90 side by side.</li></ul>""")

# ---------- recipe 4 ----------
I = R['04-revenue-independent']; C = R['04-revenue']
cd = C['drivers']
b.append(f"""<h2 class='pb'>Recipe 4. Revenue: growth, churn and price (with correlation)</h2>
<p><b>The question.</b> Starting ARR is $20.0M. Ending ARR depends on new business growth, churn and a price increase. <b>Where does ARR land against the {m(C['target'])} budget, and does it matter that strong years also churn less?</b></p>
<p><b>Workbook:</b> <code>04 Revenue growth and churn.xlsx</code> (saved with growth vs churn correlated at <b>-0.5</b>; remove the pair in <b>Correlations</b> to compare).</p>
{input_table([
 ['New business growth %','Normal','mean 25%, sd 6%','Average and spread of past years'],
 ['Churn %','Beta','alpha 24, beta 176 (about 12%)','A rate between 0 and 100%. 24 and 176 comes from roughly 23 lost out of 199 customers; more history, tighter'],
 ['Price uplift %','Triangular','0% / 3% / 6%','Sales gives a floor, a plan and a stretch'] ])}
<p>Formula: <b>ending ARR = starting ARR &times; (1 &minus; churn) &times; (1 + uplift) + starting ARR &times; growth</b>.</p>
<h3>Result: the same model with and without correlation</h3>
<table><tr><th></th><th class='num'>Mean</th><th class='num'>Std dev</th><th class='num'>P10</th><th class='num'>P90</th><th class='num'>Chance at or below {m(C['target'])}</th></tr>
<tr><td>Independent inputs</td><td class='num'>{m(I['mean'],2)}</td><td class='num'>{m(I['sd'],2)}</td><td class='num'>{m(I['p10'],2)}</td><td class='num'>{m(I['p90'],2)}</td><td class='num'>{pc(I['below'])}</td></tr>
<tr><td>Growth vs churn at -0.5</td><td class='num'>{m(C['mean'],2)}</td><td class='num'>{m(C['sd'],2)}</td><td class='num'>{m(C['p10'],2)}</td><td class='num'>{m(C['p90'],2)}</td><td class='num'>{pc(C['below'])}</td></tr></table>
<div class='two'>{fig('img/04-revenue-independent-hist.png','Independent','100%')}{fig('img/04-revenue-hist.png','Growth and churn linked at -0.5','100%')}</div>
<p><b>How to read it.</b> The <b>average does not change</b> ({m(I['mean'],2)} vs {m(C['mean'],2)}) because each input keeps its own distribution. But the <b>spread grows by {pc(C['sd']/I['sd']-1)}</b>: when growth is strong, churn is also low, so the good years stack up (and the bad years do too). Assuming independence would have understated the range by about {m((C['p90']-C['p10'])-(I['p90']-I['p10']),1)} between P10 and P90.</p>
<p>Look at the tornado too. With correlation, <b>Churn's influence jumps</b> (from {pc(I['drivers'][1]['share'])} to {pc(cd[1]['share'])} of the influence) because it now carries some of growth's effect: they move together, so churn "looks" more important. Keep that in mind when you read Sensitivity on correlated inputs.</p>
{fig('img/04-revenue-tornado.png','Sensitivity with growth and churn correlated','62%')}
<div class='say'>"Ending ARR is centered on {m(C['p50'],1)} with an 80% range of {m(C['p10'],1)} to {m(C['p90'],1)}. Because growth and churn tend to move together, that range is wider than a simple model suggests."</div>
<div class='warn'>Correlations are a judgment call and they matter. Start with modest values (0.3 to 0.6), use history (<code>=CORREL</code> or rank both columns) when you can, and always compare with and without to see how much you are relying on them.</div>""")

# ---------- recipe 5 ----------
K = R['05-risk']
kd = K['drivers']
b.append(f"""<h2 class='pb'>Recipe 5. Risk events and contingency</h2>
<p><b>The question.</b> The base plan costs $10.0M if nothing goes wrong, but a few things might. The budget including contingency is {m(K['target'],1)}. <b>How much contingency do we actually need?</b></p>
<p><b>Workbook:</b> <code>05 Risk events and contingency.xlsx</code></p>
{input_table([
 ['Customer lost? (1 = yes)','Bernoulli','15% chance','A yes/no event. The model multiplies the flag by its $800K impact'],
 ['Hire delay (months)','Discrete','0 (50%), 1 (30%), 3 (20%)','Named scenarios with odds; the model multiplies by $60K a month'],
 ['USD per EUR','Normal','mean 1.08, sd 0.04','Currency moves up and down around the plan rate; costs of EUR 3.0M are exposed'],
 ['Contract overrun','Triangular','0 / 150K / 600K','Experience says usually a bit, rarely a lot'] ])}
<p>Formula: <b>total cost = base plan + customer loss &times; impact + delay &times; monthly cost + EUR costs &times; (rate &minus; 1.08) + overrun</b>. (Each risk is a clearly visible row, so a reviewer can see and challenge it.)</p>
<h3>Result</h3>
{stats_table(K, lambda v: m(v,2))}
<div class='two'>{fig('img/05-risk-hist.png','Total cost','100%')}{fig('img/05-risk-scurve.png','S-curve: chance of landing at or below a cost','100%')}</div>
{drivers(K)}
<p><b>How to read it.</b> Read contingency off the <b>S-curve</b> (the right-hand picture). The expected extra cost is {m(K['mean']-10000000,2)} over the $10.0M plan, but "expected" is not "safe". At the {m(K['target'],1)} budget (an $0.8M contingency) the chance of staying within it is <b>{pc(K['below'])}</b>. To be 90% sure, you would hold {m(K['p90']-10000000,2)} of contingency (the P90 of {m(K['p90'],2)} minus the $10.0M plan). The biggest single driver is the <b>15% chance of losing the customer</b> ({pc(kd[0]['share'])} of the influence), a binary event that no amount of averaging hides.</p>
<div class='say'>"An $0.8M contingency gives us an {pc(K['below'])} chance of staying inside budget. Holding {m(K['p90']-10000000,1)} gets us to 90%. The customer-loss risk is the single biggest piece, so any mitigation there is the most valuable."</div>
<h3>Variations</h3>
<ul><li>Add a mitigation: set the customer-loss probability from 15% to 8% and see how much contingency you can release.</li>
<li>Turn each risk off one at a time in the <b>Manager</b>: the drop in P90 tells you what that risk is worth.</li>
<li>Link the EUR rate and another currency with a correlation if you have several exposures.</li></ul>""")

# ---------- cheat sheets ----------
b.append("""<h2 class='pb'>Part C. Cheat sheets</h2>
<h3>Which distribution for which FP&amp;A input?</h3>
<table><tr><th>FP&amp;A input</th><th>Try</th><th>Why</th></tr>
<tr><td>Annual attrition (count of leavers)</td><td>Binomial (Attrition Helper)</td><td>Each person leaves or stays</td></tr>
<tr><td>Attrition or churn as a rate</td><td>Beta</td><td>A rate bounded by 0 and 100%</td></tr>
<tr><td>Time to hire, time to ramp</td><td>PERT</td><td>Low / likely / high from the recruiter</td></tr>
<tr><td>Merit, inflation, benefits load</td><td>Normal or Triangular</td><td>Symmetric around a plan number</td></tr>
<tr><td>Vendor spend, cloud usage, deal size</td><td>Lognormal</td><td>Cannot be negative; big surprises up</td></tr>
<tr><td>Renewal price under negotiation</td><td>Uniform or Triangular</td><td>A range, perhaps with a favorite</td></tr>
<tr><td>FX rate</td><td>Normal (or Discrete scenarios)</td><td>Moves around a plan rate</td></tr>
<tr><td>Hire start date slip</td><td>Discrete</td><td>Specific outcomes with odds</td></tr>
<tr><td>Customer win / loss, a one-off event</td><td>Bernoulli</td><td>Happens or not; multiply by its impact</td></tr>
<tr><td>Incidents, backfills, escalations per period</td><td>Poisson</td><td>Counts with a known average</td></tr>
<tr><td>Growth %, price uplift %</td><td>Normal or PERT</td><td>Plan with a spread, or three points</td></tr></table>
<h3>Common mistakes</h3>
<table><tr><th>Mistake</th><th>What happens</th><th>Do this instead</th></tr>
<tr><td>Making everything random</td><td>Noise; you cannot see what matters</td><td>Start with 3 to 6 key assumptions</td></tr>
<tr><td>Ranges that are too narrow</td><td>False confidence</td><td>Ask for the "realistic worst and best", then widen a touch</td></tr>
<tr><td>Normal for something that cannot go negative</td><td>Impossible values, odd tails</td><td>Lognormal, or a Minimum limit</td></tr>
<tr><td>Treating linked things as independent</td><td>Spread is understated</td><td>Add a modest Correlation</td></tr>
<tr><td>Pasting a formula result as an input</td><td>"is a formula" refusal, or no variation</td><td>Make the driver the input</td></tr>
<tr><td>Quoting P50 only</td><td>Hides the risk</td><td>Always quote the P10 to P90 range and the chance of beating the target</td></tr>
<tr><td>1,000 iterations for a board number</td><td>P90 moves between runs</td><td>10,000+ iterations or Latin Hypercube, then check a different seed</td></tr></table>
<div class='note'>All six example workbooks are on GitHub next to the add-in. Each one has its inputs, outputs and (for Recipe 4) its correlation already set up, with a note beside every number explaining how it is used. Start with the Starter, then make a copy of the example closest to your own model and swap in your numbers.</div>""")

out = os.path.join(DOCS, 'ILLSim_FPA_Cookbook.html')
open(out, 'w', encoding='utf-8').write(page('ILLSim FP&A Cookbook', ''.join(b)))
to_pdf(out, os.path.join(DOCS, 'ILLSim_FPA_Cookbook.pdf'))
print('ok')
