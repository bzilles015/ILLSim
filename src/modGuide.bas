Attribute VB_Name = "modGuide"
Option Explicit

'==============================================================================
' Module: modGuide
' Purpose:
'   Plain-English "which distribution should I use?" help, written for FP&A
'   work (headcount, attrition, costs, revenue).  Every text stays under 1,000
'   characters so it fits a message box.  The phase 2 Add Input window will
'   show Guide_Text live as you pick a distribution.
'==============================================================================

' One-screen picker
Public Function Guide_Overview() As String
    Guide_Overview = "WHICH DISTRIBUTION?" & vbCrLf & vbCrLf & _
        "You know the average and the spread  >  Normal" & vbCrLf & _
        "Can't go below zero, big upside surprises  >  Lognormal" & vbCrLf & _
        "Only a best guess plus low and high  >  PERT (smooth) or Triangular" & vbCrLf & _
        "Only a range, no favorite  >  Uniform" & vbCrLf & _
        "A few set scenarios with odds  >  Discrete" & vbCrLf & vbCrLf & _
        "Did it happen, yes or no  >  Bernoulli" & vbCrLf & _
        "How many of N people leave  >  Binomial" & vbCrLf & _
        "A rate between 0% and 100%  >  Beta" & vbCrLf & _
        "Count of random events  >  Poisson" & vbCrLf & vbCrLf & _
        "When unsure, PERT is the safest default for an expert estimate."
End Function

' Detail for one distribution (kind = DK_* constant)
Public Function Guide_Text(ByVal kind As Long) As String
    Select Case kind
        Case DK_NORMAL
            Guide_Text = "NORMAL  (mean, sd)" & vbCrLf & vbCrLf & _
                "A symmetric bell curve. Over and under are equally likely, and most outcomes sit near the average." & vbCrLf & vbCrLf & _
                "Use for: growth %, merit increases, cost inflation, anything that is the sum of many small pieces." & vbCrLf & _
                "Example: merit increase, mean 3.0%, sd 0.5%." & vbCrLf & vbCrLf & _
                "Watch out: it can go negative. If the thing cannot be below zero (spend, headcount), use Lognormal or clip it with a minimum."
        Case DK_LOGNORMAL
            Guide_Text = "LOGNORMAL  (mean, sd of the value)" & vbCrLf & vbCrLf & _
                "Never below zero, with a long tail on the high side. Most outcomes are modest, a few are very large." & vbCrLf & vbCrLf & _
                "Use for: vendor spend, prices, deal sizes, cloud usage, time to fix something." & vbCrLf & _
                "Example: monthly cloud spend, mean 50,000, sd 15,000." & vbCrLf & vbCrLf & _
                "Watch out: enter the mean and sd of the value itself, not of its logarithm."
        Case DK_TRIANGULAR
            Guide_Text = "TRIANGULAR  (min, most likely, max)" & vbCrLf & vbCrLf & _
                "The quickest expert estimate: three numbers, straight lines between them." & vbCrLf & vbCrLf & _
                "Use for: a fast first pass when all you have is low, likely and high." & vbCrLf & _
                "Example: contractor rate, min 80, likely 95, max 130." & vbCrLf & vbCrLf & _
                "Watch out: it gives more weight to the extremes than PERT does. If your low and high are real outliers, prefer PERT."
        Case DK_PERT
            Guide_Text = "PERT  (min, most likely, max)" & vbCrLf & vbCrLf & _
                "Like Triangular but smoother. It trusts your most likely value more and treats the extremes as rare." & vbCrLf & vbCrLf & _
                "Use for: timing and cost estimates from people who know the work: hiring start dates, project cost, time to hire." & vbCrLf & _
                "Example: time to hire, min 1 month, likely 2, max 5." & vbCrLf & vbCrLf & _
                "Tip: the best default when someone gives you a low, a likely and a high."
        Case DK_UNIFORM
            Guide_Text = "UNIFORM  (min, max)" & vbCrLf & vbCrLf & _
                "Every value in the range is equally likely. No favorite." & vbCrLf & vbCrLf & _
                "Use for: when you honestly know only the range, such as a negotiation landing anywhere between two prices." & vbCrLf & _
                "Example: renewal price, min 90,000, max 110,000." & vbCrLf & vbCrLf & _
                "Watch out: if you have any idea of a most likely value, PERT is more realistic."
        Case DK_DISCRETE
            Guide_Text = "DISCRETE  (value:probability pairs)" & vbCrLf & vbCrLf & _
                "A short list of specific outcomes, each with its odds. Probabilities must add to 1." & vbCrLf & vbCrLf & _
                "Use for: scenarios, such as three FX rates, a contract that renews at one of three prices, or a delayed hire starting in one of a few months." & vbCrLf & _
                "Example: 0:0.2;3:0.5;6:0.3  (hire slips 0, 3 or 6 months)." & vbCrLf & vbCrLf & _
                "Tip: also the way to model a one-off event, such as a 15% chance of losing a customer: 0:0.85;-500000:0.15."
        Case DK_BERNOULLI
            Guide_Text = "BERNOULLI  (probability)" & vbCrLf & vbCrLf & _
                "A yes/no event. The cell becomes 1 when it happens and 0 when it does not." & vbCrLf & vbCrLf & _
                "Use for: a key hire that may or may not start, a deal that closes or not, a one-off cost that may or may not hit. Multiply the flag by the amount in your model." & vbCrLf & _
                "Example: probability 0.15 = a 15% chance." & vbCrLf & vbCrLf & _
                "Tip: for a one-off event with its own size, Discrete (0:0.85;-500000:0.15) does it in one cell."
        Case DK_BINOMIAL
            Guide_Text = "BINOMIAL  (trials, probability each)" & vbCrLf & vbCrLf & _
                "How many of N people or items do something, when each one independently has the same chance." & vbCrLf & vbCrLf & _
                "Use for: attrition. Of 400 employees, each with a 12% chance of leaving this year, how many leave?" & vbCrLf & _
                "Example: trials 400, probability 0.12 gives about 48 leavers, give or take 6." & vbCrLf & vbCrLf & _
                "Tip: the Attrition Helper on the ribbon sets this up for you, including monthly. Result is always a whole number."
        Case DK_POISSON
            Guide_Text = "POISSON  (average count)" & vbCrLf & vbCrLf & _
                "A count of random events over a period when you only know the average: 0, 1, 2, 3 and so on, with no fixed upper limit." & vbCrLf & vbCrLf & _
                "Use for: incidents per quarter, unplanned backfills, support escalations, audit findings." & vbCrLf & _
                "Example: average 4 backfills a quarter gives 0 to 10, most often 3 to 5." & vbCrLf & vbCrLf & _
                "Watch out: the spread is fixed by the average (sd = square root of it). If your counts vary more than that, try Lognormal with Round to whole numbers."
        Case DK_BETA
            Guide_Text = "BETA  (alpha, beta)" & vbCrLf & vbCrLf & _
                "A rate or share between 0% and 100%, as a decimal (0.12 = 12%)." & vbCrLf & vbCrLf & _
                "Use for: attrition %, close rates, utilization, churn. Think of alpha as the events you saw plus 1 and beta as the non-events plus 1. 12 leavers out of 100 people = alpha 13, beta 89 (about 12.7% on average). More history means a tighter range." & vbCrLf & vbCrLf & _
                "Example: alpha 12, beta 88 is about 12% give or take 3%." & vbCrLf & vbCrLf & _
                "Watch out: this is the rate, not a count. For a headcount of leavers use Binomial."
        Case Else
            Guide_Text = Guide_Overview()
    End Select
End Function
