<!--
LinkedIn write-up. LinkedIn doesn't render Markdown, so when posting: copy
the text below into the post composer and attach outputs/pipeline_diagram.png,
outputs/chart_policy_rate.png, and outputs/chart_equity_rebased.png as
native image uploads.
-->

# £100 in the S&P 500 in 2016 is worth £401 today. The same £100 in the FTSE 100 is worth £177.

For my fifth portfolio project, I wanted to bring in a tool I hadn't used in
any of the other four: Excel. It's on my CV, but nothing I'd built actually
showed it - everything else is Python. So this one flips the balance: Excel
does the actual modelling and charting, and GenAI's only job is to read the
finished analysis and write the commentary, the same supporting role it
plays in my other projects.

## What it tracks

10 UK and US indicators, monthly, January 2016 to now: policy interest
rates, CPI inflation, unemployment, 10-year government bond yields, and
equity indices - all from free, public sources (Bank of England, ONS, FRED,
Yahoo Finance), pulled with a short Python script and modelled entirely in
Excel from there.

![How the dashboard works](outputs/pipeline_diagram.png)

## The finding that made the project worth doing

I added one calculation beyond the raw data: rebasing both equity indices to
100 at the start of the window, since FTSE 100 (~10,700) and S&P 500
(~7,800) aren't actually comparable as raw point levels - the S&P has always
just traded at a higher index level, which tells you nothing about relative
performance.

![UK FTSE 100 vs US S&P 500, rebased to 100 at January 2016](outputs/chart_equity_rebased.png)

Once rebased, the gap is stark: the S&P 500 is up roughly 300% since Jan
2016; the FTSE 100 is up roughly 77%. That's not a subtle difference - it's
the US market returning close to 4x what the UK market has, over the same
ten years. I'd seen the "US tech has driven the market" narrative before,
but seeing it as one clean chart, built from real data I pulled myself,
landed differently than reading it in an article.

## Real policy rate, not just the headline rate

The other calculation I added: real policy rate (nominal rate minus CPI
inflation) for both countries, since a 3.75% Bank Rate means something very
different depending on whether inflation is running at 1% or 10%.

![UK vs US policy interest rate, 2016-2026](outputs/chart_policy_rate.png)

Right now, the UK's real policy rate (1.15%) is actually higher than the
US's (0.33%) - despite the UK's headline rate being close to the US's -
because UK inflation has cooled faster. That's the kind of thing a single
"latest rate" number hides completely.

## Where GenAI actually fits in

`generate_commentary.py` sends Gemini the Summary sheet's own computed
values - not the raw data, the same numbers a reader of the workbook would
see - and asks for a short, hedged commentary: the overall picture, what the
real policy rate implies, one genuine observation on yields or equities, and
an explicit caveat about what monthly, lagged macro data can't tell you.
It's written back into the workbook itself, not left as a separate file, so
the Excel model and its commentary stay together.

This is deliberately the same role GenAI plays in my transaction-pattern
project: it doesn't do the analysis, it explains a finished one. The
analysis - the rebasing, the real-rate calculation, the actual "what does
this mean" work - is Excel formulas I wrote and can defend, not something
generated for me.

## A genuine formula bug, and how I found it

Early on, the Summary sheet's "Latest" column showed 0% for half the
indicators. Not a display error - a real bug: some series (UK unemployment
especially) publish a month or more later than others, so the most recent
row in the spreadsheet is blank for those columns, and a naive "grab the
last row" formula returns 0 for a blank cell rather than skipping it. Fixed
by using `LOOKUP(2,1/(range<>""),range)` - the standard Excel idiom for
"find the last actually-populated value in a column" - so "Latest" means
the most recent *published* reading per indicator, not whatever happens to
be in the sheet's last row. A small thing, but the kind of edge case that's
easy to ship silently wrong.

Full workbook, formulas, and the GenAI commentary:
[github.com/sarayurkotha/global-markets-macro-dashboard](https://github.com/sarayurkotha/global-markets-macro-dashboard)

*Sources: Bank of England database; Office for National Statistics; FRED
(Federal Reserve Bank of St. Louis); Yahoo Finance. Not investment advice -
a student portfolio project.*
