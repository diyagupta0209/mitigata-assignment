# Part C — existing-client motion, executed

The motion is live on this extract. Rerun it with `python3 analysis/run_analysis.py` from the repo root. It reads the workbook, writes the cleaned metrics, the ranked lists and the twenty scripts. No one has to fix a cell by hand first.

## Why this motion, and what it is worth

Existing clients are the first bet because campaign C20 booked **₹26.17 Cr on ₹9 lakh** of spend, the best return in the file, and because a renewal closes in a median of 22 days. A call in November can still be a booking in FY27. LinkedIn and BFSI calling are larger in absolute bookings and they are in the plan. They are not the thing to build first, because they depend on a single manager who already runs a pod and 40 SDRs, and because the client data is already in the building.

The rupee I will put on FY27 for the **incremental** work, above the engine that is already in the ₹315 Cr commit, is **₹0.31 Cr**.

That number is the top 50 accounts, a 10% close rate, and the median FY27 price of the SKU the questionnaire points at (cyber insurance ₹6.4 lakh, VAPT ₹3.4 lakh). The 10% is not a historical win rate. On questionnaires submitted before 1 April 2026, uninsured accounts recorded a cyber-insurance primary SKU win **zero times out of 478**. Insured accounts did it 8.2% of the time. The pilot exists to find out whether a named owner and a script can beat zero. It is not in the commit. If it works, the next 50 accounts are the double. If it does not, it stops, and ₹0.31 Cr was never promised.

The **hold**, which is in the commit, is the existing-client run-rate: ₹26.17 Cr over seven months, about ₹19 Cr over the five months left, owned by Maria Rao. That money is already inside the quota. Part C is the system that decides who she calls on Monday.

## What the pipeline does

`analysis/run_analysis.py` is the whole path.

1. Read all 24 tabs.
2. Convert every money column at the FX table. Refuse to continue if a currency has no rate.
3. Set the booking value of a deal to the sum of line-item net in INR, and fall back to the header only when there are no lines.
4. Take the won date from stage history, not from the close date.
5. Normalise India (India, india, Bharat, IN, IND) so a pod report does not split the country five ways.
6. Keep the latest CRQ per account. 99 accounts had more than one.
7. Score, choose a SKU, drop accounts that are already in procurement or later, write the lists.
8. Read call notes with rules and attach the structured bits to the top 20 scripts.

A fresh export replaces the xlsx. The script does not contain a pasted total.

## The score

The score is points, and every point is named.

| Signal | Points | Why it is here |
| --- | ---: | --- |
| Modelled annual loss, percentile rank | 0 to 40 | The only CRQ field that rank-ordered FY27 wins. See the test below. |
| Segment | 12 / 8 / 4 | Enterprise won more often than mid-market, mid-market more often than SMB, on the pre-April questionnaires. |
| Policy renews in Nov–Mar | 12 | Urgency. A renewal can close inside the year. |
| No cyber policy | 8 | The gap. It does not predict a win. It chooses the work. |
| No VAPT in 12 months | 8 | Same. SKU selection, small weight. |
| AI tools and no governance policy | 8 | Same. |
| No IR retainer, or an incident in 24 months | 5 each | Same. |
| Regulated account | 4 | Buys on a calendar. |
| Already in procurement or later | −30 | Do not have two teams on the same signature. |

SKU order, and this is a commercial choice, not a statistical one: renewal, then uninsured, then stale VAPT, then IR retainer, then ISO 42001, then managed EDR. ISO 42001 has 8 FY27 wins. Cyber insurance has 131. Leading the whole list with the AI standard would have been faithful to the gap and useless to a rep.

## How the score was tested

Population: 906 questionnaires submitted before 1 April 2026, so the inputs were knowable before the wins. Label: any Closed Won with a close date in FY27 through 31 October.

Modelled loss, split into quintiles:

| Quintile | Accounts | FY27 win rate |
| --- | ---: | ---: |
| Lowest | 184 | 38.0% |
| Q2 | 179 | 38.6% |
| Q3 | 181 | 45.3% |
| Q4 | 181 | 44.8% |
| Highest | 181 | 52.5% |

The full score, which adds the gap points, only separates the top two quintiles (46% and 46%) from the bottom (43%, 43%, 40%). I am not going to describe that as a model that “predicts wins”. Loss ranks. The gaps tell the rep what to say. Both are in the file so a reviewer can see the difference.

One pattern I will not use, even though it is strong. Accounts with no FY26 win went on to win in FY27 about 94% of the time in this extract, and accounts that had already won were much less likely to win again. That is consistent with each account being given roughly one win across the two years. Using it would tell the team to ignore the clients who already buy. I left it out.

## The list and the scripts

`output/lists/existing_client_top50.csv` is the Monday list. Rank, account, the signal that put them there, the SKU, the modelled loss, and the contact.

`output/lists/existing_client_ranked.csv` is the next slice, up to 200, for the week-six decision.

`output/top20_outreach.md` is the call script and the LinkedIn message for the first 20. They are filled by the script from the row. I did not write them one by one. Where the account has a call note, the script appends the budget line, a named competitor, and the last agreed next step, extracted by rule.

## Where the rules stop and a model would start

Deterministic, and this is the whole run:

- FX, dedupe, stage dates, the score, the SKU order, the ageing, the forecast.
- Call-note extraction. The notes are built from a small set of phrases (“No budget line yet”, “Next step:”, “talking to {Name}”). A regular expression gets them. Sending 3,918 notes through a model to recover six fields would be spend without a decision.

Not in this run, and the place I would add a model later:

- Rewriting the twenty messages so they do not share a skeleton. That is tone. It does not choose the account or the SKU. At roughly 400 tokens out per message, twenty messages is a few cents on a small model and it is not worth a dependency for a Monday call list.
- Reading a messy note that does not match the phrase list. Under 5% of notes are short (“good call”, “RNR”). They produce no signal, which is the correct output. A model that invents a next step from “good call” is worse than a blank.

**Cost of this run.** Local compute only. No API. Rerun time is under a minute on a laptop. Marginal cost is zero. Tools are Python, pandas and openpyxl. The deck uses python-pptx. The model uses xlsxwriter.

## The workflow

```
Workbook
  → clean (FX, lines, won-entry date, country, latest CRQ)
  → score (loss rank + named gap points − late-stage penalty)
  → SKU rule
  → drop accounts already in procurement or later
  → top 50 list
  → call-note rules on those accounts
  → LinkedIn message and call script
  → Monday list for Maria Rao
```

The diagram is `output/workflow.png`.

Maria Rao owns the list. Each pod manager calls the accounts in their pod. SDRs are not on this motion. The client already knows us. An SDR in the middle adds a handoff and no information.

## What I would look at every week

| Week | Look at | Stop or double |
| --- | --- | --- |
| 1–2 | Conversations held, out of 50. Target 15 in two weeks. | If under 8, the contact data is wrong. Fix contacts before adding accounts. |
| 3–4 | Meetings with a signer or a named delegate. Target 8. | |
| 5–6 | Scoped proposals. | Under 3: stop the pilot, keep the renewal hold. 3 or more: add the next 50 from the ranked file. |
| 7–12 | Bookings whose won-entry date falls in the month and whose account is on the worked list. | The pilot’s ceiling, if all 50 closed, is about ₹3 Cr at the median SKU price. I do not expect that. I expect the ₹0.31 Cr case or less. |

Tie back to the forecast. The ₹19 Cr hold is part of the ₹142 Cr of remaining quota, mostly in Enterprise and Mid-Market. The ₹0.31 Cr is the only Part C number that sits above the commit, and it sits inside the distance between ₹315 Cr and the ₹343 Cr stretch. Missing the pilot does not break the commit. Missing the renewal calls does, because that is the same ₹19 Cr the quota is counting on.

## What this is not

It does not contact anyone. The brief says not to. The scripts are the asset. A person sends them.

It does not clean the CRM in the CRM. It produces the layer the decision is made from, and Part B says which fields have to be required so the next export needs less of this.
