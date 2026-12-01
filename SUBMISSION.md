# Founder's Office submission

Snapshot 31 October 2026. FY27 commit **₹315 Cr**, range **₹294–343 Cr**. The ₹398 Cr plan is not the forecast.

This repository is private on purpose. The brief says the dataset is not to be copied, forwarded or published. Do not make this repo public, and do not move the workbook into a public repository.

## What to send

| Part | File |
| --- | --- |
| A. Board deck | `output/PartA_Board_Deck.pptx` |
| B. GTM plan | `output/PartB_GTM_Plan.md` |
| B. Capacity model | `output/PartB_Capacity_Model.xlsx` |
| B. Named lists | `output/lists/` |
| C. The motion, written up | `output/PartC_Executed_Motion.md` |
| C. The run | `analysis/run_analysis.py` |
| C. Top 20 scripts | `output/top20_outreach.md` |
| C. Diagram | `output/workflow.png` |

Send the folder, or a link to this private repo, to revannth.v@mitigata.com and sarthak@mitigata.com. The deck is the thing a board member reads. The plan is the thing a pod manager runs. The Python file is the thing that produces both numbers.

## Rerun

```bash
pip install -r requirements.txt
python3 analysis/run_analysis.py
python3 analysis/build_deck.py
python3 analysis/build_model.py
python3 analysis/build_assets.py
```

Point the path at the top of `analysis/run_analysis.py` at a fresh export. Do not patch the output files.

## The number, in one paragraph

Finance booked ₹173.07 Cr in seven months. Active account executives have ₹142.04 Cr of quota left. They are at 102% of quota year to date, so the commit is ₹315 Cr. The statistical stretch, pipeline yield plus deals not yet created, is ₹343 Cr and needs about 120% of the remaining quota. ₹398 Cr was never staffed: about ₹86 Cr of it has no active quota, and hires starting in December earn about ₹3.5 Cr before March.
