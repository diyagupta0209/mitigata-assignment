"""Workflow diagram and the top-20 script file. Both come from the pipeline outputs."""

from __future__ import annotations

import json
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "output"


def font(size: int):
    for path in (
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
    ):
        if Path(path).exists():
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def diagram() -> None:
    image = Image.new("RGB", (1400, 980), "white")
    draw = ImageDraw.Draw(image)
    title = font(28)
    body = font(18)
    small = font(15)
    draw.text((40, 24), "Existing-client motion  ·  one run, no manual fixes", fill=(11, 58, 74), font=title)

    boxes = [
        (80, 100, 1240, 170, (11, 58, 74), "1   Workbook, 24 tabs, as exported", "Deals, lines, stage history, CRQ, notes, FX, finance"),
        (80, 230, 600, 150, (31, 106, 100), "2   Deterministic clean", "FX table. Line-item net. Won-entry date.\nLatest CRQ. India spelled one way."),
        (720, 230, 600, 150, (31, 106, 100), "3   Deterministic score", "Loss rank is the validated weight.\nGap points pick the SKU. Late stage −30."),
        (80, 440, 600, 150, (196, 123, 43), "4   Rules on the call notes", "Budget, competitor, next step.\nA model is the wrong tool here."),
        (720, 440, 600, 150, (196, 123, 43), "5   Scripts for the top 20", "Filled from the row. Not written by hand.\nTone rewrite is the only later model step."),
        (80, 650, 1240, 150, (11, 58, 74), "6   Monday list  ·  Maria Rao", "Top 50 called. Week six: three scoped proposals doubles it, fewer than three stops it.\n₹0.31 Cr is the incremental claim. The ₹19 Cr renewal hold is already inside the commit."),
    ]
    for x, y, w, h, color, head, sub in boxes:
        draw.rounded_rectangle((x, y, x + w, y + h), radius=12, fill=color)
        draw.text((x + 24, y + 22), head, fill="white", font=body)
        draw.text((x + 24, y + 64), sub, fill=(245, 241, 232), font=small)
    draw.line((380, 270, 380, 440), fill=(11, 58, 74), width=3)
    draw.line((1020, 380, 1020, 440), fill=(11, 58, 74), width=3)
    draw.line((380, 590, 380, 650), fill=(11, 58, 74), width=3)
    draw.line((1020, 590, 1020, 650), fill=(11, 58, 74), width=3)
    draw.text((40, 840), "Cost of a run: local Python only. No API. Under a minute. Marginal cost zero.", fill=(92, 90, 85), font=small)
    draw.text((40, 880), "An LLM, if added, rewrites tone on the twenty messages. It does not choose the account, the SKU, or the forecast.", fill=(92, 90, 85), font=small)
    image.save(OUT / "workflow.png")


def outreach() -> None:
    rows = json.loads((OUT / "top20_outreach.json").read_text())
    lines = [
        "# Top 20 — generated scripts",
        "",
        "Produced by `analysis/run_analysis.py`. Do not edit these by hand. Change the template and rerun.",
        "No email. LinkedIn and a phone call only.",
        "",
    ]
    for row in rows:
        lines.append(f"## {row['rank']}. {row['account_name']}")
        lines.append("")
        lines.append(f"Score {row['score']}. Lead with {row['sku_name']}. Trigger: {row['trigger']}.")
        contact = row.get("contact") or "No contact on the account"
        title = row.get("job_title") or "title not on file"
        lines.append(f"Contact: {contact}, {title}.")
        lines.append("")
        lines.append("**LinkedIn**")
        lines.append("")
        lines.append(row["linkedin_message"])
        lines.append("")
        lines.append("**Call**")
        lines.append("")
        lines.append(row["call_script"])
        lines.append("")
    (OUT / "top20_outreach.md").write_text("\n".join(lines))


if __name__ == "__main__":
    diagram()
    outreach()
    print("assets written")
