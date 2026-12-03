#!/usr/bin/env python3
"""Build "Savings Account Comparison SEB.html" from "Savings Account Comparison.html".

The SEB file is the same calculator in SEB's colours (palette "SEB 2025" from SEB_colors_2026.pptx) and with no
Pensionslyft branding. Never edit the SEB file by hand: change the master and run

    python3 tools/make_seb_savings.py

Every replacement must hit (it stops otherwise), so a change in the master that this script no longer matches is
caught instead of silently leaving an old colour or the Pensionslyft name behind.
"""
import pathlib
import re
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
SRC = ROOT / "Savings Account Comparison.html"
DST = ROOT / "Savings Account Comparison SEB.html"

# SEB 2025: dark green #005D35, green #48B866, beige #D3C5A6, blue #4885C5, gold #FBC111, red #FF5B30,
# section divider #003824, greys #7F7F7F #AFAFAF #CBCBCB #DFDFDF #EFEFEF, text black.
COLOURS = [
    # CSS variables
    ("--fg: #0f2034", "--fg: #000000"),
    ("--primary: #0c2a49", "--primary: #005d35"),
    ("--primary-fg: #fbf9f4", "--primary-fg: #ffffff"),
    ("--muted: #f5f4f1", "--muted: #efefef"),
    ("--muted-fg: #545f6c", "--muted-fg: #616161"),  # SEB grey #7F7F7F darkened for 4.5:1 text contrast
    ("--border: #e7e5e0", "--border: #dfdfdf"),
    ("--input: #d9d6cf", "--input: #cbcbcb"),
    ("--highlight: #f0c75e", "--highlight: #fbc111"),
    ("--secondary: #ece0ca", "--secondary: #d3c5a6"),
    ("--c1: #0c2a49", "--c1: #005d35"),
    ("--c2: #a18142", "--c2: #48b866"),
    ("--c4: #5fb7ae", "--c4: #4885c5"),
    ("--ring: #22507b", "--ring: #003824"),
    ('--font: Inter,', '--font: "SEB SansSerif", Inter,'),
    # translucent fills
    ("rgba(15, 32, 52, 0.35)", "rgba(0, 0, 0, 0.25)"),
    ("rgba(236, 224, 202, 0.45)", "rgba(211, 197, 166, 0.35)"),
    ("rgba(236, 224, 202, 0.35)", "rgba(246, 243, 237, 1)"),  # Beige 20 %
    ("rgba(240, 199, 94, 0.28)", "rgba(251, 193, 17, 0.25)"),
    ("rgba(240, 199, 94, 0.5)", "rgba(251, 193, 17, 0.45)"),
    # chart series: ISK, KF, fund account, custody account
    ('color: "#0c2a49"', 'color: "#005d35"'),
    ('color: "#a18142"', 'color: "#48b866"'),
    ('color: "#5fb7ae"', 'color: "#4885c5"'),
    ('color: "#a8503a"', 'color: "#ff5b30"'),
    # capital invested / goal line, chart grid and cursor
    ("#8a94a0", "#7f7f7f"),
    ('"#e7e5e0"', '"#dfdfdf"'),
    ('stroke="#545f6c"', 'stroke="#616161"'),
]

BRAND = [
    ('<a class="brand" href="https://pensionslyft.se">Pensionslyft</a>', '<span class="brand">SEB</span>'),
    (">Pensionslyft · Kalkylatorer<", ">Kalkylatorer<"),
    ('tr("Pensionslyft · Kalkylatorer", "Pensionslyft · Calculators")', 'tr("Kalkylatorer", "Calculators")'),
]


def main() -> int:
    text = SRC.read_text(encoding="utf-8")
    for old, new in COLOURS + BRAND:
        n = text.count(old)
        if n == 0:
            print(f"not found in the master: {old!r}", file=sys.stderr)
            return 1
        text = text.replace(old, new)
    left = re.findall(r"pensionslyft", text, re.I)
    if left:
        print(f"Pensionslyft still named {len(left)} time(s)", file=sys.stderr)
        return 1
    old_hex = {"#0c2a49", "#0f2034", "#22507b", "#545f6c", "#5fb7ae", "#a18142", "#a8503a", "#d9d6cf",
               "#e7e5e0", "#ece0ca", "#f0c75e", "#f5f4f1", "#fbf9f4", "#8a94a0"}
    stale = sorted(h for h in old_hex if h in text.lower())
    if stale:
        print(f"old colours left: {stale}", file=sys.stderr)
        return 1
    DST.write_text(text, encoding="utf-8")
    print(f"wrote {DST.name}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
