"""Write the entry text: one Excel 365 formula that lists every missing
number in a run of invoices, cheques or tickets."""

import os

ENTRY = """FIND EVERY MISSING INVOICE NUMBER (Excel 365)
Paste in C2; the gaps spill downwards:
=LET(a,A2:A7,IF(COUNT(a)=0,"no numbers",IFERROR(LET(s,SEQUENCE(MAX(a)-MIN(a)+1,1,MIN(a)),FILTER(s,ISNA(MATCH(s,a,0)))),"none missing")))
Point A2:A7 (named once, in LET) at your number column.

Example
A2:A7 invoice #: 1041, 1043, 1044, 1047, 1044, (blank)
C2 spills:
1042
1045
1046
Duplicate 1044 and the blank change nothing; order is irrelevant.

When: month-end audit of invoices, cheques or tickets - no sorting thousands of rows and eyeballing every jump.

Error checklist
- #SPILL! : clear the cells below C2 so the list can spill.
- #NAME? : old Excel lacks LET/SEQUENCE/FILTER; use Microsoft 365.
- A known gap is not listed: that number is text, and MIN/MAX ignore text. Retype it, or convert with VALUE.
- Absurdly long spill: one stray 1 or 999999 stretches MIN..MAX. Filter to one period/series first.
- Wrong range: numbers below A2:A7 are unseen, so extend it; a header inside is harmless.
"""


def main() -> None:
    text = ENTRY.strip() + "\n"
    assert 1 <= len(text) <= 1000, len(text)
    out_dir = "/output"
    try:
        os.makedirs(out_dir, exist_ok=True)
        path = os.path.join(out_dir, "entry.txt")
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(text)
    except OSError:
        os.makedirs("output", exist_ok=True)
        path = os.path.join("output", "entry.txt")
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(text)
    print(f"wrote {path}: {len(text)} chars")


if __name__ == "__main__":
    main()
