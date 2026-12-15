import os

ENTRY = """THE UNPAID LIST — one Excel 365 formula
Paste in F2: spills every unpaid invoice (ID + amount), updating as payments land:
=UNIQUE(FILTER(A2:B1000,(A2:A1000<>"")*ISNA(MATCH(TRIM(A2:A1000&""),TRIM(D2:D1000&""),0)),"All paid"))

Example: A:B invoices, D paid IDs
Invoice  $    Paid
INV-101  240  INV-102
INV-102  180  INV-104
INV-103   95
INV-104  310
Spills from F2:
INV-101  240
INV-103   95

Use it: reconciling ~1,000 invoices vs payments — paste paid IDs in D, the chase list rebuilds; no VLOOKUP helper column, no hunting #N/A rows.

Checklist:
- #SPILL!: clear the cells below/right of F2.
- Past row 1000? Extend all three ranges together, same size, or #VALUE!.
- Spaces and text-vs-number IDs ("123" vs 123) are handled by TRIM(...&""); leading zeros are not: INV-001 is not INV-1 — fix IDs at source.
- Match is exact (the 0): INV-10 never clears INV-100.
- Listed ID, blank $: a data gap, not a payment — fill B.
- Same ID + same $ twice collapses to one row; different $ both show."""


def main():
    os.makedirs("/output", exist_ok=True)
    with open("/output/entry.txt", "w", encoding="utf-8") as f:
        f.write(ENTRY)


if __name__ == "__main__":
    main()
