"""Write the FIFO spreadsheet-formula entry text to $MAKEFUN_OUTPUT_DIR/entry.txt."""

import os
from pathlib import Path

TEXT = 'FIFO LEFTOVERS IN ONE PASTE (Sheets + Excel 365, same formula)\n\nPaste in E2; spills batch | units left | value left:\n=LET(q,B2:B4,c,SCAN(0,q,LAMBDA(a,b,a+b)),r,MAP(q,c,LAMBDA(x,y,MAX(0,MIN(x,y-$D$1)))),HSTACK(A2:A4,r,r*C2:C4))\n\nExample (D1 = units sold = 120):\nBatch  Qty  Cost  ->  Left  Value\nJan     50    2  ->     0      0\nFeb     80    3  ->    10     30\nMar     60    4  ->    60    240\n(Sales eat Jan\'s 50, then 70 of Feb; Mar untouched. Stock left is worth 270.)\n\nReach for it at month-end FIFO valuation or expiry write-offs, instead of allocating sales across hundreds of batches by hand.\n\nChecklist:\n- Sort oldest first: row order IS the FIFO order; shuffle it and the answer is wrong.\n- Qty, Cost, D1 must be real numbers, not text ("50" breaks SCAN); no blank rows inside the ranges.\n- Adding batches? Extend A, B, C ranges together; keep the spill area empty (#REF!/#SPILL! = something in the way).\n- All zeros means sold > stocked: check D1 against SUM(B2:B4).'


def main() -> None:
    # Gate: the listing caps the entry at 1000 characters.
    if not 1 <= len(TEXT) <= 1000:
        raise ValueError(f"entry text must be 1-1000 chars, got {len(TEXT)}")
    # Output goes only to MAKEFUN_OUTPUT_DIR; never write to the cwd
    # (the grader mounts the repo read-only).
    out = Path(os.environ["MAKEFUN_OUTPUT_DIR"])
    # All four required parts must be present before writing.
    for marker in ("=LET(", "Example (D1", "Reach for it", "Checklist:"):
        if marker not in TEXT:
            raise ValueError(f"entry text missing required part: {marker}")
    out.mkdir(parents=True, exist_ok=True)
    (out / "entry.txt").write_text(TEXT, encoding="utf-8")


if __name__ == "__main__":
    main()
