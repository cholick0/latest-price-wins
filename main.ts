// Latest Price Wins: one Excel 365 formula that prices a whole SKU list
// from an append-only price history, newest row first, no sorting or
// de-duping. Writes the formula guide to /output/entry.txt.
import { mkdirSync, writeFileSync } from "node:fs";
import { join } from "node:path";

const entry = `Latest price wins — no sorting, no deleting old rows (Excel 365)
Formula (paste in G2; spills over SKUs in F2:F4):
=MAP(F2:F4,LAMBDA(x,XLOOKUP(x,$A$2:$A$6,$B$2:$B$6,"not found",0,-1)))

Example — A:B history (updates appended below), F list, G result:
Pen 10 | Pen -> 12
Book 25 | Book -> 24
Pen 12 | Bag -> 40
Bag 40 |
Book 24 |
The -1 makes XLOOKUP search bottom-up, so the newest row wins; 0 = exact match only.

When: a 5,000-row price list grows by appending updates and 200 SKUs need current prices — one paste replaces sorting, de-duping and eyeballing the newest row, ~an hour every refresh.

Error checklist:
- #SPILL! — clear the cells below G2.
- "not found" for a visible SKU — ID text in one list, number in the other (leading zeros); format both as text.
- Total skips a price — B held "$12" as text; store 12, currency-format after.
- Old price returns — range ends above new appends; extend $A$2:$A$6, keep $ locks.
- Blank in F returns "not found" — delete blanks first.
`;

const outDir = process.env.OUTPUT_DIR ?? "/output";
mkdirSync(outDir, { recursive: true });
writeFileSync(join(outDir, "entry.txt"), entry, "utf8");
console.log(entry);
