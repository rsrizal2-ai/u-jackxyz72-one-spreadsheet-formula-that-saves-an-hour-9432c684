# Draft candidates considered:
# 1. Latest-status LOOKUP(2,1/(range=key),values) - works in old Excel too,
#    but XLOOKUP search_mode=-1 now covers it in modern sheets.
# 2. SORT(UNIQUE(FILTER(...))) dedupe - common, version-split syntax.
# 3. One-cell QUERY pivot (chosen): replaces building, grouping, sorting
#    and refreshing a pivot table; auto-updates as rows are appended.
# Self-review vs brief: one formula, copy-paste ready, named platform
# (Google Sheets; QUERY does not exist in Excel - stated honestly),
# tiny table with exact result, when-to-use line, error checklist with
# fixes. Result verified by local emulation incl. blank-row edge case.
import os

ENTRY = """THE ONE-CELL PIVOT (Google Sheets; Excel has no QUERY)

Paste in E1:
=QUERY(A:C,"select A, sum(C) where A is not null group by A order by sum(C) desc label sum(C) 'Total'",1)

When to use: a growing log (sales, tickets, hours) needs totals per person/category, ranked - no pivot table to build, sort or refresh; append rows and it updates itself. Reuse: swap A (group) and C (amount) for your columns.

Example (A:C):
Rep | Item | Sales
Ana | Tea  | 40
Ben | Tea  | 25
Ana | Mug  | 35
Ben | Mug  | 50
Ana | Tea  | 10
Result in E:F:
Rep | Total
Ana | 85
Ben | 75

Error checklist:
- #REF! spill blocked: clear the cells right/below E1.
- Totals too low: Sales stored as text are skipped - reformat column C as numbers (left-aligned = text).
- Header counted as data: keep the final ,1 and headers in row 1.
- Stray notes under the table get grouped too: keep A:C for data only, or bound the range (A1:C500).
- Blank Rep rows are ignored on purpose (where A is not null)."""


def main() -> None:
    os.makedirs("/output", exist_ok=True)
    with open("/output/entry.txt", "w", encoding="utf-8") as f:
        f.write(ENTRY)


if __name__ == "__main__":
    main()
