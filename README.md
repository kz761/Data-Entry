# Task Tracker: Excel Data Entry Project

An Excel workbook for recording tasks, assigning them to people and tracking their deadlines. Manual data entry is combined with formulas, a drop-down list and conditional formatting, so status and email details fill in automatically.

## Workbook structure

| Sheet | Purpose |
|---|---|
| `Sheet1` | Main task tracker with 168 task records |
| `Name & Email id` | Lookup list of 10 people and their email addresses |
| `Sheet3` | Separate `VLOOKUP` practice exercise |

## Columns in the tracker

| Column | Field | How it is filled |
|---|---|---|
| A | Sr. No. | Manual entry |
| B | Date | Manual entry |
| C | Task details | Manual entry |
| D | Responsibility | Manual entry (person's name) |
| E | Target date | Manual entry |
| F | Days Left 1 | Formula: target date minus today |
| G | Days Left 2 | Formula: shows 0 if overdue and blank if the target date has passed otherwise |
| H | Email id | Formula: looked up from the person's name |
| I | Completion date | Manual entry |
| J | Update | Drop-down: `D`, `W` or `C` |
| K | Status | Formula based on Update and Target date |
| L | On time? | Formula comparing Completion date with Target date |

### Update codes

| Code | Meaning | Status shown |
|---|---|---|
| `D` | Done | Completed |
| `W` | Work in Progress | Days left *n*, or Overdue on and after the target date |
| `C` | Close | Closed |

## Key formulas (row 2)

**Email lookup** with `INDEX` and `MATCH`:

```excel
=INDEX('Name & Email id'!C:D, MATCH(D2,'Name & Email id'!C:C,0), 2)
```

**Status** with nested `IF` and `AND`:

```excel
=IF($J2="D","Completed",IF($J2="C","Closed",IF(AND($J2="W",TODAY()<$E2),"Days left "&E2-TODAY(),IF(AND($J2="W",TODAY()>=E2),"Overdue"," "))))
```

**On time check:**

```excel
=IF(OR($K2="Completed",$K2="Closed"),IF($I2<E2,"Yes","No"),"")
```

"Yes" means the completion date is earlier than the target date. A task finished on the target date shows "No".

## Excel features used

- Data entry and date formatting
- Data validation (drop-down list)
- `INDEX`, `MATCH`, `VLOOKUP`, `IF`, `AND`, `OR`, `TODAY`
- Conditional formatting to highlight status
- Filters for sorting and searching records

