# Practice data: Naukri support-ticket reporting pipeline (Power BI)

This is fictional practice data for rebuilding the reporting pipeline from Project 1. All names, IDs and phone numbers are randomly generated.

## What's in the pack

| Folder / file | What it is |
| --- | --- |
| `Naukri_Incident_Exports/` | 18 files: 3 teams × 6 months (Oct 2017 – Mar 2018), 41–47 rows each, 793 rows in total. Named like `Incidents_<Team>_<YYYY-MM>.xlsx`, with one sheet called `Export`. |
| `Lookups/Team_Capacity.xlsx` | Agents and ticket capacity per team per month, plus a `Month_Team_Key` column for the relationship. |
| `README.md` | This file: build steps, M and DAX code, and the expected results to check your work against. |

**Columns in each export:** Ticket_ID, Created_Date, Resolved_Date, Status, Priority, Team, Assigned_Agent, Channel, Category, Job_Seeker_ID, Job_Seeker_City, Complaint_Text, Closure_Comment, Last_Updated

**Deliberately messy, so you have something to clean in Power Query:**

- **Duplicate tickets:** 14 tickets appear twice. The later row, by `Last_Updated`, has the updated status.
- **Inconsistent category names:** "Payment Solicitation", "payment solicitation", "Payment Solicited", "Payment-Solicitation " (with a trailing space) and "PAYMENT SOLICITATION".
- **Text dates:** 47 `Created_Date` values were exported as text in `dd/mm/yyyy hh:mm` format.
- **Open tickets:** these have a blank `Resolved_Date`.
- **Phone numbers in free text:** they're buried inside `Complaint_Text` in six formats: `9871204563`, `+91 9871204563`, `09871204563`, `98712 04563`, `98712-04563` and `+91-9871204563`.

## Step 1: Put the files in OneDrive or SharePoint

- **OneDrive for Business or SharePoint:** upload both folders. In Power BI, choose **Get Data → SharePoint Folder** and enter the site URL (for OneDrive for Business, use `https://<tenant>-my.sharepoint.com/personal/<you>`). Then filter `Folder Path` to the exports folder.
- **Personal OneDrive:** the SharePoint Folder connector doesn't work for personal OneDrive. Use **Get Data → Folder** on the OneDrive folder synced to your PC instead. The rest of the steps are the same.

## Step 2: Combine and clean in Power Query

1. Filter to `.xlsx` files whose names start with `Incidents_`, then use **Combine & Transform** and pick the `Export` sheet.
2. Paste the code below into **Advanced Editor**, replacing `Source` with your combined step.

```
let
    Source = #"Combined Exports",
    // Text dates in dd/mm/yyyy: parse with UK culture; real datetimes pass through unchanged
    FixDates = Table.TransformColumns(Source, {{"Created_Date", each DateTime.From(_, "en-GB"), type datetime}}),
    Typed = Table.TransformColumnTypes(FixDates, {{"Resolved_Date", type datetime}, {"Last_Updated", type datetime}}),
    // Standardise categories
    CleanCat = Table.TransformColumns(Typed, {{"Category", each
        let c = Text.Proper(Text.Trim(Text.Replace(_, "-", " "))) in
        if c = "Payment Solicited" then "Payment Solicitation" else c, type text}}),
    // Keep only the latest version of each ticket
    Sorted = Table.Buffer(Table.Sort(CleanCat, {{"Last_Updated", Order.Descending}})),
    Deduped = Table.Distinct(Sorted, {"Ticket_ID"}),
    // Helper columns
    AddMonth = Table.AddColumn(Deduped, "Month", each Date.StartOfMonth(DateTime.Date([Created_Date])), type date),
    AddKey = Table.AddColumn(AddMonth, "Month_Team_Key", each Date.ToText([Month], "yyyy-MM") & "|" & [Team], type text),
    AddHours = Table.AddColumn(AddKey, "Resolution_Hours", each
        if [Resolved_Date] = null then null else Duration.TotalHours([Resolved_Date] - [Created_Date]), type number),
    AddPhone = Table.AddColumn(AddHours, "Caller_Phone", each fnExtractPhone([Complaint_Text]), type text)
in
    AddPhone
```

3. Create a blank query named **`fnExtractPhone`**. Power Query M has no regex, so this function does the same job by parsing the text:

```
(t as nullable text) as nullable text =>
let
    src     = if t = null then "" else Text.Remove(t, {" ", "-"}),
    masked  = Text.Combine(List.Transform(Text.ToList(src), each if List.Contains({"0".."9"}, _) then _ else "|")),
    tokens  = List.Select(Text.Split(masked, "|"), each Text.Length(_) >= 10),
    result  = if List.IsEmpty(tokens) then null else Text.End(List.First(tokens), 10)
in
    result
```

**How it works:** it removes spaces and dashes, turns every non-digit into a separator, and keeps the first run of 10 or more digits. Then it takes the last 10 digits, which strips the `+91` or leading `0`. Amounts such as "Rs 4,500" are too short to match.

**Python alternative:** a Python script step in Power BI does the same with `df['Caller_Phone'] = df['Complaint_Text'].str.replace(r'[\s-]', '', regex=True).str.extract(r'(?:\+?91|0)?([6-9]\d{9})')`

4. Load `Team_Capacity.xlsx` as a second query.

## Step 3: Build the model

- **Tables:** `Incidents` (the fact table) and `Team_Capacity`.
- **Date table:** create it with `Date = CALENDAR(DATE(2017,10,1), DATE(2018,3,31))`, then add `Month = DATE(YEAR([Date]),MONTH([Date]),1)`.
- **Relationships:**
  - `Date[Date]` → `Incidents[Month]`, many-to-one. For a daily view, use a date-only column instead.
  - `Team_Capacity[Month_Team_Key]` → `Incidents[Month_Team_Key]`, one-to-many.

## Step 4: DAX measures

```
Tickets Opened   = COUNTROWS(Incidents)
Tickets Resolved = CALCULATE([Tickets Opened], Incidents[Status] IN {"Closed","Resolved"})
Open Backlog     = [Tickets Opened] - [Tickets Resolved]
Avg Resolution Hrs = AVERAGE(Incidents[Resolution_Hours])
SLA % (72h)      = DIVIDE(CALCULATE([Tickets Opened], Incidents[Resolution_Hours] <= 72), [Tickets Resolved])
Capacity         = SUM(Team_Capacity[Tickets_Capacity])
Utilisation %    = DIVIDE([Tickets Opened], [Capacity])
MoM % Change     =
    VAR cur  = [Tickets Opened]
    VAR prev = CALCULATE([Tickets Opened], DATEADD('Date'[Date], -1, MONTH))
    RETURN DIVIDE(cur - prev, prev)
PS Tickets       = CALCULATE([Tickets Opened], Incidents[Category] = "Payment Solicitation")
PS Closed No Action = CALCULATE([PS Tickets], Incidents[Status] IN {"Closed","Resolved"})
Unique Caller Numbers = DISTINCTCOUNT(Incidents[Caller_Phone])
```

## Step 5: Visuals to build

| Visual | Set-up |
| --- | --- |
| KPI cards | Tickets Opened, Tickets Resolved, Open Backlog, Avg Resolution Hrs, SLA % |
| Line chart (**the key visual**) | Axis `Date[Month]`, value `Tickets Opened`, legend `Category`. Payment Solicitation climbs while the rest stay flat |
| Clustered column | Axis `Date[Month]`, values `Tickets Opened` and `Tickets Resolved` |
| Bar chart | Axis `Team`, values `Tickets Opened` and `Capacity` (or `Utilisation %`) |
| Matrix heatmap | Rows `Category`, columns `Date[Month]`, value `Tickets Opened`, with conditional formatting as a background colour scale |
| MoM % table | Rows `Category`, columns `Month`, value `MoM % Change` |
| Repeat-number table | Filter to Payment Solicitation; rows `Caller_Phone`, value `Tickets Opened`, sorted descending, with a Top N filter |
| Drill-through page | Ticket-level table: Ticket_ID, Created_Date, Complaint_Text, Closure_Comment, Status |
| Slicers | Month, Team, Category |

## Step 6: Check your results

After cleaning, you should see **779 unique tickets** (793 rows minus 14 duplicates).

| Month | Tickets | Resolved | Open | Payment Solicitation | From the Delhi number |
| --- | --- | --- | --- | --- | --- |
| 2017-10 | 131 | 110 | 21 | 8 | 1 |
| 2017-11 | 133 | 108 | 25 | 10 | 2 |
| 2017-12 | 126 | 112 | 14 | 12 | 3 |
| 2018-01 | 128 | 111 | 17 | 26 | 22 |
| 2018-02 | 132 | 114 | 18 | 34 | 28 |
| 2018-03 | 129 | 105 | 24 | 40 | 35 |

- **Payment-solicitation tickets over 6 months:** 130, from **27 unique caller numbers**.
- **The repeat Delhi number:** `9871204563` appears in **85 complaints in Jan–Mar 2018** (91 across all 6 months), mostly from job seekers in Delhi NCR.
- **Other numbers in 3 or more complaints:** 4 numbers with 3–4 complaints each.
- **Payment-solicitation tickets closed or resolved:** 109, nearly all with an "another portal / no malpractice" comment.
- **Average resolution time:** about 71.7 hours. **SLA within 72 hours:** about 49.5%.
- **Category totals over 6 months:** Payment Solicitation 130, Application Status 94, Unwanted Calls / Emails 90, Profile Update Issue 87, Data Privacy Request 85, Subscription / Billing 81, Login / Account Access 76, Recruiter Not Responding 72, Job Posting Expired 64.

If your numbers don't match, the usual causes are:

- **Too many rows:** you skipped the dedupe step. Remember to sort by `Last_Updated` before `Table.Distinct`.
- **Payment Solicitation split into several lines:** the category cleaning step was missed.
- **Missing October–March dates:** the text dates weren't parsed with `en-GB`.
