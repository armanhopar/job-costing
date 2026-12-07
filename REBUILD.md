# Rebuild it yourself (about 1 hour)

## Setup

1. Open `job-costing.xlsx`, then save a copy as `my-rebuild.xlsx`.
2. On **Jobs**, delete columns H to L. Delete the **Summary** sheet. Keep **Assumptions**: technician rates in B2:B5, labor burden 30% in B7, target margin 35% in B8.

## Step 1. Cost and margin for each job (Jobs sheet, row 2, then copy down to row 61)

| Column | Formula | In plain words |
|---|---|---|
| H Labor cost | `=E2*INDEX(Assumptions!$B$2:$B$5,MATCH(D2,Assumptions!$A$2:$A$5,0))*(1+Assumptions!$B$7)` | hours × that technician's hourly rate × 1.30 (payroll taxes and benefits) |
| I Total cost | `=H2+F2` | labor + materials |
| J Gross profit | `=G2-I2` | revenue − total cost |
| K Margin % | `=IF(G2=0,0,J2/G2)` | profit as a share of revenue |
| L Below target? | `=IF(K2<Assumptions!$B$8,"Yes","No")` | is the margin under 35%? |

**Check by hand:** JOB-5210 is 3 hours × $32 × 1.30 = $124.80 labor. $124.80 + $371.29 materials = $496.09 cost. Revenue is $520.89, so the margin is 4.8%. Below target.

## Step 2. Summary by job type

- Jobs: `=COUNTIF(Jobs!$C$2:$C$61,"Water heater")`
- Revenue: `=SUMIFS(Jobs!$G$2:$G$61,Jobs!$C$2:$C$61,"Water heater")`
- Cost: same formula, using column I
- Margin: (revenue − cost) / revenue
- Jobs below target: `=COUNTIFS(Jobs!$C$2:$C$61,"Water heater",Jobs!$L$2:$L$61,"Yes")`

**Check yourself:** overall 53.4% margin. 8 jobs are below target, and 4 of them are water heater jobs.

## Questions you should be able to answer

1. **What is labor burden?** Extra cost on top of wages, such as payroll taxes and benefits. Here it's 30%.
2. **Why is JOB-5210 a problem?** It was priced too low. After labor and materials it barely made any money.
3. **What would you ask the owner?** Are water heater jobs underpriced, or are the material costs being entered wrong?
4. **What happens if you change the target to 40%?** More jobs get flagged. Every flag updates automatically.
