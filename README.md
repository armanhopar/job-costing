# Job costing and margin check

Practice project with made-up data, made with an AI assistant as a learning exercise. The owner of a home-services company asks which jobs actually make money once labor and materials are paid for. This workbook works out the cost and margin of every job and flags the ones below the target.

## What's in the workbook

`job-costing.xlsx` has these sheets:

- **Assumptions**: hourly cost for each of 4 technicians, a 30% labor burden (payroll taxes and benefits), and a 35% target gross margin. The yellow cells can be edited.
- **Jobs**: 60 jobs from Sep to Nov 2026 (job type, technician, labor hours, materials, revenue). Formulas calculate labor cost, total cost, gross profit, margin %, and whether the job is below target.
- **Summary**: revenue, cost, profit and margin grouped by job type and by technician.

Formulas only: INDEX/MATCH for technician rates, SUMIFS, COUNTIFS.

## What it found

- 60 jobs, $143,799.79 revenue, $67,050.43 total cost, 53.4% overall gross margin.
- 8 jobs fall below the 35% target.
- Water heater jobs have the lowest margin of any job type (44.8%) and account for 4 of the 8 weak jobs. Plumbing repair has 3 more.
- Technicians C and D have the lowest margins (48.8% and 46.0%), with 3 weak jobs each.

The next question for the owner would be whether water heater jobs are underpriced or whether the material costs are being entered wrong.

## Rebuild the data

```
pip install openpyxl
python make_data.py
```

All companies, people and numbers are fictional.
