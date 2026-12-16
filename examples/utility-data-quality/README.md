# Campus Utility Data Quality Demo

Campus utility teams use both meter readings and billing records to monitor energy usage. This demo compares the two sources and writes an exception queue for review. All records are synthetic. The design draws on public descriptions of campus utility monitoring at the University of Iowa and EnergyCAP's documentation on missing and overlapping bills.

- [University of Iowa Energy Control Center](https://facilities.uiowa.edu/energy-control-center)
- [EnergyCAP report on missing and overlapping bills](https://helpcenter.energycap.com/um/reports/ssrs/report-17)

## Run

```sh
python3 utility_audit.py bills.csv meter_readings.csv exceptions.csv
```

Dates use inclusive starts and exclusive ends. Inputs are daily electric meter readings and billed usage in kWh. The default variance threshold is 1 kWh. The sample produces five exceptions across duplicate periods, gaps, overlaps, usage variances, and incomplete readings. A complete period with matching totals produces no exception. Re-running replaces the output with the same result.

This prototype flags duplicate periods for review, including potential rebills. It leaves the inputs untouched. It assumes meters are already mapped across the two systems. Handling rebill versions and production connectors would require source identifiers and business rules from the utility operator.
