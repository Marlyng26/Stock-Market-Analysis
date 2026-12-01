# A year of stock prices in one Excel sheet

A ticker can trade heavily all year and still finish close to where it started. I wrote an Excel macro to put those two measures side by side. For each ticker, it shows the change from the first opening price to the last closing price, the percentage change, and total shares traded. Each worksheet also gets its own volume and percentage-change extremes.

[2014 worksheet](Multiple_year_data_2014.png) · [2015 worksheet](Multiple_year_2015.png) · [2016 worksheet](Multiple_year_2016.png)

## Run it in Excel

Use desktop Excel and a copy of your price workbook. The repository includes the macro and screenshots. Supply one worksheet per year, with headers in row 1 and columns A–G in this order: ticker, date, open, high, low, close, volume. Sort by ticker and then date, oldest first.

Paste the [VBA code](VBA%20Challenge.vb) into a standard module, activate the data workbook, and run `analyzeData`. Reserve columns H–P for its output. When a ticker starts at zero, the dollar change is still reported and the percentage is left blank.
