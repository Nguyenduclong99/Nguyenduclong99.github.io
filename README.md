# Andrew Nguyen: data cleanup, reports and small scripts

Source of the services page, plus three working demos. The page runs the same demo code in the browser.

| Demo | Problem | Result |
|---|---|---|
| [Contact cleanup](demos/contact-cleanup) | Mixed phone formats, capitals and duplicates | One row per contact, doubtful cells marked |
| [Price table](demos/price-table) | Product data locked in a web page | One table, missing values marked |
| [Monthly report](demos/monthly-report) | Order lines with three date formats | Revenue per month and product, unreadable lines listed |

Run them with Node.js 20.11 or newer, no packages needed:

```
node demos/run.js
```

All names, numbers and prices in the input files are made up. These are samples made to show the method, not work for a past client. AI tools were used to build them.
