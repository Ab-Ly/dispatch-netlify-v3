
Netlify pack v6 - corrected

- site/index.html : frontend using localStorage key 'dispatch_entries_v1', CA UI and Export button
- netlify/functions/generate-export.js : serverless function that filters by date and produces sheets:
  - History (filtered)
  - DailyDetails (grouped by date)
  - Recap (per location)
  - CA_Par_Emplacement (PISTE, CENTRE BOSCH, TOTAL)
- netlify.toml & package.json included

Deploy: push to GitHub and connect to Netlify. The function is available at /.netlify/functions/generate-export
