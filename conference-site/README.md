# 2027 conference plan

A static site for following the conferences in the 2027 BD budget requests (offices and practice areas).

- `index.html` – the site: month-by-month calendar, conference list, budget by team, and every BD line.
- `data.js` – generated data. Rebuild it when the budget workbooks change:

```
python3 tools/build_data.py PRACTICE_AREA_BD_BUDGET_2027.xlsx OFFICES_BD_BUDGET_2027.xlsx > data.js
```

Open `index.html` in a browser (no server needed). Conference lines are detected from category and event name;
lines for the same event from different teams are combined using the `GROUPS` table in `tools/build_data.py`.
Follows and the planning checklist (registered, travel, hotel, XT approved) are kept in the viewer's browser.
