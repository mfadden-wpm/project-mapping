# 2027 conference plan

A static site for following the conferences in the 2027 BD budget requests (offices and practice areas).

- `index.html` – the site: month-by-month calendar, conference list, budget by team, and every BD line.
- `data.js` – generated data. Rebuild it when the budget workbooks change:

```
python3 tools/build_data.py PRACTICE_AREA_BD_BUDGET_2027.xlsx OFFICES_BD_BUDGET_2027.xlsx --only D26 --add-attendee "Matthew Fadden" --me "Matt" > data.js
```

`--only D26` limits the site to the Miami office, and `--add-attendee` also pulls in lines from other sheets
(here the RRP and Forensics practice areas) whose attendees name that person. `--me` adds names (whole words) that
mark a line as yours; your non-conference BD then appears on the calendar, in an all-year row for recurring items,
and on the My BD tab. That is the current build. Leave it off for every office and practice
area, or pass a comma-separated list of sheet prefixes (e.g. `--only D26,Forensics`). With one sheet, the site
shows attendees instead of team names and replaces the Teams tab with a budget-by-category view.

Open `index.html` in a browser (no server needed). Conference lines are detected from category and event name;
lines for the same event from different teams are combined using the `GROUPS` table in `tools/build_data.py`.
Follows and the planning checklist (registered, travel, hotel, XT approved) are kept in the viewer's browser.
