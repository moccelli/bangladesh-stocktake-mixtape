# Bangladesh CGIAR Innovation Stocktake – website

## What's here
- `index.html` – the whole website (layout, styles, charts, filters). Open in any text editor.
- `data/stocktake.json` – the data the site displays. Generated, don't edit by hand.
- `build/extract.py` – turns the Excel workbook into `data/stocktake.json`.
- `build/year_fills.csv` – release years added from outside sources (edit freely).
- `build/cgiar_role_review.xlsx` – CGIAR role review: fill the 'Team decision' column to confirm or change a role.
- `build/make_review.py` – regenerates the review workbook from the data.
- `build/workshop.json` (made by `build/workshop_data.py`) – findings from the stakeholder workshop of 6 Oct 2025, shown in the Workshop section.

## Update the data after editing the Excel workbook or year_fills.csv
Needs Python 3 with openpyxl (`pip install openpyxl`). From this folder:

    python build/extract.py "Bangladesh_Stocktake.xlsx" data/stocktake.json build/year_fills.csv build/cgiar_role_review.xlsx build/workshop.json

Keep the sheet names and column order of the workbook the same.

## Preview locally
The page loads its data file, so open it through a small local server rather than double-clicking:

    python -m http.server 8000
    # then visit http://localhost:8000

## Publish on GitHub Pages (like the rice variety register)
1. Create a GitHub repository and upload `index.html` and the `data/` folder.
2. Settings → Pages → Deploy from branch → main / root.
3. The site appears at https://<your-username>.github.io/<repo-name>/

## Common edits in index.html
- Title, intro text, citation: search for the text you see on the page and change it.
- Colours: the `:root{ ... }` block at the top. CGIAR brand: `--accent` #06604B green, `--band` #033529 dark, `--mint` #58FBD4.
- Section text (Methods, Data & citation): plain HTML near the bottom of the <main> block.
