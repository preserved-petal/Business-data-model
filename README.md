# Preserved Petals — Business Model & Planning Studio

Complete owner-review analysis, 90-day execution plan, 17-page PDF, editable Excel model and an interactive financial planner.

- [Online platform](https://preserved-petal.github.io/Business-data-model/)
- [Read the entire analysis](https://preserved-petal.github.io/Business-data-model/analysis/preserved-petals-2026-11-28/preserved-petals-business-model.html)
- [Interactive financial planner](https://preserved-petal.github.io/Business-data-model/planner.html)
- [17-page PDF](analysis/preserved-petals-2026-11-28/preserved-petals-business-model.pdf)
- [Editable Excel workbook](analysis/preserved-petals-2026-11-28/preserved-petals-financial-model.xlsx)

The workbook includes Readme, Inputs, Unit Economics, Monthly Scenarios, Quote Calculator, Order Ledger and Sources. The complete supporting package lives in `analysis/preserved-petals-2026-11-28/`: catalogue snapshot, source register, scenario CSV, baseline assumptions, previews and report-generation scripts.

## Status and interpretation

Prepared 28 November 2026. **Provisional owner-review draft, not actual business performance or a forecast.** Validate city, demand, supplier prices, maker time, overhead and shipping before committing. Store prices and policies are unchanged.

The browser planner recalculates unit economics, monthly scenarios, productive capacity and corporate quotes. Changes stay in the tab; export CSV to keep current inputs and results. Excel downloads retain the original baseline. Maker labour is already included in unit costs; avoid counting it twice in fixed costs. Collection reserve is a contingency, not an asserted UPI fee. Corporate quantities are gift units, not customer counts. Zero or negative contribution has no viable break-even. Capacity warnings must be resolved before treating a scenario as executable.

## Run and validate

The site is buildless HTML/CSS/JavaScript. Serve this directory over HTTP (for example `python3 -m http.server 8000`) and visit localhost:8000. No backend, API keys, paid service or build step is required. GitHub Pages serves `main` from `/`.

Run `npm test` with Node 18+ for scenario, quote and invalid-input checks. Optional browser checks use Playwright 1.62.1; install development dependencies with `npm install` and its Chromium browser with `npx playwright install chromium`.

To rebuild the original analysis, install `requirements.txt`, run `python3 analysis/preserved-petals-2026-11-28/build_business_model.py`, then run `node analysis/preserved-petals-2026-11-28/render.cjs` to render the PDF. Review generated files and assumptions before publishing changes.
