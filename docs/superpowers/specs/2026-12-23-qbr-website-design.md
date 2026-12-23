# Retail QBR Builder website: design

**Requested in chat, 2026-12-23:** a public website like CPG Market Pulse, with the import, filtering and polish of the Promo Lift Simulator, that shows the results on the page. PowerPoint and Excel become optional.

## Decisions
- **Python only.** The page draws; `src/web_report.py` does the arithmetic. Uploads run the same `src/` code in the browser through Pyodide, so there is no server and files stay on the visitor's computer.
- **Opens on a finished review.** Both samples are built ahead of time, so nothing downloads until someone imports files.
- **Same family as its siblings:** ink green, shelf grey and tag yellow. Its own signature is the shelf: products stack above the rail when sales grew and hang below it when they fell.
- **Growth compares equal halves.** With an odd number of weeks the middle one is left out, here and in the deck.

## Approaches considered
- **Static page plus Pyodide (picked):** free on GitHub Pages, reuses the code, private.
- **Hosted Streamlit:** needs a server that sleeps, and visitors would upload their files to it.
- **JavaScript rewrite:** fast, but every calculation would exist twice.

## Not included
Accounts, saving reviews between visits, and AI-written text.
