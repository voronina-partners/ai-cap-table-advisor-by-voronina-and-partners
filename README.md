# AI Cap Table Advisor by Voronina & Partners

Model the impact of your equity decisions before you commit.

AI Cap Table Advisor guides a startup founder through a consultation on equity and fundraising decisions: SAFEs, convertible notes, ASAs, BSA AIR, term sheets, option pools, and equity for co-founders, employees and advisors. It then models how ownership changes through Pre-Seed, Seed and Series A in an Excel model with up to three scenarios.

It is based on the methodology and professional experience of Tetiana Voronina, founder of [Voronina & Partners](https://voronina-partners.github.io), a founder-led fundraising advisory boutique.

## How to start

Open a new chat and paste:

> Connect me with AI Cap Table Advisor by Voronina & Partners

File creation must be turned on in your Claude settings, because the advisor delivers the model as an Excel file.

## What happens in the consultation

1. The advisor asks which decision you are facing, for example a new SAFE, a priced round, an option pool top-up or equity for a new co-founder.
2. You can upload your documents (cap table, SAFEs, term sheets, side letters) or answer from what you know.
3. The advisor confirms every input with you, points out contradictions and gaps, and explains the consequences of each decision as they come up.
4. It calculates a Base Case, discusses the results with you, and can compare up to two alternative scenarios.
5. You receive one Excel file with all agreed scenarios, a consultation summary, observations and a list of points to clarify.

The founder makes every decision. The advisor explains trade-offs and recommends; it does not promise fundraising outcomes.

## What the plugin contains and runs

- `skills/ai-cap-table-advisor/SKILL.md`: the consultation method and modelling rules.
- `skills/ai-cap-table-advisor/references/voice.md`: the approved wording the advisor uses.
- `skills/ai-cap-table-advisor/assets/cap_table_template.xlsx`: the Excel model template. It is never modified; each consultation works on a copy.
- `skills/ai-cap-table-advisor/scripts/xlsx_io.py`: a Python script that writes the confirmed inputs into a copy of the template, recalculates it with LibreOffice (`soffice --headless`) and checks the results. It needs the Python package `lxml` and LibreOffice in the environment where Claude runs code.

The plugin makes no network requests and sends no data anywhere. It has no hooks, no MCP servers and no background processes.

## Your data

Voronina & Partners has no access to the documents or information you share in your conversation. Privacy policy: https://voronina-partners.github.io/privacy/ai-cap-table-advisor.html

## Important

This is a financial modelling tool. It is not legal, tax or investment advice, and it does not prepare legal documents.

## Support

Questions, issues and suggestions: [tetiana.eloquens@gmail.com](mailto:tetiana.eloquens@gmail.com)

For individual fundraising preparation, contact Tetiana Voronina through the [Voronina & Partners website](https://voronina-partners.github.io/#contact).

## Licence

Free to use under the terms in [LICENSE](LICENSE). Resale, redistribution of modified copies and removal of the Voronina & Partners brand are not permitted.

© 2026 Tetiana Voronina. All rights reserved.
