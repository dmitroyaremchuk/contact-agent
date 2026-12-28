# Contact Search Agent

[Українською](README.uk.md)

Finds realtors, investment agencies and developers in Spain and Bali, collects their contacts, and removes duplicates and empty records.

## Output (`data` folder)

The folder appears after the first run. It is not in the repository because it holds contact data.

| File | What it is |
|---|---|
| `contacts.xlsx` | contact table |
| `index.html` | client page with search, filters and WhatsApp buttons; opens in a browser |
| `contacts.csv` | the same data for a CRM or n8n |
| `state.json` | the agent's memory: companies found, and those rejected with the reason |

The table and the client page are in Ukrainian.

## Usage

Requires Python 3.10+ and [Claude Code](https://claude.com/claude-code), signed in.

    ./run.sh              # collect contacts up to the target in config.json
    ./run.sh --add 10     # find 10 more new contacts
    ./run.sh --recheck    # check all known sites again

The first run installs the libraries.

## How it works

1. **Search.** Claude runs several web searches per topic and returns company names and websites.
2. **Crawl.** The code opens up to 6 pages per site with a 1-second pause and follows `robots.txt`.
3. **Extract.** Phones, WhatsApp, emails and social links are taken by code, not by the model, so the model cannot invent them. WhatsApp is recorded only if the site links to it.
4. **Validate.** Phone format, a mail server for the email domain, at least 3 mentions of the region on the site, and at least 2 contact channels.
5. **Deduplicate.** A shared domain, phone, WhatsApp, email or social profile means the same company.
6. **Loop.** If there are fewer contacts than the target, the agent moves on to the next search topics.

## Settings (`config.json`)

- `targets`: how many contacts are needed (`ES` Spain, `ID` Bali)
- `searches`: search topics
- `model`: Claude model used for search

## Daily runs without a computer

1. Put the project in a **private** GitHub repository. In a public one the daily run is skipped, so that contacts do not become public.
2. Run `claude setup-token` and add the token in Settings → Secrets → Actions as `CLAUDE_CODE_OAUTH_TOKEN`.
3. The agent will run daily at 06:00 UTC (`.github/workflows/daily.yml`). The result is in the Actions tab, in the `contacts` artifact.

## Limitations

- Sites that block automated access are skipped.
- "Site language" is the language of the pages, not a guarantee that a manager speaks it.
- Claude determines the company type and city from search results.
- The contacts are public, but GDPR and platform rules apply to outreach.
