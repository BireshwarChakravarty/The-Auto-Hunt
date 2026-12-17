# The Auto Hunt

A free, step-by-step guide to automating your job search with Claude and LinkedIn job alerts. It includes setups that keep running in the cloud while your computer is off.

Open `index.html` in a browser. To host it with GitHub Pages (**Settings → Pages → Deploy from a branch → main / root**), the repository must be public, or on a paid GitHub plan.

## What's inside

| Path | What it is |
|---|---|
| `index.html` | The website (built from `src/index.html`) |
| `robot/JobHuntRobot.gs` | Google Sheets robot: reads your job-alert emails, scores jobs with Claude, emails a digest, drafts tailored applications. Runs on Google's servers |
| `prompts/` | Prompt library: brief, master CV, project instructions, daily and weekly scheduled tasks, tailoring, outreach, interview prep |
| `examples/daily-job-hunt.yml` | GitHub Actions workflow that runs a daily job search with Claude Code |
| `tools/build.mjs` | Inlines the prompts and code into the page: `node tools/build.mjs` |

## The paths

- **A · Claude app (no code):** a Project, the Gmail, Google Drive, Indeed, Dice and ZipRecruiter connectors, and a Cowork scheduled task.
- **B · Google Sheets robot:** copy and paste one Apps Script plus a Claude API key.
- **C · Zapier, Make or n8n:** Gmail trigger → Claude → Google Sheets → email.
- **D · Claude Code:** career-ops, cloud scheduled tasks, GitHub Actions.

None of them logs in to LinkedIn, scrapes it or applies for you. LinkedIn's User Agreement prohibits bots and scrapers. LinkedIn comes in through its own job-alert emails and your data export, and you press Apply.

Facts checked on 17 December 2026. The site lists its sources. MIT licence.
