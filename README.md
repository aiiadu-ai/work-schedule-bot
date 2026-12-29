# work-schedule-bot

A small Telegram bot that tells one person when they work, based on a color-coded Excel schedule kept in OneDrive.

## Why

The schedule lives in a spreadsheet where the **fill color** carries meaning: a dark cell is a confirmed shift, a light one is a "maybe". Opening it on a phone and decoding colors every evening is annoying. The bot does that instead and answers in a friendly tone.

## Features

- Buttons for **today**, **tomorrow**, **next week** and **next shift**
- Daily message about tomorrow at 20:00 (Europe/Kyiv)
- **New month** button: builds the next month's sheet from the last filled one, after a yes/no confirmation
- Answers only the two Telegram IDs from the config and ignores everyone else
- Plain Python, no LLM at runtime

The bot's messages and buttons are in Russian; the spreadsheet uses Ukrainian month names.

## How it works

```mermaid
flowchart LR
    U[Telegram user] <--> B[bot.py]
    T[20:00 daily job] --> B
    B --> P[phrases.py<br/>picks reply texts]
    L[phrases.local.json] -.-> P
    B --> S[schedule.py<br/>reads shifts and colors]
    B --> N[newmonth.py<br/>creates next month]
    S -- rclone copy --> O[(OneDrive<br/>.xlsx)]
    N <-- backup, then upload --> O
    C[.env + config.json] -.-> B
```

Writing back to OneDrive is deliberately careful: the original is copied to `backup/` first, and the upload is cancelled if the file changed in the meantime.

## Stack

- Python 3 (developed on 3.14)
- [python-telegram-bot](https://python-telegram-bot.org/) with JobQueue
- [openpyxl](https://openpyxl.readthedocs.io/)
- [rclone](https://rclone.org/) for OneDrive
- systemd user service

## Setup

1. Create a bot with [@BotFather](https://t.me/BotFather) and configure an rclone remote for OneDrive (`rclone config`).
2. Install:

   ```bash
   git clone https://github.com/aiiadu-ai/work-schedule-bot.git
   cd work-schedule-bot
   python3 -m venv .venv
   .venv/bin/pip install -r requirements.txt
   cp .env.example .env
   cp config.example.json config.json
   cp phrases.example.json phrases.local.json
   chmod 600 .env config.json phrases.local.json
   ```

3. Fill in `.env`:

   | Variable | Meaning |
   |---|---|
   | `BOT_TOKEN` | token from BotFather |
   | `RECIPIENT_ID` | Telegram ID that gets the daily message |
   | `OWNER_ID` | optional second ID allowed to use the bot |

4. Fill in `config.json`:

   | Key | Meaning |
   |---|---|
   | `remote_folder` | rclone path to the folder with the schedule |
   | `file_pattern` | schedule file name, wildcards allowed |
   | `sheet_names` | spellings of the person's name in the sheet, lowercase |
   | `recipient_name` | how the bot addresses them |

5. Optionally rewrite the replies in `phrases.local.json` (ignored by git). `{name}` is replaced with `recipient_name`, `{when}` and `{status}` in `next_shift` with the shift date and status. Keep at least two variants in every list except `sendnow_done`.

6. Run:

   ```bash
   .venv/bin/python bot.py             # polling + daily job
   .venv/bin/python bot.py --send-now  # send "tomorrow" once and exit
   ```

7. Optional, run as a service (the unit expects the repo in `~/work-schedule-bot`):

   ```bash
   cp work-schedule-bot.service ~/.config/systemd/user/
   systemctl --user daemon-reload
   systemctl --user enable --now work-schedule-bot
   loginctl enable-linger   # keep it running after logout
   ```

## Expected spreadsheet layout

- One sheet per month, named in Ukrainian, optionally with a year (`березень` or `березень 2027`)
- Row 2: day numbers starting at column D; row 3: weekday labels (`пн`, `вт`, ...)
- Column C: names; a number above 0 in a day cell means a shift
- Dark fill = confirmed, light or no fill = maybe
- For **New month**: people in rows 4-8 and a totals column with `=SUM(D4:...)`

## Screenshots

Rendered from demo data: a made-up schedule and the sample phrases, with replies produced by the bot's own code.

<img src="docs/screenshots/chat.png" width="380" alt="Bot replies and keyboard (demo render)">

![Schedule sheet with fake data](docs/screenshots/sheet.png)

## What I learned

- Reading meaning from Excel formatting: theme colors, tints and merged cells are trickier than cell values
- "No data" and "day off" are different answers, and the bot should not guess
- Writing to a shared file safely: confirmation, backup, change check before upload
- Keeping tokens out of logs, since HTTP libraries print request URLs
- Separating private data from code before publishing
