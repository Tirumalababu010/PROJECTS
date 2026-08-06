# Daily RSS Digest via Email (n8n Workflow)

An n8n automation workflow that checks a public RSS feed every morning,
grabs the top 5 latest items, formats them into an HTML digest, and emails
it automatically.

## Flow
`Schedule Trigger (8 AM daily)` → `RSS Read` → `Limit to Top 5` → `Format Digest (Code node)` → `Send Email`

## How to use
1. Open your n8n instance (cloud or self-hosted).
2. Create a new workflow → menu (⋮) → **Import from File** → select `rss_email_digest.json`.
3. Open the **Send Email** node and add your SMTP credentials (Settings → Credentials → New → SMTP). Gmail works with an [App Password](https://myaccount.google.com/apppasswords).
4. Update `fromEmail` / `toEmail` in that node to your own address.
5. Swap the RSS URL in the **RSS Read** node for any feed you want (defaults to Hacker News: `https://news.ycombinator.com/rss`).
6. Click **Execute Workflow** to test manually, then toggle **Active** to let it run on schedule.

## Verified before delivery
- JSON syntax validated
- Workflow structure checked against n8n's node/connection schema (every connection points to a real node, no orphan nodes, no duplicate IDs)
- The embedded JavaScript in the Code node syntax-checked with Node.js

## Honest limitation
This was built and validated without a live n8n instance available in this
environment, so the JSON structure and code are verified correct, but the
*live* run (actually connecting to Gmail/SMTP and sending mail) needs to be
tested on your own n8n account — that part depends on credentials only you
have.
