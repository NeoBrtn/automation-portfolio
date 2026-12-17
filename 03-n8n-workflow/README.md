# 03 · n8n workflow: quote form → Google Sheets → emails

![Preview](preview.png)

## The problem
A small business gets quote requests by email and phone. They get lost, nobody knows which ones were answered, and the big ones aren't spotted quickly.

## The solution
An [n8n](https://n8n.io) workflow ([`quote-request-workflow.json`](quote-request-workflow.json)) that runs on its own:

```
 Quote form ──► Clean & add reference ──► Add row to "Leads" sheet ──┬──► Confirmation email to the customer
 (hosted by n8n)  (Code node)               (Google Sheets)          │
                                                                     └──► Budget > €500? ──yes──► Alert email to the owner
```

1. **Quote form.** n8n hosts a public form with fields for name, email, company, type of need, budget range and details. You can link it from the website.
2. **Clean & add reference.** Trims and normalizes the answers, lowercases the email, timestamps the request and gives it a reference such as `Q-20261217-4821`. Budgets over €500 are marked high priority.
3. **Google Sheets.** Appends one row per request to a "Leads" sheet, which works as a mini-CRM with a `status` column to update by hand.
4. **Confirmation email.** The customer immediately gets an email with their reference.
5. **Owner alert.** High-budget requests trigger an email to the owner, so they can answer first.

The same structure works with other tools. The form can be replaced by Typeform, Tally or a website webhook, the Sheet by Airtable or a CRM such as HubSpot or Pipedrive, and the emails by Slack, Telegram or SMS. The workflow can also be rebuilt in Make or Zapier.

## How to run
1. Start n8n: `docker run -it --rm -p 5678:5678 -v n8n_data:/home/node/.n8n n8nio/n8n`, then open http://localhost:5678.
2. **Workflows → Import from file** → `quote-request-workflow.json`.
3. Create a Google Sheet with a **Leads** tab and this header row:
   `reference | submitted_at | name | email | company | need | budget | details | priority | status`
4. In the **Add row to Leads sheet** node, paste your sheet URL and connect your Google account.
5. In both Gmail nodes, connect your Gmail account and set your own address in **Alert owner**.
6. Activate the workflow and open the form URL shown in the **Quote form** node.
