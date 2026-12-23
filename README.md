# Invoice Draft DE

Create a German net-cost draft in PDF and Excel from one plain-text message. Designed for small trades teams who want to check quantities and prices before issuing an invoice. No Office, AI key or database required.

## Offline demo

Use Python 3.11+ in a virtual environment. From this directory run

    python -m venv .venv
    source .venv/bin/activate
    python -m pip install -r requirements.txt
    python invoice.py
    python -m unittest -v

On Windows PowerShell activate with `.venv\Scripts\Activate.ps1`. The demo writes a new folder under output with a net total of EUR 285.00 and a demo gross total of EUR 339.15. To use your own input run `python invoice.py path/to/input.txt` with a UTF-8 file outside the repository.

    Musterbetrieb (Demo)
    Wände streichen | 12,5 | 18
    Sockelleisten montieren | 8 | 7,50

First line is the recipient. Each of 1–10 lines contains description, quantity and unit price in EUR separated by pipes. Use short Western European labels (up to 40 characters, subject to print width), positive values, up to three decimals for quantity and two for price. Use comma or point without grouping. Each line rounds half up to cents before summing. Excel stores a snapshot. Regenerate after edits.

## Optional Telegram mode

Use a dedicated test bot with polling enabled and no webhook. Set BOT_TOKEN and OWNER_ID (your positive numeric Telegram user ID) in the process environment through your local secret manager. Run `python invoice.py --telegram`. Send /start in a private chat, then paste the sample above. Stop with Ctrl+C. Only the configured sender in their own private chat gets a reply. Telegram processes messages and files. Use fictional data. Temporary exports are deleted after processing, but Telegram retains chat history. Delivery is best effort. A failed transfer may require resending.

## Scope and contributions

All addresses, dates, tax identifiers and bank details are fixed fictional placeholders. The sample assumes 19% VAT for illustration only. This prototype does not issue invoices, determine VAT, reserve invoice numbers, archive documents or support voice. Live Telegram delivery remains unverified. For changes, add a regression test and use synthetic fixtures only. Never commit credentials, customer files or generated exports.
