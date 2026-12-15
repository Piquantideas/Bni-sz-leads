# China leads intake

Web form for the BNI Abundance Singapore team to submit contacts met in China: WeChat profile screenshots, pasted profile text and notes.

- Screenshots are saved to each member's Uploads folder in Google Drive (China Leads 2026 - BNI Abundance).
- Each submission adds one row to the Intake tab of the China Leads Tracker 2026 sheet.
- The page shows only how many submissions each member has sent, never lead details.

The Apps Script in `apps-script/SaveLeads.gs` runs from the tracker sheet as a web app. Its `/exec` URL is set as `SAVE_URL` at the top of the script in `index.html`. If the Apps Script is redeployed as a new deployment, update that URL.

The page is marked `noindex` so search engines don't list it.

Live page: https://piquantideas.github.io/bni-sz-leads/
