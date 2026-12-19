# China leads intake

Web form for the BNI Abundance Singapore team to submit contacts met in China: WeChat profile screenshots, pasted profile text and notes.

- Screenshots are saved to each member's Uploads folder in Google Drive (China Leads 2026 - BNI Abundance).
- Each submission adds one row to the Intake tab of the China Leads Tracker 2026 sheet.
- The page shows only how many submissions each member has sent, never lead details.

The Apps Script in `apps-script/SaveLeads.gs` runs from the tracker sheet as a web app. Its `/exec` URL is set as `SAVE_URL` at the top of the script in `index.html`. If the Apps Script is redeployed as a new deployment, update that URL.

The page is marked `noindex` so search engines don't list it.

Live page: https://piquantideas.github.io/Bni-sz-leads/

## Follow-up dashboard

`dashboard/` is the China Leads 2026 follow-up dashboard for the power team: overview, lead database with filters and a follow-up pop-up for each lead, engagement strategy, and opportunities for other BNI Abundance members.

- The page holds no lead data. After the team password is entered, it loads the Leads tab of the consolidated master sheet live from the Apps Script.
- Follow-up updates saved from a lead's pop-up go to that lead's row (Follow-up status to Next action date), and each save is also logged in the master sheet's Follow-up log tab.
- The password is checked by the Apps Script against the `TEAM_KEY` script property. It is not stored in this repository.
- The BNI Abundance member list in the page comes from the chapter's public member list on bni-singapore.com.

Live dashboard: https://piquantideas.github.io/Bni-sz-leads/dashboard/
