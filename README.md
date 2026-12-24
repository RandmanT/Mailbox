# College Dude Mailbox Repair CRM

A small CRM for College Dude Mailbox Repair (mymailboxneedshelp.com), built on
a Google Sheet and Google Apps Script, with the jobs page served by GitHub Pages.

## How it fits together

- **Website form:** a Google Form embedded on the GoDaddy site. Answers land in
  the business Google Sheet.
- **Alerts and incoming texts (Apps Script, stage 1):** emails both owners when a
  request comes in, and saves texts sent to the Twilio number to the sheet's
  Texts tab. Deployed with access Anyone so Twilio can reach it.
- **Jobs page server (`apps-script/Code.gs`):** a separate Apps Script project
  that reads and writes the Jobs and Steps tabs. It answers only a phone that
  has entered the PIN.
- **Jobs page (`docs/index.html`):** the phone-friendly page, served by GitHub
  Pages from the `docs` folder.

## Notes

- No customer data and no PIN are kept in this repo.
- Workflow steps live in the sheet's Steps tab, so they can change without code.
