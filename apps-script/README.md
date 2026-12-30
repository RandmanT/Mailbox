# Jobs page server (Google Apps Script)

`Code.gs` is the server for the jobs page in `docs/`. It lives in an Apps Script
project in the business Google account, deployed as a web app (run as you,
access Anyone). It only answers a phone that has entered the PIN.

The PIN is never stored here. Set `NEW_PIN` in the Apps Script editor and run
`setPin` there; leave it blank in this copy.

The older Render/Node app at the top of this repo is untouched.

## Expenses

Receipt photos from the Expenses screen are read by Google's Gemini (free tier)
and wait on a review screen; nothing goes into the Expenses tab until it is
saved there. Store email receipts sent to the account's `+receipts` address,
or from Lowe's and Home Depot, are read every 15 minutes the same way. The
Gemini key goes in the Script Property `GEMINI_API_KEY`, never in this file.
Run `setupExpenses` once after adding the key.
