# Jobs page server (Google Apps Script)

`Code.gs` is the server for the jobs page in `docs/`. It lives in an Apps Script
project in the business Google account, deployed as a web app (run as you,
access Anyone). It only answers a phone that has entered the PIN.

The PIN is never stored here. Set `NEW_PIN` in the Apps Script editor and run
`setPin` there; leave it blank in this copy.

The older Render/Node app at the top of this repo is untouched.
