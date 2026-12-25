# Move the alarm to Google (about 10 minutes, free)

Do this on a computer, signed in to the Google account that should get the mails.

1. Open https://script.google.com and choose **New project**. Name it `Plant Alarm`.
2. Open **Project Settings** (gear) and tick **Show "appsscript.json" manifest file in editor**.
3. In the editor, replace everything in `Code.gs` with the text of `google/Code.gs`, and everything in `appsscript.json` with the text of `google/appsscript.json`. Save.
4. Choose the function `setup` at the top and press **Run**. Google asks for permission. It is your own script, so it shows "Google hasn't verified this app": choose Advanced, then Go to Plant Alarm. It asks to send mail as you, run on a schedule, contact an outside service (only used for AI) and see your address. It does not ask to read your mail or files.
5. A mail "Plant PH01 alarm is set up" arrives.
6. **Deploy > New deployment > Web app**. Execute as: **Me**. Who has access: **Anyone**. Copy the address that ends with `/exec`. "Anyone" lets the plant computer reach it; every message without its signature is refused.
7. On the Mac, double-click `schedule/connect_google_alarm.command` and paste the address. It tests the address first and changes nothing if the test fails.
8. After the next good run, switch off the four Plant workflows in n8n.

To go back: `python3 code/connect_alarm.py --undo`

AI words are optional. Without them the daily summary uses the plain sentences written by Python. To add them, make a key at console.anthropic.com, and save it yourself in Project Settings > Script properties as `AI_KEY`. Never put it in a file or a chat.

After you change `Code.gs`: Deploy > Manage deployments > Edit > New version. The address stays the same.
