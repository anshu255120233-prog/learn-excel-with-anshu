# Learn Excel with Anshu: upload and setup

## A. Upload checklist (all 20 files, all in the SAME place, no sub-folders)
index.html, style.css, config.js, data.js, engine.js, app.js, topics.js, progress.js, sim.js, contact.js, main.js,
simulator.html, simulator.css, simulator-engine.js, simulator-sheet.js, simulator-lab.js, simulator-menus.js, simulator-extras.js, simulator-objects.js, simulator-main.js

If the page is blank or half-working, a yellow box at the bottom now names the missing file.
Upload every file, Commit, wait 1 to 2 minutes, then press Ctrl+F5.

## B. Works without any upload: `learn-excel-with-anshu.html`
That single file contains the whole site. Double-click it to use the site offline. (The contact form needs the real website.)

## C. Connect the contact form (pick ONE)
### Formspree (easiest)
1. Sign up at formspree.io, click **New Form**, use your own email.
2. Copy the form address, like `https://formspree.io/f/abcd1234`.
3. Paste it into `config.js` at `formspree.endpoint`. Keep `provider: "formspree"`.
4. In the Formspree dashboard turn on the spam protection (CAPTCHA) options. Send yourself a test message.

### EmailJS
1. Sign up at emailjs.com, add an Email Service, copy its Service ID.
2. Create a template that uses `{{from_name}}`, `{{reply_to}}`, `{{type}}`, `{{message}}`. Copy the Template ID.
3. Copy your PUBLIC key (never the private key).
4. In `config.js` set `provider: "emailjs"` and fill `serviceId`, `templateId`, `publicKey`.

These values are public by design. Never put passwords or private keys in any file.

## D. Progress
Saved in each visitor's own browser (localStorage key `lw-progress-v1`). Clearing browser data or using another device starts from 0.
