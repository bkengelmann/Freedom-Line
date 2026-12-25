# Freedom Line

A private financial independence tracker for the phone.

- **Freedom:** years-to-freedom countdown, freedom number, savings rate, what-if sliders (spend less, save more, pay extra on debts), milestones and Coast FI.
- **Debts:** promo-aware payoff plan (avalanche or snowball too), promo-ending warnings, debt-free date, mortgage and home equity. Paid-off payments roll into the countdown. When a workbook update moves the debt-free date later, the app says why (a smaller monthly payment total, more debt, or a rate or promo change).
- **Goals:** savings pots with monthly amounts to hit a due date.
- **Check-ins:** monthly balances, cash, debt and net worth.
- **Plan:** income, spending, assumptions, passcode lock with Face ID, backup and restore.
- **Workbook:** update everything from an Excel workbook (.xlsx or .xlsm) with Plan, Debts and Net worth tabs, or a single "Freedom Line" sheet. Read on the phone and never uploaded. A banner nudges you when it's been a month, and `reminder.ics` adds a repeating calendar reminder on the 1st.

All numbers stay on the device (browser storage). Nothing is sent anywhere. Use Backup in Plan to keep a copy.

**Send from a computer:** open `send.html` on the computer that has the workbook and pick the file. The page reads it in the browser (nothing is uploaded) and shows one or more QR codes; in the app, tap Scan from computer and point the phone at the screen.

Pinch and double-tap zoom are off, so taps never zoom the page.

Add it to the iPhone Home Screen from Safari: Share > Add to Home Screen.

Uses [qrcode-generator](https://github.com/kazuhikoarase/qrcode-generator) (MIT) on the send page and [jsQR](https://github.com/cozmo/jsQR) (Apache 2.0) for the in-app scanner.
