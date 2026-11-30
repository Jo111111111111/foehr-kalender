# foehr-kalender

Booking calendar for the family apartment on Föhr, shared by four sisters.
First come, first served, and nights are counted per sister per year for the cost split.

## Files

| File | Where it runs |
| --- | --- |
| `index.html` | The booking page, hosted on GitHub Pages. Plain HTML/CSS/JavaScript, no build step. |
| `Code.gs` | The backend, a Google Apps Script bound to the Google Sheet "Föhr Kalender". Copy it into the Apps Script editor; it does not run from here. |

## Working on it

- Open `index.html` in a browser. It uses the real Google Sheet. To try things safely, add `?demo` to the address (for example `index.html?demo`): it then runs in **demo mode** with sample data, and nothing is saved.
- After changing `Code.gs`, paste it into Apps Script, then go to Deploy → Manage deployments → Edit → Version "New version" → Deploy.
