# Karuna Apartment

Mobile app (PWA) for monthly collection, expense and pending dues, backed by Google Sheets.

## Structure
| Folder | Content |
|---|---|
| `apps-script/` | Backend, paste into the Apps Script project of the sheet |
| `docs/` | Mobile app, served by GitHub Pages |

## Sheet layout
- Month tabs such as `Nov-26`: A floor, B name, C payment, D remarks, G/K/L expenses, D2 opening balance, K20 closing balance
- `Pending` tab: A name, B amount, C month

## Backend setup
1. Create the script files from `apps-script/`. Remove the old `Index` HTML file and old `doGet`.
2. Run `karunaAuthorizeDrive`, `karunaSetupTrigger` and `karunaCreateApiKey` once. Copy the key from the log.
3. Deploy as Web app: Execute as **Me**, Who has access **Anyone**. Copy the `/exec` URL.

## App setup
1. GitHub: Settings > Pages > Deploy from a branch > `main` / `docs`.
2. Open the Pages link on the phone and enter the URL and API key.
3. Browser menu > **Add to Home screen** / **Install app**.

Double-tap the title to reset the URL and key.

## Security
Never commit the API key, the web app URL or resident data. Anyone holding both the URL and key can edit the sheet. Run `karunaCreateApiKey` again to replace a leaked key.
