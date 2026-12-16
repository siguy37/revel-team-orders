# Revel Team Orders: going live

The page works in two modes. With no backend it saves orders in one browser only (preview). Connect it to a Google Sheet and every link works for everyone, and submitted orders email admin@ automatically.

## 1. Create the order sheet (5 minutes)
**Status: live.** The sheet "Revel Team Orders" (simon@eatrevelkitchen.com Drive) and the "Revel Team Orders Backend" Apps Script are set up, and index.html points at the backend. The steps below are for rebuilding it.

1. In Google Drive, create a new Google Sheet named **Revel Team Orders**.
2. Extensions › **Apps Script**. Delete what's there, paste all of `Code.gs`, click Save.
3. Click **Deploy › New deployment** › gear icon › **Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone**
4. Click Deploy, approve the Google permissions (Sheets, Gmail send, Drive for tax forms), and copy the **Web app URL**.

The sheet fills itself: an **Orders** tab and an **Items** tab appear on the first order.

## 2. Connect the page
Open `index.html`, find `const BACKEND_URL = "";` near the top of the script, paste the Web app URL between the quotes, save.

## 3. Put it on your site
Upload `index.html`, `logo.png` and `logo-white.png` together to any static host (Netlify Drop, GitHub Pages or Cloudflare Pages are free; drag the folder in). Point a subdomain like **order.eatrevelkitchen.com** at it, then link it from the Toast website (Catering page) like you did for /macrocalc.

## What happens on each order
- Organizer starts it, shares the link in the team chat.
- Everyone adds a meal with their name. Salads and wraps require a protein.
- Organizer taps **Send order to Revel**: the order locks, admin@ gets an email (cc Simon and Angelica) with a kitchen count, meals by name for labels, the tax-exempt form attached, and the organizer gets a confirmation.
- You enter it as a draft invoice in Toast (Maplewood › Catering) and send the invoice. They pay online.

## Changing things
- Menu items and prices: the `MENU` list at the top of the script in `index.html`.
- Who gets the email: `ADMIN_EMAIL` and `CC_EMAILS` at the top of `Code.gs` (redeploy after editing: Deploy › Manage deployments › edit › New version).
