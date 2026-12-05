# MARS Spare Parts — Online Price List (GitHub Pages + Firebase Firestore)

This folder (`web_deploy/`) is safe to publish to a **Public GitHub repository** for **GitHub Pages**.
No wholesale costs, supplier warranty flags, or MARS supplier helplines are stored inside these files — they live in **Cloud Firestore (`shop_private`)** locked behind server-side Security Rules (`firestore.rules`).

---

## Setup Guide (One-Time)

### 1. Deploy Firestore Security Rules
In [Firebase Console → Firestore Database → Rules](https://console.firebase.google.com/project/repairprice-59675/firestore/rules), paste the contents of `firestore.rules` and click **Publish** (or run `npx -y firebase-tools@latest deploy --only firestore:rules` after `firebase login`).

### 2. Enable Email/Password Auth & Add Shop Admin (for `🔒 Shop` Mode)
Anonymous Auth is already enabled for public **Customer** viewing. To unlock **Shop** mode (wholesale cost, profit margins, and supplier helplines):
1. Go to **Firebase Console → Authentication → Sign-in method** and enable **Email/Password**.
2. Go to **Authentication → Users → Add user**, create your shop admin email/password, and copy the **User UID**.
3. Go to **Firestore Database → Data → Start collection**:
   - Collection ID: `shop_admins`
   - Document ID: `<paste-your-admin-UID>`
   - Field: `role` = `"admin"` (string)

*(You can also let `upload_to_firestore.py` create this document automatically with `--add-admin-uid <UID>`.)*

### 3. Upload Price Data to Firestore
Download a Service Account key from **Firebase Console → Project Settings → Service accounts → Generate new private key**, save it outside `web_deploy/` (e.g. `../serviceAccountKey.json`), then run:

```bash
cd /Users/hafizasri/.gemini/antigravity/scratch/mars-spare-part-price-list
.venv/bin/python upload_to_firestore.py --upload --cred ./serviceAccountKey.json
```

### 4. Push `web_deploy/` to GitHub Pages
```bash
cd /Users/hafizasri/.gemini/antigravity/scratch/mars-spare-part-price-list/web_deploy
git init
git add .
git commit -m "Deploy MARS Spare Parts online price list"
git branch -M main
git remote add origin https://github.com/<YOUR_USERNAME>/<YOUR_REPO>.git
git push -u origin main
```
Then open **GitHub Repo → Settings → Pages → Deploy from a branch (`main` / `/ (root)`)** — your live link will appear in ~1 minute!
