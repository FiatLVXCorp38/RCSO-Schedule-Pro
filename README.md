# RCSO Schedule Pro — GitHub Pages web app

This is a browser-based React/Vite application intended to be built and hosted by GitHub Pages.
It is **not** an Electron or Windows desktop application. There is no `.bat` launcher and users do not need Node.js installed on their computers.

## Publish it on GitHub

1. Create a GitHub repository named `rcso-schedule-pro`. For testing, a private repository is fine; check your GitHub plan's Pages visibility rules before enabling Pages. Do not put personnel or facility-sensitive records in the repository.
2. Upload the contents of this project to the repository's root (so `package.json`, `index.html`, `src/`, and `.github/` are at the top level).
3. Use the `main` branch as the default branch and commit/push the files.
4. In the repository, open **Settings → Pages**.
5. Under **Build and deployment → Source**, select **GitHub Actions**.
6. Open the **Actions** tab. The workflow named **Deploy RCSO Schedule Pro to GitHub Pages** will build and publish the site after a push to `main`.
7. When the workflow completes successfully, open **Settings → Pages** to see the published URL. It will generally look like `https://YOUR-ACCOUNT.github.io/rcso-schedule-pro/`.

After that, future pushes to `main` automatically publish updates. No local launch process is required for normal use.

## Local development (optional)

Only a developer who is changing the source code needs Node.js. In this folder run:

```bash
npm install
npm run dev
```

## Important data and security limitations

- The current prototype stores its schedule and overtime data in the browser's `localStorage` on the device/browser being used. It does **not** synchronize between users or computers.
- Browser storage is not a secure shared database, does not provide role-based access or an audit trail, and can be lost if browser data is cleared. Use the app's backup function regularly.
- Do not enter real employee rosters, assignments, overtime records, or facility-sensitive information until an approved secure backend, authentication, access controls, audit logging, retention, and backup plan are implemented.
- GitHub Pages hosts static website files only. It does not provide the database or authentication required for multi-user operational use.
- This is an early prototype. The exact Excel print layout, workbook macros, staffing import mapping, overtime rules, and all post/shift requirements still need validation against the operational workbook before use.

## Project structure

- `src/App.jsx` — application interface and current prototype logic
- `src/styles.css` — interface and print styling
- `templates/` — CSV import templates
- `.github/workflows/deploy-pages.yml` — automatic GitHub Pages build/deployment
