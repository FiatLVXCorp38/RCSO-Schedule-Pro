# GitHub setup

Upload the entire project folder's **contents** to the root of a GitHub repository. Keep `.github/workflows/deploy-pages.yml` in place. In repository Settings → Pages, set Source to **GitHub Actions**. Push to `main`; the workflow builds the Vite site and deploys the `dist/` folder. The published URL is shown in Settings → Pages and in the successful deployment workflow.

The app currently uses browser-local storage only. GitHub Pages does not provide a shared database or authentication. Do not use real personnel or facility-sensitive records until a secure backend and access-control model are implemented and approved.
