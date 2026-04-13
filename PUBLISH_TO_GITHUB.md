# Publish To GitHub

If you already have a GitHub repository:

```powershell
git remote add origin https://github.com/<your-account>/ppt-animation-state-exporter.git
git push -u origin main
```

If you want to create a new repository from the GitHub web UI:

1. Create an empty repository named `ppt-animation-state-exporter`
2. Do not add README, `.gitignore`, or license from the web UI
3. Run:

```powershell
git remote add origin https://github.com/<your-account>/ppt-animation-state-exporter.git
git push -u origin main
```

Notes:

- This repository already includes README, license, and ignore rules.
- You need a GitHub-authenticated environment to push.
