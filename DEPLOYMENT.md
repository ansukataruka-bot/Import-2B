# Deployment Guide

This app is already in a usable static format. You can deploy it without any paid backend.

## Option 1: Vercel

1. Create a new GitHub repository and upload all files from this folder.
2. Log in to Vercel.
3. Click **Add New Project**.
4. Import the GitHub repository.
5. Keep the default settings.
6. Deploy.

Vercel will detect this as a static site and host it on the free tier.

## Option 2: Netlify

1. Create a new GitHub repository and upload all files from this folder.
2. Log in to Netlify.
3. Click **Add new site** > **Import an existing project**.
4. Select the repository.
5. Keep the publish directory as the project root.
6. Deploy.

The included `netlify.toml` is enough for free static deployment.

## Option 3: GitHub Pages

1. Create a new GitHub repository and upload all files from this folder.
2. Open repository **Settings** > **Pages**.
3. Set source to deploy from the main branch root.
4. Save.

GitHub Pages will publish the static app for free.

## Local Preview

If Python is installed:

```bash
python -m http.server 4173
```

Then open:

```text
http://localhost:4173
```

## Files To Keep Together

- `index.html`
- `styles.css`
- `app.js`
- `vercel.json`
- `netlify.toml`
- `README.md`
- `DEPLOYMENT.md`
- `package.json`

## Upload Advice

If you want the fastest path, upload the entire folder exactly as-is to a GitHub repo and connect it to Vercel. No build step is required.
