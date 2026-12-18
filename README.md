# PIS Daily Report

A static web form hosted on **GitHub Pages** that matches all 15 fields of the PIS Daily Report form and saves every submission directly into **`data/pis_daily_report.xlsx`** in this same GitHub repository via **GitHub Actions**.

## Features
- Exact fields, options, and validation from the PIS Daily Report form (including searchable dropdowns for all 609 **PIS MAC ID** and 609 **PIS Location name** entries).
- **Zero backend server required**: submissions trigger the `.github/workflows/save-entry.yml` GitHub Action.
- **Safe concurrent writes**: GitHub Actions `concurrency` queues submissions sequentially so `data/pis_daily_report.xlsx` never has merge conflicts.
- **One-click Excel download**: download the latest `data/pis_daily_report.xlsx` directly from the top bar.

## Setup Instructions

1. **Push this repository to GitHub** (to the `main` branch).
2. **Enable GitHub Pages**:
   - Go to **Repository Settings → Pages**.
   - Under **Build and deployment → Source**, select **GitHub Actions**.
   - Wait ~1 minute for `Deploy Website to GitHub Pages` to finish; your site URL will be `https://<owner>.github.io/<repo>/`.
3. **Create a Fine-grained Personal Access Token (PAT)** (one-time, never commit it to git):
   - Go to **GitHub → Settings → Developer settings → Personal access tokens → Fine-grained tokens → Generate new token**.
   - Select **Only select repositories** → choose this repository.
   - Under **Repository permissions**, grant:
     - **Actions**: Read and write
     - **Contents**: Read
   - Copy the generated token.
4. **Connect the Website**:
   - Open your GitHub Pages URL, click **Configure GitHub** in the top-right, paste your token (Owner and Repo are auto-detected on `github.io`), click **Test Connection**, and **Save Settings**.
   - Submit a test entry — within ~20 seconds, `data/pis_daily_report.xlsx` will appear in your repository!
