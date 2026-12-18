# XtremeLabs Tools

A comprehensive Document Automation & Workflow Suite for XtremeLabs, built with Python and Flask.

## Features

1. **Word Converter**: Convert Markdown files to beautiful Word documents with customizable watermarks, borders, formatting, and XtremeLabs branding.
2. **Feature Merger**: Insert a single Feature page into multiple target Word documents at once and automatically download them as a convenient ZIP archive.
3. **Practice Exam Tool** *(Coming Soon)*
4. **TOC Extractor** *(Coming Soon)*
5. **Scoring Guider** *(Coming Soon)*
6. **Xlab Bot**: Desktop app for the XtremeLabs portal (see [Xlab Bot](#xlab-bot) below).

---

## Xlab Bot

Xlab Bot is a Windows desktop app for the XtremeLabs portal: Scoring Bot, Overlays Bot, Cloning Bot,
Course Audit, Overlay Generator and Screenshot Transfer, in one window.

### Download

Get the newest installer (`XlabBot-Setup-<version>.exe`) from
**[Xlab Bot Releases](https://github.com/M-Ahsan786/xlab-bot-releases/releases/latest)**, or open
the **Xlab Bot** card on the tools website (`/xlab-bot`), whose button always points to the latest version.

Requirements: Windows 10 or 11, and Google Chrome.

### Install

1. Run `XlabBot-Setup-<version>.exe`.
2. If Windows shows **"Windows protected your PC"**, click **More info** → **Run anyway**
   (the installer is not signed with a commercial certificate).
3. Accept the licence agreement, finish the setup, and open **Xlab Bot**.

### Get a licence key

Xlab Bot does not run without a licence key.

1. On first launch, Xlab Bot shows the licence screen with your **Machine ID**. Copy it with the copy button.
2. Send your **name**, your **@xtremelabs.io email** and your **Machine ID** to **Hafiz Muhammad Ahsan**:
   - Email: [muhammad.ahsan@xtremelabs.io](mailto:muhammad.ahsan@xtremelabs.io?subject=Xlab%20Bot%20licence%20request)
   - WhatsApp: [+92 304 2288296](https://wa.me/923042288296)
3. You will receive a licence key (`XLAB1-…`). Paste it on the licence screen and press **Activate**.

A key works only on the computer it was issued for, and only for an `@xtremelabs.io` address.
After installing, Xlab Bot checks for updates by itself (**Updates → Check now**).

---

## Local Development Setup

1. **Clone/Download the repository**
2. **Install local dependencies:**
   ```bash
   pip install -r requirements.txt
   ```
3. **Run the Flask Development Server:**
   ```bash
   python server.py
   ```
4. **Access the application:**
   Open your browser and navigate to `http://localhost:5000`

---

## Deployment to Render.com (Free Tier)

This project is fully ready to be deployed on Render's free tier. Follow these exact steps to host it live on the internet for free.

### Step 1: Upload Code to GitHub
1. Create a free account on [GitHub](https://github.com/).
2. Create a new "Public" repository.
3. Upload all the files from this folder (`app.py`, `server.py`, `converter.py`, `requirements.txt`, `templates/`, `static/`, etc.) to your new GitHub repository.

### Step 2: Deploy on Render
1. Go to [Render.com](https://render.com/) and create a free account (you can sign up with GitHub).
2. Once logged in, click "New" -> "Web Service".
3. Connect your GitHub repository that you created in Step 1.
4. Render will ask for some deployment settings. Fill them out exactly like this:
   - **Name:** xtremelabs-tools (or whatever you prefer)
   - **Environment:** `Python`
   - **Region:** `Frankfurt` (or closest to you)
   - **Branch:** `main` (or `master`)
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `gunicorn app:app`
   - **Instance Type:** `Free`

### Step 3: Wait for Deployment
- Click **"Create Web Service"**.
- Render will start building your app. This might take 2-4 minutes.
- Once it says **"Live"**, you will see a URL at the top left (e.g., `https://xtremelabs-tools.onrender.com`).
- Click that URL, and your website is now live!

> **Note on Free Tier:** Render spins down free web services after 15 minutes of inactivity. This means if no one visits the site for a while, the *next* person to visit might experience a 50-second delay while the server wakes up. Once awake, it runs at normal speed.
