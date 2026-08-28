# Setup Guide - Hotel Rate Shopper

One-time environment setup to run the Hotel Rate Shopper.

## Prerequisites

- Windows, Mac, or Linux
- Python 3.10 or higher
- Apify account (free tier is fine)
- ~10 MB disk space

## Step 1: Install Python

1. Go to [python.org/downloads](https://python.org/downloads)
2. Download installer for your OS
3. **IMPORTANT:** During install, check "Add python to PATH"
4. Click Install

Verify installation:
```bash
python --version
```
Should print `Python 3.x.x` or higher.

## Step 2: Install Python Libraries

Open Command Prompt (Windows) or Terminal (Mac/Linux) in the folder where you cloned this repo:

```bash
pip install requests openpyxl
```

## Step 3: Get Apify Token

1. Sign up at [console.apify.com](https://console.apify.com) (free account)
2. Log in
3. Go to **Settings → API & Integrations**
4. Copy your **Personal API Token** (format: `apify_api_...`)

## Step 4: Set Environment Variable

**Windows (Command Prompt):**
```
setx APIFY_TOKEN "apify_api_your_token_here"
```

**Mac/Linux (Terminal):**
```bash
export APIFY_TOKEN="apify_api_your_token_here"
```

Verify:
```bash
echo $APIFY_TOKEN
```

## Step 5: Set Apify Spend Cap (Safety)

In Apify console: **Settings → Billing & Limits** → set monthly cap to $20–50.

Done! See [USAGE.md](./USAGE.md) to start tracking.
