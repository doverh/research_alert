# 🔬 Research Alert Agent

Automated weekly PubMed digest for **CRISPR-based gene therapy in lung cancer**.  
Runs every Monday via GitHub Actions → Claude AI summarisation → Gmail delivery.

---

## How it works

```
Every Monday 7 AM UTC
        │
        ▼
PubMed ESearch ──► new PMIDs this week
        │
        ▼
PubMed EFetch ──► full records (title, authors, abstract, DOI)
        │
        ▼
Dedup against seen_pmids.json ──► only truly new papers
        │
        ▼
Claude API ──► relevance score + key results + experimental approaches
        │
        ▼
Build .docx digest
        │
        ▼
Gmail SMTP ──► email to doverhellfeldt@gmail.com
        │
        ▼
Commit updated seen_pmids.json ──► no duplicates next week
```

---

## 🚀 Deployment — Step by Step

### 1. Fork / create this repository on GitHub

```bash
# Option A — create a new private repo and push this folder
git init
git add .
git commit -m "initial: research alert agent"
gh repo create research-alert-agent --private --source=. --push

# Option B — fork and clone, then replace files
```

> **Make the repo private** — it will contain your research profile.

---

### 2. Add GitHub Secrets

Go to your repo on GitHub →  
**Settings → Secrets and variables → Actions → New repository secret**

Add these four secrets:

| Secret name | Value |
|---|---|
| `ANTHROPIC_API_KEY` | Your key from https://console.anthropic.com |
| `GMAIL_USER` | Your Gmail address, e.g. `yourname@gmail.com` |
| `GMAIL_APP_PASSWORD` | A Gmail App Password (see step 3 below) |
| `ALERT_EMAIL` | Where alerts are sent, e.g. `doverhellfeldt@gmail.com` |

---

### 3. Create a Gmail App Password

Gmail requires an **App Password** (not your regular password) for SMTP access.

1. Go to your Google Account → **Security**
2. Enable **2-Step Verification** if not already on
3. Go to **Security → 2-Step Verification → App passwords**
4. Select app: **Mail** | device: **Other** → name it `Research Alert Agent`
5. Copy the 16-character password → paste as `GMAIL_APP_PASSWORD` secret

---

### 4. Get your Anthropic API key

1. Go to https://console.anthropic.com
2. **API Keys → Create Key**
3. Copy → paste as `ANTHROPIC_API_KEY` secret

---

### 5. Customise your research profile

Edit `research_profile.yaml` to match your research:

```yaml
topic: "CRISPR-based gene therapy in lung cancer"

experimental_approaches:
  - scRNA-seq
  - single-cell RNA sequencing
  - CRISPR screen

key_results_keywords:
  - tumor microenvironment
  - drug resistance
  - NRF2
```

Commit and push — the next Monday run will use your updated profile.

---

### 6. Test immediately (manual trigger)

1. Go to your repo on GitHub
2. **Actions → Weekly Research Alert → Run workflow**
3. Optionally set a `date_from` override (e.g. `2025/01/01`) to test with a broad range
4. Click **Run workflow**
5. Watch the logs — email should arrive within ~2 minutes

---

## 📁 Project structure

```
research-alert-agent/
├── .github/
│   └── workflows/
│       └── weekly_alert.yml     # GitHub Actions schedule
├── scripts/
│   └── run_alert.py             # Main agent script
├── output/                      # .docx digests (created at runtime)
├── research_profile.yaml        # ← Edit this to change your topic
├── seen_pmids.json              # Auto-updated; tracks sent papers
├── requirements.txt
└── README.md
```

---

## 📧 What each email contains

- **Subject:** `📄 Research Alert | CRISPR-based gene therapy in lung cancer | May 30, 2026 | 5 new papers`
- **Body (HTML):** Each paper formatted as:
  - Title + relevance score badge
  - Authors | Journal | Year | PMID
  - PubMed link
  - 📌 Key results (2–3 sentences, Claude-generated)
  - 🧪 Experimental approaches
- **Attachment:** Full `.docx` digest

---

## ⚙️ Configuration reference

| `research_profile.yaml` key | Effect |
|---|---|
| `topic` | Core PubMed search phrase |
| `experimental_approaches` | Used in query AND relevance scoring |
| `key_results_keywords` | Boost relevance for these terms in abstracts |
| `pubmed.max_results` | Max papers fetched per week (default 10) |
| `pubmed.min_relevance_score` | Minimum Claude score to include (1–10, default 5) |
| `alert.max_papers_per_email` | Cap papers per email (default 10) |

---

## 🔄 Changing the schedule

Edit `.github/workflows/weekly_alert.yml`:

```yaml
# Every Monday at 7 AM UTC (default)
- cron: "0 7 * * 1"

# Every Friday at 6 AM UTC
- cron: "0 6 * * 5"

# Twice a week — Monday and Thursday
- cron: "0 7 * * 1,4"
```

Cron times are in **UTC**. Use https://crontab.guru to build your schedule.

---

## 💰 Cost estimate

| Service | Cost |
|---|---|
| GitHub Actions | Free (2,000 min/month on free plan; this job uses ~3 min/week) |
| PubMed E-utilities | Free (no API key required) |
| Anthropic API | ~$0.01–0.05 per run (10 papers × ~500 tokens each) |
| Gmail SMTP | Free |
| **Total** | **~$0.05–0.20/month** |

---

## 🛠 Troubleshooting

| Problem | Fix |
|---|---|
| Email not received | Check spam folder; verify `GMAIL_APP_PASSWORD` is the App Password, not your Gmail password |
| `Authentication failed` SMTP error | Re-generate Gmail App Password; ensure 2FA is enabled |
| `401 Unauthorized` from Claude | Check `ANTHROPIC_API_KEY` secret is set correctly |
| No papers found | Broaden `topic` in profile or widen `date_from` on manual trigger |
| Duplicate papers appearing | `seen_pmids.json` may not have been committed — check workflow `permissions: contents: write` |
