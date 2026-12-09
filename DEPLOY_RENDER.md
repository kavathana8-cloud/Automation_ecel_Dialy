# 🚀 ការណែនាំដាក់គម្រោងលើ Render (Deploy on Render.com)

គម្រោងនេះត្រូវបានរៀបចំរួចស្រេចសម្រាប់ដំណើរការលើ **Render** ដោយមាន៖
- **HTTP Health Server (`$PORT`)** ([src/health_server.py](src/health_server.py)) ដើម្បីអាចដាក់លើ **Render Free Web Service** បានដោយគ្មានបញ្ហា `No open ports detected`។
- ពាក្យបញ្ជា **`/excel`** សម្រាប់ទាញយកឯកសារ `ទិន្ន័យស្តុក_ឆៅ+ឆ្អិន_ឃ្លាំង_A_.xlsx` ចុងក្រោយពី Server មក Telegram វិញ។
- ពាក្យបញ្ជា **`/daily`** សម្រាប់ទាញយកបញ្ជីសរុបចំនួន item ប្រចាំថ្ងៃ (`Daily_Items_DD-MM-YYYY.xlsx`)។
- មុខងារ **ប្តូរឯកសារ Excel ថ្មីពីចម្ងាយ**៖ ផ្ញើ file `.xlsx` ថ្មីចូល Telegram ដោយសរសេរ Caption ថា **`/set_excel`**។
- ការកំណត់ **`render.yaml`**, **`runtime.txt`**, **`Dockerfile`** និង **`DATA_DIR`** សម្រាប់ Render Persistent Disk។

---

## ⚠️ ចំណុចសំខាន់បំផុតត្រូវដឹងមុនពេលប្រើ Render Free Plan
1. **បិទ Bot លើកុំព្យូទ័រ (`run_bot.bat`) សិន!** — Telegram មិនអនុញ្ញាតឱ្យ Bot Token តែមួយដំណើរការព្រមគ្នាទាំងលើកុំព្យូទ័រ និងលើ Render ទេ (បើបើកទាំង ២ នឹងជួប `Conflict: terminated by other getUpdates request`)។
2. **Render Free Web Service មានលក្ខខណ្ឌ ២ យ៉ាង៖**
   - វានឹង **ដេក (Sleep)** បន្ទាប់ពីគ្មានអ្នកចូលមើល URL ១៥ នាទី *(អាចប្រើសេវាឥតគិតថ្លៃដូចជា **UptimeRobot** ឱ្យ ping URL Render របស់អ្នករៀងរាល់ ៥–១០ នាទី ដើម្បីឱ្យ Bot ភ្ញាក់ជានិច្ច)*។
   - Disk របស់ Free Plan ជា **Ephemeral Disk** (ពេល Render restart ឬ redeploy ទិន្នន័យលើ server នឹងត្រឡប់ទៅឯកសារដើមក្នុង GitHub វិញ)។
   - 👉 **ដំណោះស្រាយ៖**
     - **បើប្រើ Free Plan៖** រៀងរាល់ចុងថ្ងៃ សូមវាយ **`/excel`** និង **`/daily`** ក្នុង Telegram ដើម្បីទាញយកឯកសាររក្សាទុក។
     - **បើចង់រក្សាទិន្នន័យស្ថិតស្ថេរ ១០០% ២៤/៧ (ណែនាំសម្រាប់ក្រុមហ៊ុន)៖** ដំឡើងទៅ **Render Starter Plan + Persistent Disk** (mount នៅ `/var/data`) ហើយដាក់ Environment Variable `DATA_DIR=/var/data`។

---

## 🛠 ជំហានដាក់ឡើង Render (ប្រើពេល ~៥ នាទី)

### ជំហានទី ១៖ បញ្ជូនកូដឡើង GitHub (Private Repository ណែនាំ)
> ឯកសារ `.gitignore` បានការពាររួចស្រេច មិនឱ្យ `.env`, `.venv/`, `data/`, `backups/`, `daily_reports/`, `inbox_pdfs/` ឡើង GitHub ឡើយ!
> **សំខាន់៖** សូមប្រាកដថាឯកសារគំរូ `ទិន្ន័យស្តុក_ឆៅ+ឆ្អិន_ឃ្លាំង_A_.xlsx` ស្ថិតនៅក្នុង Repo (ល្អបំផុតដាក់ Template ទទេសម្រាប់ថ្ងៃថ្មី)។

```powershell
git init
git add .
git status   # ពិនិត្យឱ្យប្រាកដថាគ្មាន .env នៅក្នុងបញ្ជី!
git commit -m "Initial commit for Render deploy"
git branch -M main
git remote add origin https://github.com/<USERNAME>/<REPO_NAME>.git
git push -u origin main
```

### ជំហានទី ២៖ បង្កើត Service លើ Render.com
1. ចូលទៅ https://dashboard.render.com → Login ដោយ GitHub។
2. ចុច **New +** → ជ្រើសរើស **Blueprint** *(ឬ **Web Service**)* → ភ្ជាប់ទៅ Repository របស់អ្នក។
3. បើជ្រើសរើស **Web Service** ដោយដៃ កំណត់ដូចខាងក្រោម៖
   - **Runtime:** `Python 3`
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `python main.py`
   - **Instance Type:** `Free` *(ឬ `Starter`)*

### ជំហានទី ៣៖ បញ្ចូល Environment Variables លើ Render
នៅក្នុង Tab **Environment** នៃ Service របស់អ្នក បន្ថែមតម្លៃទាំងនេះ៖

| Key | Value |
| :--- | :--- |
| `PYTHON_VERSION` | `3.12.8` |
| `TELEGRAM_BOT_TOKEN` | *(បញ្ចូល Bot Token របស់អ្នក)* |
| `GEMINI_API_KEY` | *(បញ្ចូល Gemini API Key របស់អ្នក)* |
| `GEMINI_MODEL` | `gemini-3.5-flash-lite` |
| `GEMINI_FALLBACK_MODELS` | `gemini-3.5-flash,gemini-3.1-flash-lite` |
| `EXCEL_FILE_PATH` | `ទិន្ន័យស្តុក_ឆៅ+ឆ្អិន_ឃ្លាំង_A_.xlsx` |
| `DEFAULT_TARGET_SHEET` | `1-WH-SC` |
| `AUTO_APPROVE` | `true` |
| `FORCE_OUT_ONLY` | `true` |
| `ALLOWED_CHAT_IDS` | *(ស្រេចចិត្ត៖ ដាក់ Group Chat ID របស់អ្នក)* |
| `DATA_DIR` | `/var/data` *(ដាក់តែពេលអ្នកប្រើ Persistent Disk លើ Paid Plan ប៉ុណ្ណោះ)* |

### ជំហានទី ៤៖ ចុច Deploy និងសាកល្បង
1. ចុច **Deploy** ហើយរង់ចាំ ~២–៣ នាទី រហូតដល់ Logs បង្ហាញ `Health-check HTTP server listening on 0.0.0.0:...` និង `Starting Warehouse Telegram Bot`។
2. **បិទ `run_bot.bat` លើកុំព្យូទ័រ** (បើកំពុងបើក)។
3. ចូល Telegram Group រួចវាយ **`/status`** ដើម្បីពិនិត្យថា Bot លើ Render ឆ្លើយតបបានហើយ!
4. ពេលបញ្ចូលបុងរួចរាល់ វាយ៖
   - **`/excel`** → ទាញយកឯកសារស្តុក Excel ចុងក្រោយ
   - **`/daily`** → ទាញយកឯកសារបញ្ជីសរុប item ប្រចាំថ្ងៃ
   - ផ្ញើ file `.xlsx` ថ្មី + Caption **`/set_excel`** → ប្តូរទៅប្រើឯកសារ Excel ថ្មីសម្រាប់ថ្ងៃថ្មី!
