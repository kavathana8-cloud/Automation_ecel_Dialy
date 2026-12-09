# 🤖 Telegram Bot + AI Agent + Excel Daily Stock Automation

ប្រព័ន្ធស្វ័យប្រវត្តិសម្រាប់អានឯកសារ **PDF បុងទំនិញ (DN / Invoice-CI)** ឬរូបថតបុងពី **Telegram Group** ដោយប្រើ **Google Gemini AI Agent** ដើម្បីវិភាគ ផ្គូផ្គងទំនិញ និងបញ្ចូលទិន្នន័យដោយស្វ័យប្រវត្តិចូលទៅក្នុងឯកសារ **`ទិន្ន័យស្តុក_ឆៅ+ឆ្អិន_ឃ្លាំង_A_.xlsx`**។

---

## ✨ មុខងារសំខាន់ៗ

- **អាន PDF ខ្មែរ/អង់គ្លេស និង PDF Scan បានច្បាស់** ដោយប្រើ Multimodal Gemini AI (មិនខូចពុម្ពអក្សរខ្មែរ)។
- **ស្គាល់រចនាសម្ព័ន្ធ Excel របស់អ្នកដោយផ្ទាល់**៖
  - អានបញ្ជីទំនិញជាង **២១០+ មុខ** ព្រមទាំង **System Code** (`CR-006`, `CRG-001`, `JP-001`, `BCP-001`...) និង **ដុំ/កេស (`Pcs per Ctn`)** ពី Sheet `2-WH-SSC` ដោយស្វ័យប្រវត្តិ។
  - សរសេរ **ឈ្មោះហាង (Row 7)**, **DN-ដឹក (Row 8)**, **INVOICE-CI (Row 9)** និងចំនួន **In / Out (Ctn)** ចូលទៅប្រអប់ Invoice ទំនេរបន្ទាប់ក្នុង៖
    - **`1-WH-SC`** (*ស្តុកឆៅ — ដឹកចេញ/ចូលជាក់ស្តែង*)
    - **`2-WH-SSC`** (*ស្តុកឆ្អិន — ប៉ុងមិនទាន់ដឹកចេញក្នុងថ្ងៃ*)
  - បំប្លែងឯកតាពី **Pcs/កញ្ចប់ → Ctn (កេស)** ដោយស្វ័យប្រវត្តិ ប្រសិនបើបុងសរសេរជាកញ្ចប់/ដុំ។
  - រក្សាទុក **រូបមន្ត (`=SUM(...)`) និង Format ដើម ១០០%** មិនធ្វើឱ្យខូចតារាង។
- **បញ្ចូលស្វ័យប្រវត្តិភ្លាមៗ (Auto-Save OUT)**៖ ទម្លាក់ PDF ១ ឬច្រើនសន្លឹកមកភ្លាម Bot អាន និងបញ្ចូលជាទិន្នន័យ **ចេញ (OUT)** ទៅ Excel ដោយស្វ័យប្រវត្តិ មិនចាំបាច់ចុចយល់ព្រមទេ (មានប៊ូតុង **`↩️ លុបបុងនេះវិញ (Undo)`** ភ្ជាប់មកជាមួយសម្រាប់លុបវិញភ្លាមៗបើច្រឡំ)។
- **បង្កើតឯកសារសរុបចំនួនទំនិញប្រចាំថ្ងៃស្វ័យប្រវត្តិ (`daily_reports/Daily_Items_DD-MM-YYYY.xlsx`)**៖ បូកសរុបចំនួនទំនិញនីមួយៗពីគ្រប់ PDF ដែលបានទម្លាក់ក្នុងថ្ងៃតែមួយ (មានទាំងតារាងសរុប និងតារាងលម្អិតតាមបុង) និងអាចវាយ `/daily` ដើម្បីឱ្យ Bot ផ្ញើ file នោះចូល Telegram ភ្លាមៗ។
- **សុវត្ថិភាពខ្ពស់**៖
  - Backup ឯកសារ Excel ដោយស្វ័យប្រវត្តិទៅក្នុង folder `backups/` រាល់ពេលមុនសរសេរ។
  - ត្រួតពិនិត្យ **បុងជាន់គ្នា (Duplicate Check)** ទាំងតាមលេខ DN/CI និងឯកសារ PDF ដដែល។
  - ជូនដំណឹងប្រសិនបើអ្នកភ្លេចបិទឯកសារ Microsoft Excel (File Locked) ដោយមិនបាត់ទិន្នន័យរង់ចាំ។
  - មានពាក្យបញ្ជា `/undo` សម្រាប់លុបប្រអប់ចុងក្រោយវិញភ្លាមៗប្រសិនបើបញ្ចូលខុស។

---

## 🛠 របៀបរៀបចំដើម្បីចាប់ផ្តើមប្រើប្រាស់ (Setup)

### ជំហានទី ១៖ បង្កើត Telegram Bot
1. បើក Telegram រួចស្វែងរក **`@BotFather`**។
2. វាយ `/newbot` រួចដាក់ឈ្មោះ Bot និង username (ត្រូវបញ្ចប់ដោយ `bot`)។
3. ចម្លង **Bot Token** ទុកប្រើ។
4. **សំខាន់សម្រាប់ប្រើក្នុង Group៖** នៅក្នុង `@BotFather` វាយ `/mybots` → ជ្រើសរើស Bot របស់អ្នក → `Bot Settings` → `Group Privacy` → **`Turn off`** (ឬដាក់ Bot ជា **Admin** ក្នុង Group) ដើម្បីឱ្យ Bot អាចឃើញ PDF ដែលអ្នកទម្លាក់ក្នុង Group បាន។
5. បង្កើត Telegram Group រួច Add Bot នោះចូលទៅក្នុង Group។

### ជំហានទី ២៖ យក Google Gemini API Key
1. ចូលទៅកាន់ [Google AI Studio (API Keys)](https://aistudio.google.com/apikey)។
2. ចុច **Create API Key** រួចចម្លង Key ទុកប្រើ។

### ជំហានទី ៣៖ កំណត់ឯកសារ `.env`
1. ចម្លងឯកសារ `.env.example` ទៅជាឈ្មោះ `.env`។
2. បើក `.env` រួចបញ្ចូល Key ទាំងពីរ៖
   ```env
   TELEGRAM_BOT_TOKEN=123456789:ABCdef...
   GEMINI_API_KEY=AIzaSy...
   GEMINI_MODEL=gemini-3.5-flash-lite
   EXCEL_FILE_PATH=ទិន្ន័យស្តុក_ឆៅ+ឆ្អិន_ឃ្លាំង_A_.xlsx
   ```
3. *(ស្រេចចិត្ត - ការពារសុវត្ថិភាព)* បន្ទាប់ពីបើក Bot ហើយ សូមវាយ `/chatid` ក្នុង Telegram Group របស់អ្នក ដើម្បីយកលេខ Chat ID មកដាក់ក្នុង `ALLOWED_CHAT_IDS=` ដើម្បីឱ្យ Bot ឆ្លើយតបតែក្នុង Group របស់អ្នកប៉ុណ្ណោះ។

### ជំហានទី ៤៖ បើកដំណើរការ Bot
- ចុច Double-Click លើឯកសារ **`run_bot.bat`** ឬរត់ក្នុង Terminal៖
  ```powershell
  .\.venv\Scripts\python.exe main.py
  ```

---

## 📱 របៀបប្រើប្រាស់ប្រចាំថ្ងៃក្នុង Telegram Group

1. **ទម្លាក់ PDF បុងទំនិញ** (១ ឬច្រើនសន្លឹកក្នុងពេលតែមួយ) ចូលក្នុង Group — Bot នឹងអាន និងបញ្ចូលជាទិន្នន័យ **ចេញ (`OUT`)** ចូល **`1-WH-SC` (ស្តុកឆៅ)** ដោយស្វ័យប្រវត្តិភ្លាមៗ!
   - បើចង់ឱ្យចូល **`2-WH-SSC` (ប៉ុងមិនទាន់ដឹក)** សរសេរ Caption ភ្ជាប់មកជាមួយថា `ឆ្អិន` ឬ `មិនទាន់ដឹក`។
2. **ចំណាំ៖** សូម**បិទឯកសារ Excel លើអេក្រង់សិន** ពេលទម្លាក់បុង ដើម្បីឱ្យ Bot អាច Save ចូលឯកសារបានភ្លាមៗ (បើភ្លេចបិទ Bot នឹងជូនដំណឹង ហើយទុកប៊ូតុងឱ្យចុចរក្សាទុកពេលបិទរួច)។
3. បើបុងណាមួយចូលខុស អាចចុចប៊ូតុង **`↩️ លុបបុងនេះវិញ (Undo)`** ក្រោមសារនោះផ្ទាល់ ឬវាយ `/undo`។

### ពាក្យបញ្ជាក្នុង Telegram
| Command | មុខងារ |
| :--- | :--- |
| `/start` ឬ `/help` | បង្ហាញការណែនាំប្រើប្រាស់ |
| `/daily` | មើលបញ្ជីសរុបចំនួនទំនិញថ្ងៃនេះ និងទាញយក file `Daily_Items_DD-MM-YYYY.xlsx` *(ឬ `/daily 07-12-2026`)* |
| `/status` | មើលថ្ងៃខែក្នុង Excel និងចំនួនបុងដែលបានបញ្ចូលក្នុង `1-WH-SC` និង `2-WH-SSC` |
| `/history` | មើលប្រវត្តិបុង ១០ ចុងក្រោយដែលបានបញ្ចូល |
| `/undo` | លុបបុងចុងក្រោយដែលទើបបញ្ចូលចេញពី Excel វិញ |
| `/items <ពាក្យ>` | ស្វែងរកឈ្មោះទំនិញ ឬ System Code ក្នុង Excel (ឧ. `/items Cori` ឬ `/items CR-006`) |
| `/chatid` | បង្ហាញ Chat ID របស់ Group បច្ចុប្បន្ន |

---

## 🧪 សាកល្បងអាន PDF ផ្ទាល់ដោយមិនបាច់បើក Telegram (CLI)

អ្នកអាចសាកល្បងឱ្យ AI អាន PDF គំរូមួយសន្លឹកមុនសិន៖
```powershell
.\.venv\Scripts\python.exe test_pdf.py "path\to\invoice.pdf"
```
(បើចង់ឱ្យសរសេរចូល Excel ផ្ទាល់ បន្ថែម `--write --sheet 1-WH-SC`)

---

## 📁 រចនាសម្ព័ន្ធគម្រោង (Project Structure)

```text
d:\Automatoin Data Daily\
├── ទិន្ន័យស្តុក_ឆៅ+ឆ្អិន_ឃ្លាំង_A_.xlsx   # ឯកសារស្តុក Excel របស់អ្នក
├── main.py                                  # ឯកសារចាប់ផ្តើម Telegram Bot
├── test_pdf.py                              # ឧបករណ៍សាកល្បងអាន PDF តាម CLI
├── run_bot.bat                              # ឯកសារ Double-Click ដើម្បីបើក Bot លើ Windows
├── requirements.txt                         # បញ្ជីបណ្ណាល័យ Python
├── .env.example                             # គំរូសម្រាប់កំណត់ Token & API Key
├── src/
│   ├── config.py                            # ការកំណត់ Configuration
│   ├── models.py                            # រចនាសម្ព័ន្ធទិន្នន័យ Pydantic
│   ├── excel_service.py                     # អាន Catalog និងសរសេរចូល Excel + Backup + Undo
│   ├── ai_agent.py                          # Gemini Multimodal AI Agent អាន PDF ខ្មែរ/អង់គ្លេស
│   ├── storage.py                           # SQLite Database រក្សាប្រវត្តិ និងត្រួតពិនិត្យ Duplicate
│   └── telegram_bot.py                      # Telegram Bot & Inline Confirmation Buttons
└── tests/
    └── test_workflow.py                     # តេស្តស្វ័យប្រវត្តិ (pytest)
```
