# 🐾 Vocabulary Tracker for Everyone by Dyu (English Edition)

A cozy, open-source **25-theme spreadsheet & Google Sheets vocabulary tracker** designed for daily **6–10 foreign language words**, interactive spaced-repetition review, flashcard self-testing, and an evolving companion mascot across **6 daily milestones (`0% → 10% → 35% → 60% → 80% → 100%`)**.

> **Zero bloat, zero hidden clutter:** Every workbook uses **strictly 4 visible tabs** (`📖 Guide`, `Dashboard`, `📚 Vocab Bank`, `📊 Weekly & Monthly Stats`), clean `en_US` (`YYYY-MM-DD`) formatting, and pre-loaded sample decks across **7 languages** (Spanish, Japanese JLPT, French, Korean TOPIK, Mandarin HSK, German, Italian).

---

## ⚡ Quick 1-Line Download (No Manual Clicking)

Download only the edition and companions you want directly to your Desktop:

### Windows (PowerShell — automatically runs `Unblock-File` for `.xlsm` macros)
```powershell
irm https://raw.githubusercontent.com/Thitrongdan202/Vocabulary-tracker-by-Dyu/main/install.ps1 | iex
```

### macOS / Linux (Terminal)
```bash
curl -fsSL https://raw.githubusercontent.com/Thitrongdan202/Vocabulary-tracker-by-Dyu/main/install.sh | bash
```

*(Non-interactive example: `./install.sh --edition excel_universal_offline --group cats`)*

---

## 📦 4 Editions Included (100 Workbooks Total)

| Edition Folder | Format | Best For | Key Features |
| :--- | :---: | :--- | :--- |
| `templates/pro_macro/` | `.xlsm` | **Windows Excel (2016–365)** | 12 rounded pastel buttons, `🎲 Roll Dice` Fisher-Yates picker, silky **Ease-Out Cubic** chart & pet animations (`FX: ON/OFF`), 1-click pastel Shape checkboxes, date auto-save (`_History`), month switcher |
| `templates/excel_universal_offline/` | `.xlsx` | **Windows & Mac Excel (Zero Macros)** | Native **Form Control CheckBoxes** (no M365-only controls) + **Linked Picture** (`_PetFrames`) 6-stage dynamic pet + Flashcard toggles — works cleanly offline on Excel 2016–365 |
| `templates/google_sheets_edition/` | `.xlsx` | **Google Sheets Desktop** | Native 1-click Google Sheets checkboxes, dynamic `=INDEX('_Assets'!...)` 6-stage pet formula, optional zero-OAuth `onEdit(e)` auto-save script |
| `templates/mobile_portrait_sheets/` | `.xlsx` | **Google Sheets Mobile (iOS / Android)** | Single-column portrait cards, oversized tap targets, clean stacked charts for vertical screens |

---

## ✨ Core Features

1. **6 Daily Evolution Milestones (`0%`, `10%`, `35%`, `60%`, `80%`, `100%`):**
   - Pick your daily word goal (**6–10 words/day**, default `8`).
   - Every checked word fills the progress ring/gauge and evolves your companion from sleeping (`0%`) to celebrating (`100%`).
2. **Two-Way `Dashboard ↔ 📚 Vocab Bank` Sync + Auto-Promote:**
   - Pick active words from the **Word ▼** dropdown or type custom words inline (auto-fills pronunciation & English meaning).
   - Marking a word **Done** updates its Mastery Level to `Mastered`, increments its review count, and schedules its next SRS review (`+1 / +3 / +7 / +14 days`).
   - Once all `Reviewing` words are cleared, up to 10 `New` words automatically promote into `Reviewing`.
3. **Built-in Flashcard Mode (`📚 Vocab Bank`):**
   - Toggle **Hide Meaning** or **Hide Word** to quiz your active recall directly inside the spreadsheet.
4. **Weekly & Monthly Analytics (`📊 Weekly & Monthly Stats`):**
   - Filter by **Month**, **Year**, and **Period** (`Full Month` or `Week 1`–`Week 5`), earn automatic achievement badges (`★ Unlocked`), and track S/A/B/C consistency ranks.

---

## 🎨 About the Artwork & Easy Companion Customization

* **AI-Generated Art Disclosure:** All 25 cozy chibi companion sprite sets (6 stages each) and pastel scenery banners were created as supportive visual assets for open-source community use.
* **Want to swap in your own cat, dog, OC, or stickers?** Every workbook supports a simple 3-step customization:
  1. Unhide the companion frame helper sheet (`_PetFrames` in Excel Offline or `_Assets` in Google Sheets).
  2. Replace the **6 square PNG images** in cells `B2:B7` corresponding to `0%`, `10%`, `35%`, `60%`, `80%`, and `100%`.
  3. Hide the sheet again — your Dashboard will automatically evolve through your custom images!

---

## 🖼️ Supporting Views (Guide, Flashcards, Stats, Offline & Mobile)

| Guide & Customize Card | Vocab Bank & Flashcards |
| :---: | :---: |
| ![Guide Preview](previews/00_Guide_and_Customize_preview.png) | ![Vocab Bank Preview](previews/00_Vocab_Flashcard_preview.png) |

| Weekly & Monthly Stats | Universal Offline (`.xlsx`) | Mobile Portrait |
| :---: | :---: | :---: |
| ![Stats Preview](previews/00_Stats_Weekly_preview.png) | ![Offline Preview](previews/00_Offline_Universal_preview.png) | ![Mobile Preview](previews/00_Mobile_Portrait_preview.png) |

---

## 🐾 All 25 Cozy Companion Themes

### 🐱 Chibi Cats (`01`–`05`)
| # | Theme | Sample Language | Signature Analytics Charts | Preview |
| :-: | :--- | :---: | :--- | :---: |
| **01** | **Strawberry Mochi Calico** | Spanish | Daily Donut + 30-Day Smooth Area + Top Topics Horizontal Bar | ![01](previews/01_Strawberry_Mochi_Calico_preview.png) |
| **02** | **Matcha Cream Ragdoll** | Japanese (JLPT) | Stacked Column (New vs Reviews) + Monthly Radial Gauge + 7-Day Sparkline | ![02](previews/02_Matcha_Cream_Ragdoll_preview.png) |
| **03** | **Lavender Starlight Fold** | Korean (TOPIK) | 5-Part-of-Speech Radar + 5-Week Retention Line + Progress Ring | ![03](previews/03_Lavender_Starlight_Fold_preview.png) |
| **04** | **Honey Apricot Munchkin** | French | Daily Words vs KPI Combo + 100% Mastery Stacked Bar + Donut | ![04](previews/04_Honey_Apricot_Munchkin_preview.png) |
| **05** | **Cloud Sky Shorthair** | German | This Week vs Last Week Clustered Bar + 14-Day Review Area + Dual Donut | ![05](previews/05_Cloud_Sky_Shorthair_preview.png) |

### 🐶 Cozy Japanese Dogs (`06`–`10`)
| # | Theme | Sample Language | Signature Analytics Charts | Preview |
| :-: | :--- | :---: | :--- | :---: |
| **06** | **Sakura Shiba Inu** | Japanese (JLPT) | Daily Donut + 30-Day Smooth Area + Top Topics Horizontal Bar | ![06](previews/06_Sakura_Shiba_Inu_preview.png) |
| **07** | **Yuzu Akita Pup** | Japanese (JLPT) | Stacked Column (New vs Reviews) + Monthly Radial Gauge + 7-Day Sparkline | ![07](previews/07_Yuzu_Akita_Pup_preview.png) |
| **08** | **Matcha Japanese Spitz** | Japanese (JLPT) | 5-Part-of-Speech Radar + 5-Week Retention Line + Progress Ring | ![08](previews/08_Matcha_Japanese_Spitz_preview.png) |
| **09** | **Maple Chin Pup** | Japanese (JLPT) | Daily Words vs KPI Combo + 100% Mastery Stacked Bar + Donut | ![09](previews/09_Maple_Chin_Pup_preview.png) |
| **10** | **Snow Hokkaido Ken** | Japanese (JLPT) | This Week vs Last Week Clustered Bar + 14-Day Review Area + Dual Donut | ![10](previews/10_Snow_Hokkaido_Ken_preview.png) |

### 🍊 Chill Capybaras (`11`–`13`)
| # | Theme | Sample Language | Signature Analytics Charts | Preview |
| :-: | :--- | :---: | :--- | :---: |
| **11** | **Yuzu Onsen Capybara** | Japanese (JLPT) | Daily Donut + 30-Day Smooth Area + Top Topics Horizontal Bar | ![11](previews/11_Yuzu_Onsen_Capybara_preview.png) |
| **12** | **Matcha Picnic Capybara** | French | Stacked Column (New vs Reviews) + Monthly Radial Gauge + 7-Day Sparkline | ![12](previews/12_Matcha_Picnic_Capybara_preview.png) |
| **13** | **Sunset Beach Capybara** | Spanish | Daily Words vs KPI Combo + 100% Mastery Stacked Bar + Donut | ![13](previews/13_Sunset_Beach_Capybara_preview.png) |

### 🐻 Panda & Bears (`14`–`17`)
| # | Theme | Sample Language | Signature Analytics Charts | Preview |
| :-: | :--- | :---: | :--- | :---: |
| **14** | **Bamboo Mochi Panda** | Mandarin (HSK) | 5-Part-of-Speech Radar + 5-Week Retention Line + Progress Ring | ![14](previews/14_Bamboo_Mochi_Panda_preview.png) |
| **15** | **Berry Plush Lotso** | Korean (TOPIK) | This Week vs Last Week Clustered Bar + 14-Day Review Area + Dual Donut | ![15](previews/15_Berry_Plush_Lotso_preview.png) |
| **16** | **Caramel Latte Bear** | French | Daily Donut + 30-Day Marker Line + Horizontal Topic Mastery Stacked Bar | ![16](previews/16_Caramel_Latte_Bear_preview.png) |
| **17** | **Aurora Polar Bear** | German | Daily Radial Gauge + Words vs Goal Clustered Column + Part-of-Speech Bar | ![17](previews/17_Aurora_Polar_Bear_preview.png) |

### 🐰 Bunny, Penguin & Seal (`18`–`20`)
| # | Theme | Sample Language | Signature Analytics Charts | Preview |
| :-: | :--- | :---: | :--- | :---: |
| **18** | **Peachy Clover Bunny** | Spanish | Daily Donut + 30-Day Stacked Area (Mastered vs Learning) + 7-Day Sparkline | ![18](previews/18_Peachy_Clover_Bunny_preview.png) |
| **19** | **Starry Ice Penguin** | Korean (TOPIK) | Daily Donut + 5-Week Actual vs Target Combo + Topic Radar | ![19](previews/19_Starry_Ice_Penguin_preview.png) |
| **20** | **Milky Pearl Seal** | Italian | Dual Donut (Daily & Monthly) + 5-Week 100% Mastery + 30-Day Growth Line | ![20](previews/20_Milky_Pearl_Seal_preview.png) |

### 🍂 Cozy Wildlife Collection (`21`–`25`)
| # | Theme | Sample Language | Signature Analytics Charts | Preview |
| :-: | :--- | :---: | :--- | :---: |
| **21** | **Cinnamon Maple Red Panda** | Mandarin (HSK 2–4) | Daily Donut + 30-Day Marker Line + Horizontal Topic Mastery Stacked Bar | ![21](previews/21_Cinnamon_Maple_RedPanda_preview.png) |
| **22** | **Mint Shell Sea Otter** | Spanish (DELE A2–B2) | Daily Radial Gauge + Words vs Goal Clustered Column + Part-of-Speech Bar | ![22](previews/22_Mint_Shell_SeaOtter_preview.png) |
| **23** | **Butter Daisy Quokka** | French (DELF A2–B2) | Daily Words vs KPI Combo + 100% Mastery Stacked Bar + Donut | ![23](previews/23_Butter_Daisy_Quokka_preview.png) |
| **24** | **Rose Oasis Fennec** | Korean (TOPIK I–II) | 5-Part-of-Speech Radar + 5-Week Retention Line + Progress Ring | ![24](previews/24_Rose_Oasis_Fennec_preview.png) |
| **25** | **Blueberry Muffin Hamster** | Japanese (JLPT N5–N3) | Daily Donut + 30-Day Stacked Area (Mastered vs Learning) + 7-Day Sparkline | ![25](previews/25_Blueberry_Muffin_Hamster_preview.png) |

---

## 🛠️ Rebuilding From Source (Optional)

If you want to customize sample decks in [`scripts/vocab_data.py`](scripts/vocab_data.py) or theme colors and regenerate all 100 workbooks + previews (Windows + Python + Microsoft Excel required for `.xlsm`/COM enhancement):

```powershell
pip install openpyxl xlsxwriter pillow pywin32
python scripts/build_all.py
```

---

## 📄 License

Free & Open-Source for personal learning and community sharing.
