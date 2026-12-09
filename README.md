# 🕌 Automated Prayer Time Email

A Python script that automatically fetches daily prayer times and sends them via email using Microsoft Outlook.

## 📋 Features

- 🕌 Fetches daily prayer times for Hulu Langat, Selangor
- 📧 Sends automated email via Microsoft Outlook
- 🔄 3 API fallback system to ensure reliability
- 📅 Displays both Masihi & Hijri date
- 💬 Random Islamic quotes from Al-Quran
- 📝 Logging system for tracking success/errors
- 🗓️ Compatible with Windows Task Scheduler

## 🔧 Requirements

### Dependencies

```bash
pip install pywin32
pip install requests
```

## ⚙️ Configuration

Edit these variables in the script:

```python
ZONE_CODE       = "SGR01"                       # JAKIM Zone Code
ZONE_NAME       = "Hulu Langat"                 # Zone Name
TARGET_STATE    = "Selangor"                    # Target State
TARGET_ZONE     = "Hulu Langat"                 # Target Zone / Daerah
EMAIL_RECIPIENT = "hazmihashim11@gmail.com"     # Email Recipient
LOG_FILE        = "log.txt"                     # Log File Name
```

### JAKIM Zone Codes (Sample)

| Zone Code | Area |
| :--- | :--- |
| `WLY01` | Kuala Lumpur |
| `SGR01` | Hulu Langat |
| `WLY01` | Putrajaya |

Full zone code list: [https://www.e-solat.gov.my](https://www.e-solat.gov.my)

## 🔄 API Fallback System

The script uses 3 APIs in order of priority:

| Priority | API | URL |
| :--- | :--- | :--- |
| 1st | JAKIM e-Solat (Primary) | `e-solat.gov.my` |
| 2nd | Aladhan (Secondary) | `api.aladhan.com` |
| 3rd | Muslim Salat (Tertiary) | `muslimsalat.com` |

If all 3 APIs fail, email will be sent with `"Prayer times unavailable"` message.

## 👨‍💻 Author

- **Author:** HARDZMY
- **Created:** 21 October 2024
- **Last Update:** 09 December 2026
