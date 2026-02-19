# SMS Thank-You Auto-Sender

A CLI tool that reads attendee names from an Excel file, matches them against Google Contacts to find phone numbers, and sends bulk thank-you SMS messages via CoolSMS API.

[한국어](README_KO.md)

## Features

- **Google Contacts Matching** — Automatically searches contacts by name to extract phone numbers
- **Duplicate Name Handling** — Exports candidates to Excel for manual selection
- **SMS/LMS Auto-Detection** — Automatically switches based on message length (90-byte threshold)
- **3-Level Safety** — dry-run → test send → production send with confirmation
- **Retry Failed Sends** — Re-sends only failed messages from the result file

## Workflow

```
[Excel List] → STEP 1: Google Contacts Matching → [3 Result Excel Files]
                                                          ↓
                                                  (User Review/Edit)
                                                          ↓
[Matched.xlsx] → STEP 3: SMS Sending → [Results.xlsx]
                                                ↓
                                        (On failure) --retry
```

## Project Structure

```
sms-thankyou/
├── step1_match.py          # STEP 1: Name → Google Contacts matching
├── step3_send.py           # STEP 3: SMS/LMS sending
├── config.py               # Paths and API configuration
├── requirements.txt        # Python dependencies
├── .env.example            # Environment variable template
├── utils/
│   ├── google_contacts.py  # Google People API integration
│   ├── excel_handler.py    # Excel read/write utilities
│   └── sms_sender.py       # CoolSMS sending module
├── docs/                   # Documentation and message templates
├── tests/                  # Test code
├── scripts/                # Utility scripts
├── data/
│   ├── input/              # Input Excel files
│   └── output/             # Matching results and send results
└── credentials/            # Google OAuth credentials (git-ignored)
```

## Prerequisites

### 1. Install Python Packages

```bash
pip install -r requirements.txt
```

### 2. Google People API Setup

1. Create a project in [Google Cloud Console](https://console.cloud.google.com/)
2. Enable the People API
3. Create an OAuth 2.0 Client ID (Desktop app)
4. Save the client JSON as `credentials/google_oauth.json`
5. Add your email as a test user in the OAuth consent screen

### 3. CoolSMS Setup

1. Sign up at [CoolSMS](https://coolsms.co.kr/)
2. Generate API Key / Secret in the [console](https://console.coolsms.co.kr/)
3. Register a sender phone number (identity verification required)
4. Top up your account balance

### 4. Environment Variables

```bash
cp .env.example .env
```

Edit `.env` with your actual credentials:

```env
COOLSMS_API_KEY=your_api_key
COOLSMS_API_SECRET=your_api_secret
COOLSMS_SENDER_PHONE=your_registered_phone
GOOGLE_CREDENTIALS_PATH=credentials/google_oauth.json
```

## Usage

### STEP 1: Google Contacts Matching

```bash
# Basic usage
python step1_match.py --input data/input/attendees.xlsx

# Specify name column
python step1_match.py --input data/input/attendees.xlsx --name-column "Name"

# Specify output directory
python step1_match.py --input data/input/attendees.xlsx --output-dir data/output/
```

**Output Files:**
| File | Description |
|------|-------------|
| `1_매칭완료.xlsx` | Matched names with phone numbers |
| `2_동명이인.xlsx` | Duplicate name candidates (selection required) |
| `3_미매칭.xlsx` | Names not found in contacts |

### STEP 3: SMS Sending

```bash
# 1) Dry-run (preview send list only)
python step3_send.py --message "Thank you for attending."

# 2) Load message from file + dry-run
python step3_send.py --message-file docs/message.md

# 3) Test send (1 message to your own phone)
python step3_send.py --message-file docs/message.md --test-phone 01012345678

# 4) Production send (with confirmation prompt)
python step3_send.py --message-file docs/message.md --send

# 5) Retry failed sends
python step3_send.py --message-file docs/message.md --retry --send
```

**Options:**
| Option | Description |
|--------|-------------|
| `--message` | Message text (inline) |
| `--message-file` | Message file path |
| `--test-phone` | Test recipient number |
| `--limit` | Limit test send count |
| `--send` | Production send mode |
| `--retry` | Retry failed sends |
| `--delay` | Send interval in seconds (default: 0.5) |
| `--input-dir` | Match result directory (default: data/output/) |

## SMS vs LMS

| Type | SMS | LMS |
|------|-----|-----|
| Threshold | ≤ 90 bytes | > 90 bytes |
| Korean chars | ~45 chars | ~1,000 chars |
| Cost per msg | ~20 KRW | ~50 KRW |

Message type is determined automatically based on EUC-KR encoded byte length.

## Tech Stack

- **Python 3.8+**
- **Google People API** — Contact search (OAuth 2.0)
- **CoolSMS SDK** — SMS/LMS delivery
- **openpyxl** — Excel file handling
- **python-dotenv** — Environment variable management

## License

MIT License
