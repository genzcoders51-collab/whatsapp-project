# WhatsApp Fee System (WFS)

## Quick Start

### Windows
```
run.bat
```

### Linux / Mac
```
bash run.sh
```

### Manual
```bash
pip install -r requirements.txt
python app.py
```

Then open: http://localhost:5000

---

## Excel Format Required

| Student ID | Student Name | Mobile | Class | Course | Batch | Fee Status | Due Amount |
|---|---|---|---|---|---|---|---|
| 1001 | Ali Khan | 923001234567 | Class 9 | CIT | Morning | Pending | 5000 |

**Mobile format:** Must start with 92 followed by 10 digits (923XXXXXXXXX)
**Fee Status:** Must be exactly "Paid" or "Pending"

---

## Features
- Upload Excel → Auto import/update student records
- Filter students by class, course, fee status
- Send WhatsApp messages using templates
- Dynamic variables: {Student_Name}, {Due_Amount}, {Class}, {Course}, {Batch}
- Message logs and reports (export Excel + PDF)
- WhatsApp Business API integration

---

## WhatsApp API Setup
1. Go to developers.facebook.com
2. Create App → Business → WhatsApp
3. Copy Phone Number ID and Access Token
4. Enter in Settings page

Without API keys → system runs fully, messages log as "Failed" (for testing)
