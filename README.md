# 🧠 Advanced Message Classifier

A machine-learning powered CLI tool that classifies messages into **7 categories** — Spam, Promotional, Scam, Phishing, OTP, Personal, and Normal — with explainability, confidence scores, and color-coded Excel reports.

---

## ✨ Features

- **7-category classification** using TF-IDF + Logistic Regression
- **Explainability** — highlights suspicious words and explains why a message was flagged
- **Confidence bars** — shows probability scores for top categories in the terminal
- **Batch mode** — drop a `.txt` file to classify all messages at once
- **Excel export** — auto-generates a color-coded `spam_report.xlsx` after every classification
- **Session history** — review your last 5 classifications from the terminal
- **Drag-and-drop support** — pass a `.txt` file as a command-line argument

---

## 📁 Project Structure

```
.
├── classifier.py       # Main application
├── requirements.txt    # Python dependencies
├── spam_report.xlsx    # Auto-generated classification report (created on first run)
└── messages.txt        # (Optional) Your batch input file
```

---

## 🚀 Getting Started

### 1. Clone the repository

```bash
git clone https://github.com/your-username/message-classifier.git
cd message-classifier
```

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

### 3. Run the classifier

```bash
python classifier.py
```

---

## 🖥️ Usage

### Interactive Mode

Type any message at the prompt and press Enter:

```
📩 > Congratulations! You've won a FREE iPhone. Click here to claim!
```

**Output:**
```
🚨  SPAM  (94.3% confidence)
  📌 Why: Contains unsolicited promotional or mass-marketing language.
  🔍 Suspicious words: FREE, WIN, CLAIM
```

### Batch Mode (`.txt` file)

```
📩 > file: messages.txt
```

Each line in the `.txt` file is treated as one message. A summary and Excel report are generated automatically.

### Drag-and-Drop (Command Line)

```bash
python classifier.py messages.txt
```

### Other Commands

| Command       | Action                        |
|---------------|-------------------------------|
| `history`     | Show last 5 classifications   |
| `help`        | Display category guide        |
| `quit`        | Exit the program              |

---

## 📊 Categories

| Icon | Category    | Description                                      |
|------|-------------|--------------------------------------------------|
| 🚨   | Spam        | Unsolicited mass-marketing messages              |
| 📢   | Promotional | Advertising content from businesses             |
| ⚠️   | Scam        | Urgent language designed to trick or defraud    |
| 🎣   | Phishing    | Links or requests for sensitive information     |
| 🔐   | OTP         | One-time password / authentication codes        |
| 💬   | Personal    | Personal messages between individuals           |
| ✅   | Normal      | Legitimate messages with no suspicious patterns |

---

## 📄 Excel Report (`spam_report.xlsx`)

Every classification is saved to `spam_report.xlsx` with the following columns:

| Column            | Description                          |
|-------------------|--------------------------------------|
| `#`               | Row number                           |
| `Timestamp`       | Date and time of classification      |
| `Message`         | The original message text            |
| `Category`        | Predicted category (color-coded)     |
| `Confidence %`    | Model confidence score               |
| `Suspicious Words`| Flagged keywords                     |
| `Reason`          | Human-readable explanation           |
| `Source`          | `manual` or the batch filename       |

---

## ⚙️ How It Works

1. **Training** — On startup, the model trains on ~60 labeled examples using a `TfidfVectorizer` (bigrams, 8000 features) + `LogisticRegression` pipeline.
2. **Classification** — The message is vectorized and the model returns a category with probability scores.
3. **Explainability** — Suspicious keywords from a curated word list are matched against the message and highlighted.
4. **Export** — Results are appended to an Excel file and styled with category-specific colors.

---

## 🛠️ Requirements

- Python 3.7+
- See `requirements.txt` for all dependencies

---

## 📝 License

MIT License. Feel free to use, modify, and distribute.
