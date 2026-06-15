# ============================================================
#  Advanced Message Classifier — 10/10 Recruiter Edition
#  Features:
#    ✅ 7 categories: Spam, Promotional, Scam, Phishing,
#                     Normal, OTP, Personal
#    ✅ Drop a .txt file → classify all → export Excel report
#    ✅ Paste email → highlights suspicious words → explains why
#    ✅ Confidence bar, color-coded Excel, session history
#
#  Install: pip install scikit-learn pandas openpyxl colorama
#  Run:     py spam_classifier_pro.py
# ============================================================

import os
import re
import sys
from datetime import datetime
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.linear_model import LogisticRegression
from sklearn.pipeline import Pipeline

try:
    from colorama import init, Fore, Style
    init(autoreset=True)
    HAS_COLOR = True
except ImportError:
    HAS_COLOR = False
    class Fore:
        RED=GREEN=YELLOW=CYAN=MAGENTA=BLUE=WHITE=''
    class Style:
        BRIGHT=RESET_ALL=''

EXCEL_FILE = "spam_report.xlsx"

# ─────────────────────────────────────────────────────────────
#  CATEGORY CONFIG
# ─────────────────────────────────────────────────────────────
CATEGORIES = {
    "spam":        {"icon": "🚨", "color": "FFC7CE", "font": "9C0006"},
    "promotional": {"icon": "📢", "color": "FFEB9C", "font": "9C6500"},
    "scam":        {"icon": "⚠️ ", "color": "F4CCCC", "font": "990000"},
    "phishing":    {"icon": "🎣", "color": "E6B8A2", "font": "7B3F00"},
    "otp":         {"icon": "🔐", "color": "CFE2FF", "font": "084298"},
    "personal":    {"icon": "💬", "color": "D5F5E3", "font": "145A32"},
    "normal":      {"icon": "✅", "color": "C6EFCE", "font": "276221"},
}

# ─────────────────────────────────────────────────────────────
#  SUSPICIOUS WORDS (for explainability)
# ─────────────────────────────────────────────────────────────
SUSPICIOUS_WORDS = {
    "spam":        ["free","win","winner","prize","click","claim","selected","reward",
                    "exclusive","offer","limited","deal","buy","cheap","discount","sale",
                    "cash","money","earn","income","profit","rich","100%","guaranteed"],
    "scam":        ["verify","account","suspended","urgent","immediately","action required",
                    "confirm","security","alert","warning","compromised","locked","access",
                    "password","login","update","expire","unusual","activity"],
    "phishing":    ["http://","https://","bit.ly","tinyurl","click here","login",
                    "bank","paypal","amazon","netflix","password","credential",
                    "verify your","update your","confirm your","account details"],
    "promotional": ["shop","sale","off","discount","coupon","deal","offer","save",
                    "% off","buy now","order now","shop now","subscribe","membership"],
    "otp":         ["otp","one time","passcode","verification code","do not share",
                    "valid for","expires","2fa","authentication","code is"],
}

REASONS = {
    "spam":        "Contains unsolicited promotional or mass-marketing language.",
    "promotional": "Contains advertising or marketing content from a business.",
    "scam":        "Contains urgent language designed to trick or defraud.",
    "phishing":    "Contains links or requests for sensitive personal information.",
    "otp":         "Contains an authentication or one-time password code.",
    "personal":    "Appears to be a personal message between individuals.",
    "normal":      "No suspicious patterns detected. Appears legitimate.",
}

# ─────────────────────────────────────────────────────────────
#  TRAINING DATA
# ─────────────────────────────────────────────────────────────
TRAIN_DATA = [
    # SPAM
    ("Congratulations! You've won a FREE iPhone. Click here to claim now!", "spam"),
    ("WINNER!! You have been selected to receive a £900 prize reward!", "spam"),
    ("FREE entry in 2 a weekly competition to win FA Cup final tkts!", "spam"),
    ("Get rich quick! Make $5000 a week from home. No experience needed.", "spam"),
    ("Hot singles in your area want to meet you tonight!", "spam"),
    ("Claim your reward now. You have been specially selected.", "spam"),
    ("Make money fast! Join our program and earn thousands per week.", "spam"),
    ("You won! Call now to claim your vacation package prize.", "spam"),
    ("Buy cheap Viagra online. Best prices guaranteed!", "spam"),
    ("FREE SMS! Reply YES to receive your exclusive prize notification.", "spam"),

    # PROMOTIONAL
    ("Up to 50% off on all electronics this weekend only!", "promotional"),
    ("Your exclusive membership offer expires tonight. Renew now.", "promotional"),
    ("Flash sale! 30% discount on selected items. Shop before midnight.", "promotional"),
    ("New arrivals in store! Check our latest collection now.", "promotional"),
    ("Subscribe to our newsletter and get 10% off your first order.", "promotional"),
    ("Don't miss our biggest sale of the year. Limited stock!", "promotional"),
    ("Shop now and get free delivery on orders above ₹499.", "promotional"),
    ("Exclusive deal for you: Buy 2 Get 1 FREE on all shirts.", "promotional"),

    # SCAM
    ("Urgent: Your account has been compromised. Verify now!", "scam"),
    ("FINAL NOTICE: Your loan application approved. Call now.", "scam"),
    ("Your credit card has been charged $999. Call to dispute.", "scam"),
    ("You have a pending package. Pay small fee to release delivery.", "scam"),
    ("Alert: Suspicious login detected. Verify your identity immediately.", "scam"),
    ("Your SIM will be blocked. Call customer care immediately.", "scam"),
    ("Income tax refund of ₹15,420 approved. Share bank details.", "scam"),
    ("Congratulations! KBC lottery winner. Send Aadhar to claim.", "scam"),

    # PHISHING
    ("Your PayPal account is suspended. Login at http://paypal-secure.xyz", "phishing"),
    ("Click here to verify your bank account: http://bit.ly/2xYz", "phishing"),
    ("Your Netflix password has expired. Update now: http://netflix-login.co", "phishing"),
    ("Amazon: Your order is on hold. Confirm details at amaz0n-help.com", "phishing"),
    ("Dear customer, confirm your credentials to avoid account closure.", "phishing"),
    ("Your account will be deleted unless you verify your email now.", "phishing"),
    ("SBI Alert: Update your KYC immediately to avoid account freeze.", "phishing"),

    # OTP
    ("Your OTP for login is 482910. Valid for 10 minutes. Do not share.", "otp"),
    ("784321 is your verification code for Swiggy. Do not share this.", "otp"),
    ("Use OTP 291847 to complete your transaction. Expires in 5 mins.", "otp"),
    ("Your 2FA code is 558821. If you didn't request this, ignore.", "otp"),
    ("193847 is your Amazon verification code. Do not share with anyone.", "otp"),
    ("One-time password: 672910. This code expires in 15 minutes.", "otp"),

    # PERSONAL
    ("Hey, are you coming to the party tonight?", "personal"),
    ("Can we reschedule our meeting to 3pm tomorrow?", "personal"),
    ("Happy birthday! Hope you have a wonderful day.", "personal"),
    ("Just wanted to check in and see how you're doing.", "personal"),
    ("I'll pick up groceries on my way home. Need anything?", "personal"),
    ("Did you watch the match last night? What a game!", "personal"),
    ("Mom says dinner is ready. Come home soon!", "personal"),
    ("Miss you! Let's catch up soon over coffee.", "personal"),

    # NORMAL
    ("The meeting has been moved to conference room B at 3pm.", "normal"),
    ("Your order has been shipped and will arrive by Thursday.", "normal"),
    ("Please review the attached document and share your feedback.", "normal"),
    ("Reminder: Doctor appointment at 10am tomorrow.", "normal"),
    ("Staff meeting at 9am in the main hall. Please be on time.", "normal"),
    ("Your subscription renewal is due next month.", "normal"),
    ("The project report is due on Friday. Let me know if help needed.", "normal"),
    ("Thank you for your purchase. Your receipt is attached.", "normal"),
    ("Your flight is confirmed. Check-in opens 24 hours before departure.", "normal"),
]

# ─────────────────────────────────────────────────────────────
#  TRAIN
# ─────────────────────────────────────────────────────────────
def train_model():
    texts  = [t for t, _ in TRAIN_DATA]
    labels = [l for _, l in TRAIN_DATA]
    model  = Pipeline([
        ("tfidf", TfidfVectorizer(
            stop_words="english", ngram_range=(1, 2),
            max_features=8000, sublinear_tf=True
        )),
        ("clf", LogisticRegression(max_iter=1000, C=5.0, solver="lbfgs"))
    ])
    model.fit(texts, labels)
    return model

# ─────────────────────────────────────────────────────────────
#  CLASSIFY
# ─────────────────────────────────────────────────────────────
def classify(model, text):
    pred    = model.predict([text])[0]
    proba   = model.predict_proba([text])[0]
    classes = model.classes_.tolist()
    scores  = {c: round(proba[i] * 100, 1) for i, c in enumerate(classes)}
    return pred, scores

# ─────────────────────────────────────────────────────────────
#  EXPLAINABILITY — highlight suspicious words
# ─────────────────────────────────────────────────────────────
def explain(text, pred):
    found = []
    text_lower = text.lower()

    # Check words from predicted category + scam/phishing always
    check_cats = [pred] + (["scam", "phishing"] if pred not in ["scam","phishing"] else [])
    for cat in check_cats:
        for word in SUSPICIOUS_WORDS.get(cat, []):
            if word.lower() in text_lower and word not in found:
                found.append(word)

    return found, REASONS.get(pred, "Classification based on message patterns.")


def highlight_text(text, words):
    """Return text with suspicious words highlighted (terminal color)."""
    highlighted = text
    for word in sorted(words, key=len, reverse=True):
        pattern = re.compile(re.escape(word), re.IGNORECASE)
        if HAS_COLOR:
            highlighted = pattern.sub(
                Fore.RED + Style.BRIGHT + word.upper() + Style.RESET_ALL,
                highlighted
            )
        else:
            highlighted = pattern.sub(f"[!!{word.upper()}!!]", highlighted)
    return highlighted

# ─────────────────────────────────────────────────────────────
#  DISPLAY SINGLE RESULT
# ─────────────────────────────────────────────────────────────
def display_result(text, pred, scores, found_words, reason):
    info   = CATEGORIES[pred]
    conf   = scores[pred]
    BAR    = 28

    print("\n" + "═" * 58)
    print(f"  {info['icon']}  {pred.upper()}  ({conf}% confidence)")
    print("  " + "─" * 54)

    # Confidence bars for all categories
    sorted_scores = sorted(scores.items(), key=lambda x: x[1], reverse=True)
    for cat, pct in sorted_scores[:4]:
        bar = "█" * int(BAR * pct / 100)
        ico = CATEGORIES[cat]["icon"]
        if HAS_COLOR and cat == pred:
            print(f"  {ico} {cat:<12} {Fore.YELLOW}[{bar:<{BAR}}]{Style.RESET_ALL} {pct}%")
        else:
            print(f"  {ico} {cat:<12} [{bar:<{BAR}}] {pct}%")

    # Explanation
    print("  " + "─" * 54)
    print(f"  📌 Why: {reason}")

    if found_words:
        print(f"\n  🔍 Suspicious words found:")
        highlighted = highlight_text(text, found_words)
        print(f"  → {highlighted}")
        print(f"\n  Flagged: {', '.join([w.upper() for w in found_words])}")

    print(f"\n  💾 Saved to {EXCEL_FILE}")
    print("═" * 58 + "\n")

# ─────────────────────────────────────────────────────────────
#  EXCEL
# ─────────────────────────────────────────────────────────────
def save_to_excel(records):
    cols = ["#", "Timestamp", "Message", "Category", "Confidence %",
            "Suspicious Words", "Reason", "Source"]

    if os.path.exists(EXCEL_FILE):
        df = pd.read_excel(EXCEL_FILE)
    else:
        df = pd.DataFrame(columns=cols)

    new_rows = []
    for i, r in enumerate(records):
        new_rows.append({
            "#":                len(df) + i + 1,
            "Timestamp":        r["ts"],
            "Message":          r["msg"],
            "Category":         r["pred"].upper(),
            "Confidence %":     r["conf"],
            "Suspicious Words": ", ".join(r["words"]) if r["words"] else "—",
            "Reason":           r["reason"],
            "Source":           r.get("source", "manual"),
        })

    df = pd.concat([df, pd.DataFrame(new_rows)], ignore_index=True)
    df.to_excel(EXCEL_FILE, index=False)
    style_excel()


def style_excel():
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active

    header_fill = PatternFill("solid", fgColor="2E4057")
    thin = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"),  bottom=Side(style="thin")
    )

    col_widths = [4, 18, 55, 14, 14, 30, 45, 10]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w

    for row in ws.iter_rows():
        for cell in row:
            cell.border    = thin
            cell.alignment = Alignment(
                horizontal="center" if cell.column not in [3, 6, 7] else "left",
                vertical="center", wrap_text=True
            )
            if cell.row == 1:
                cell.fill = header_fill
                cell.font = Font(bold=True, color="FFFFFF", size=10)
            elif cell.column == 4 and cell.value:
                cat = cell.value.lower()
                cfg = CATEGORIES.get(cat, {})
                if cfg:
                    cell.fill = PatternFill("solid", fgColor=cfg["color"])
                    cell.font = Font(color=cfg["font"], bold=True)

    ws.row_dimensions[1].height = 22
    for row in ws.iter_rows(min_row=2):
        ws.row_dimensions[row[0].row].height = 45

    wb.save(EXCEL_FILE)

# ─────────────────────────────────────────────────────────────
#  BATCH: process a .txt file
# ─────────────────────────────────────────────────────────────
def batch_classify(model, filepath):
    if not os.path.exists(filepath):
        print(f"  ❌ File not found: {filepath}")
        return

    with open(filepath, "r", encoding="utf-8") as f:
        lines = [l.strip() for l in f.readlines() if l.strip()]

    if not lines:
        print("  ❌ File is empty.")
        return

    print(f"\n  📂 Processing {len(lines)} message(s) from: {filepath}")
    print("  " + "─" * 50)

    records = []
    counts  = {cat: 0 for cat in CATEGORIES}

    for i, msg in enumerate(lines, 1):
        pred, scores  = classify(model, msg)
        found, reason = explain(msg, pred)
        conf          = scores[pred]
        counts[pred] += 1

        ico   = CATEGORIES[pred]["icon"]
        short = msg[:50] + ("…" if len(msg) > 50 else "")
        print(f"  [{i:>3}] {ico} {pred.upper():<12} ({conf}%)  {short}")

        records.append({
            "ts":     datetime.now().strftime("%d-%m-%Y %H:%M:%S"),
            "msg":    msg,
            "pred":   pred,
            "conf":   conf,
            "words":  found,
            "reason": reason,
            "source": os.path.basename(filepath),
        })

    save_to_excel(records)

    print("\n  ─── BATCH SUMMARY ───────────────────────────")
    for cat, cnt in sorted(counts.items(), key=lambda x: x[1], reverse=True):
        if cnt > 0:
            ico = CATEGORIES[cat]["icon"]
            bar = "█" * cnt
            print(f"  {ico} {cat:<12} {bar} ({cnt})")
    print(f"\n  ✅ Done! Report saved → {EXCEL_FILE}\n")

# ─────────────────────────────────────────────────────────────
#  MAIN MENU
# ─────────────────────────────────────────────────────────────
def print_header():
    print("\n" + "═" * 58)
    print("   🧠 ADVANCED MESSAGE CLASSIFIER  v2.0")
    print("   7 Categories · Explainable AI · Batch Mode")
    print("═" * 58)
    print("  Commands:")
    print("  • Type any message   → classify it")
    print("  • file: messages.txt → batch classify a .txt file")
    print("  • history            → show last 5 results")
    print("  • help               → show category guide")
    print("  • quit               → exit")
    print("─" * 58 + "\n")


def print_help():
    print("\n  ── CATEGORIES ─────────────────────────────────")
    for cat, info in CATEGORIES.items():
        print(f"  {info['icon']}  {cat.upper():<14} {REASONS[cat][:45]}…")
    print()


def show_history():
    if not os.path.exists(EXCEL_FILE):
        print("  No history yet.\n")
        return
    df = pd.read_excel(EXCEL_FILE)
    print(f"\n  📊 Last {min(5, len(df))} classifications:\n")
    for _, row in df.tail(5).iterrows():
        cat  = str(row["Category"]).lower()
        ico  = CATEGORIES.get(cat, {}).get("icon", "•")
        short = str(row["Message"])[:45] + ("…" if len(str(row["Message"])) > 45 else "")
        print(f"  {ico} [{row['Category']:<12}] {row['Confidence %']}%  {short}")
    print()


def run():
    print_header()
    print("  Training model...", end=" ", flush=True)
    model = train_model()
    print("✅ Ready!\n")

    while True:
        try:
            user_input = input("  📩 > ").strip()
        except (KeyboardInterrupt, EOFError):
            break

        if not user_input:
            continue

        cmd = user_input.lower()

        if cmd == "quit":
            break
        elif cmd == "history":
            show_history()
            continue
        elif cmd == "help":
            print_help()
            continue
        elif cmd.startswith("file:"):
            filepath = user_input[5:].strip()
            batch_classify(model, filepath)
            continue

        # Single message classification
        pred, scores  = classify(model, user_input)
        found, reason = explain(user_input, pred)
        ts            = datetime.now().strftime("%d-%m-%Y %H:%M:%S")

        display_result(user_input, pred, scores, found, reason)

        save_to_excel([{
            "ts":     ts,
            "msg":    user_input,
            "pred":   pred,
            "conf":   scores[pred],
            "words":  found,
            "reason": reason,
            "source": "manual",
        }])

    print("\n  👋 Goodbye! All results saved in", EXCEL_FILE)
    input("  Press Enter to close...")


if __name__ == "__main__":
    # Allow drag-and-drop: py spam_classifier_pro.py messages.txt
    if len(sys.argv) > 1:
        print_header()
        print("  Training model...", end=" ", flush=True)
        model = train_model()
        print("✅ Ready!\n")
        batch_classify(model, sys.argv[1])
        input("  Press Enter to close...")
    else:
        run()
