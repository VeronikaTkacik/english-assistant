import json
import sys
import tomllib
import urllib.error
import urllib.request
try:
    import truststore
    truststore.inject_into_ssl()
except ImportError:
    pass

MESSAGE = (
    "Привіт! 👋\n"
    "Це ваш помічник для підготовки занять: лекції, вправи, статті, переклад і презентації.\n\n"
    "Натисніть кнопку нижче, щоб відкрити.\n"
    "Якщо побачите напис «This app has gone to sleep», натисніть «Yes, get this app back up» "
    "і зачекайте хвилину."
)
BUTTON_TEXT = "Відкрити помічника"


def load_secrets():
    try:
        with open(".streamlit/secrets.toml", "rb") as f:
            return tomllib.load(f)
    except Exception as e:
        sys.exit(f"Не вдалося прочитати .streamlit/secrets.toml: {e}\n"
                 "Запускайте скрипт із папки english-assistant.")


def need(secrets, key):
    value = secrets.get(key)
    if not value or not isinstance(value, str):
        sys.exit(f"У secrets.toml немає рядка {key}. Додайте його угорі файлу, перед розділом [firebase].")
    return value


def api(token, method, payload=None):
    req = urllib.request.Request(
        f"https://api.telegram.org/bot{token}/{method}",
        data=json.dumps(payload or {}).encode("utf-8"),
        headers={"Content-Type": "application/json"},
    )
    try:
        with urllib.request.urlopen(req, timeout=20) as r:
            return json.load(r)
    except urllib.error.HTTPError as e:
        body = e.read().decode("utf-8", errors="ignore")
        sys.exit(f"Telegram повернув помилку {e.code}: {body[:300]}")
    except Exception as e:
        sys.exit(f"Немає зв'язку з Telegram: {e}")


def cmd_find(token):
    res = api(token, "getUpdates")
    seen = {}
    for u in res.get("result", []):
        chat = (u.get("message") or {}).get("chat")
        if chat:
            seen[chat["id"]] = chat
    if not seen:
        print("Поки що ніхто не писав боту. Попросіть викладачку відкрити бота і натиснути Start, "
              "потім запустіть команду ще раз.")
        return
    print("Знайдені чати (скопіюйте потрібний id у TELEGRAM_CHAT_ID):")
    for cid, chat in seen.items():
        name = " ".join(filter(None, [chat.get("first_name"), chat.get("last_name")])) or chat.get("title", "")
        user = f"@{chat['username']}" if chat.get("username") else ""
        print(f"  {cid}   {name} {user}")


def cmd_send(token, secrets):
    chat_id = need(secrets, "TELEGRAM_CHAT_ID")
    url = need(secrets, "APP_URL")
    res = api(token, "sendMessage", {
        "chat_id": chat_id,
        "text": MESSAGE,
        "reply_markup": {"inline_keyboard": [[{"text": BUTTON_TEXT, "url": url}]]},
    })
    print("✅ Повідомлення надіслано")
    try:
        api(token, "pinChatMessage", {
            "chat_id": chat_id,
            "message_id": res["result"]["message_id"],
            "disable_notification": True,
        })
        print("📌 Повідомлення закріплено в чаті")
    except SystemExit:
        print("Закріпити не вдалося, це не страшно: можна закріпити вручну.")


def cmd_menu(token, secrets):
    url = need(secrets, "APP_URL")
    api(token, "setChatMenuButton", {
        "menu_button": {"type": "web_app", "text": BUTTON_TEXT, "web_app": {"url": url}},
    })
    print("✅ У чаті з ботом з'явилась постійна кнопка меню")


def main():
    if len(sys.argv) != 2 or sys.argv[1] not in ("find", "send", "menu"):
        sys.exit("Використання: python send_link.py find | send | menu")
    secrets = load_secrets()
    token = need(secrets, "TELEGRAM_BOT_TOKEN")
    {"find": lambda: cmd_find(token),
     "send": lambda: cmd_send(token, secrets),
     "menu": lambda: cmd_menu(token, secrets)}[sys.argv[1]]()


if __name__ == "__main__":
    main()