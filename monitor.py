import base64
import os
import re
import sqlite3
import tempfile
import threading
import time
import unicodedata
from contextlib import closing
from datetime import datetime
from pathlib import Path

from selenium import webdriver
from selenium.common.exceptions import (
    ElementClickInterceptedException,
    ElementNotInteractableException,
    StaleElementReferenceException,
)
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys

from command_queue import CommandQueue


READ = """
const main = document.querySelector('#main');
const messages = new Map();
const candidates = main?.querySelectorAll(
    '[data-testid="msg-container"], .message-in, .message-out, [data-pre-plain-text], [data-id], img'
) || [];
for (const node of candidates) {
    const row = node.closest('.message-in, .message-out') ||
                node.closest('[data-id]') || node.closest('[data-testid="msg-container"]');
    if (!row || row.closest('[data-testid="quoted-message"]')) continue;
    const id = (row.closest('[data-id]') || row.querySelector('[data-id]'))?.getAttribute('data-id');
    const metadataNode = row.closest('[data-pre-plain-text]') || row.querySelector('[data-pre-plain-text]');
    const metadata = metadataNode?.getAttribute('data-pre-plain-text') || '';
    const prefix = arguments[0] || '!';
    const nodes = [...row.querySelectorAll(
        '[data-testid="media-caption"], [data-testid="image-caption"], [data-testid="caption"], ' +
        '[data-testid="msg-text"], span.selectable-text, [data-lexical-text="true"], .copyable-text span[dir]'
    )];
    const texts = nodes
        .filter(el => !el.closest('[data-testid="quoted-message"], [data-testid="link-preview"], [data-testid="forwarded-indicator"]'))
        .map(el => (el.innerText || '').trim().replace(/^[\\u200b\\u200e\\u200f\\ufeff]+/, '').trim())
        .filter(Boolean);
    const text = texts.find(value => value.startsWith(prefix)) || texts[0] || '';
    const photos = new Map();
    for (const img of row.querySelectorAll('img')) {
        if (img.closest('[data-testid="quoted-message"], [data-testid="link-preview"], [data-testid="avatar"]')) continue;
        const src = img.currentSrc || img.src || '';
        const tile = img.closest('[data-testid="image-thumb"], [data-testid="media-image"]');
        const size = img.naturalWidth * img.naturalHeight;
        const isPhoto = tile || img.closest('[data-testid="media-content"]') ||
                        (img.naturalWidth >= 96 && img.naturalHeight >= 96);
        if (!isPhoto || !/^(blob:|data:image\\/|https?:)/.test(src)) continue;
        const key = tile || src;
        if (!photos.has(key) || size > photos.get(key).size) photos.set(key, {src, size});
    }
    const urls = [...new Set([...photos.values()].map(photo => photo.src))];
    const outgoing = Boolean(row.closest('.message-out') || id?.startsWith('true_'));
    // Standalone media can have no data-id; an observed URL identifies it within this session.
    const key = id || (metadata && text ? 'meta:' + metadata + text : '') ||
                (urls.length ? 'media:' + urls[0] : '');
    if (key) messages.set(key, [key, text, urls, outgoing, metadata]);
}
return [...messages.values()];
"""


ACTIVE_CHAT_LABELS = """
const main = document.querySelector('#main');
const header = main?.querySelector('header, [data-testid="conversation-header"], [role="banner"]');
if (!header) return [];
const titles = header.querySelectorAll(
  '[data-testid="conversation-info-header-chat-title"], [dir="auto"], [title]'
);
return [...titles].flatMap(el => [el.getAttribute('title'), el.innerText]).filter(Boolean);
"""


COMMON = {
    "?": "Komutları göster", "durum": "Gönderim durumunu göster",
    "start": "Gönderimi başlat (başla)", "stop": "Gönderimi durdur (dur)",
}
STAFF = {"kontrol": "Bekleyen kaydı göster", "gönder": "Bekleyen kaydı şimdi gönder", "iptal": "Bekleyen kaydı iptal et", "son": "Son işlem sonucunu göster", "gruplar": "Departmanları listele"}
ALIASES = {"başla": "start", "basla": "start", "dur": "stop", "durdur": "stop"}


def turkish_phone(value):
    cleaned = re.sub(r"[\s()+-]", "", value)
    if cleaned.startswith("0090"):
        cleaned = cleaned[2:]
    elif re.fullmatch(r"0?5[0-9]{9}", cleaned):
        cleaned = "90" + cleaned.lstrip("0")
    return cleaned if re.fullmatch(r"905[0-9]{9}", cleaned) else ""


def command_name(value, prefix):
    value = value.strip()
    if value.startswith(prefix):
        value = value[len(prefix):]
    elif value.startswith("!"):
        value = value[1:]
    return unicodedata.normalize("NFKC", value).casefold().replace("i\u0307", "i").replace("ı", "i")


def department_commands(cfg):
    prefix = cfg.get("command_prefix") or "!"
    routes = {}
    reserved = set(COMMON) | set(STAFF) | set(ALIASES)
    for rule in cfg.get("kurallar", []):
        name = re.sub(r"\s+", "-", rule.get("ad", "").strip())
        tokens = {command_name(word, prefix) for word in [name, *rule.get("keywords", [])]}
        for token in sorted(tokens):
            if token and not any(ch.isspace() for ch in token) and token not in reserved:
                routes.setdefault(token, []).append(rule)
    return routes


def command_list(cfg, private):
    commands = dict(COMMON, **STAFF)
    for token, rules in department_commands(cfg).items():
        if len(rules) == 1 and (not private or token == "deneme"):
            commands[token] = rules[0].get("ad", "") + " grubuna gönder"
    return commands


def message_timestamp(metadata):
    # WhatsApp Web's Turkish message metadata exposes time at minute resolution.
    match = re.match(
        r"^\[\s*(?:(ÖÖ|ÖS|AM|PM)\s*)?(\d{1,2}):(\d{2})"
        r"(?:\s*(ÖÖ|ÖS|AM|PM))?\s*,?\s+(\d{1,2})[./](\d{1,2})[./](\d{4}|\d{2})\s*\]",
        metadata, re.IGNORECASE,
    )
    if not match:
        return None
    before, hour, minute, after, day, month, year = match.groups()
    marker = (before or after or "").upper()
    hour = int(hour)
    if marker:
        if not 1 <= hour <= 12:
            return None
        hour = hour % 12 + (12 if marker in ("ÖS", "PM") else 0)
    try:
        year = int(year) + (2000 if len(year) == 2 else 0)
        return datetime(year, int(month), int(day), hour, int(minute)).timestamp()
    except ValueError:
        return None


class Monitor:
    def __init__(self, config, db, profile, deliver, log, status):
        self.config, self.profile, self.deliver = config, profile, deliver
        self.log, self.status = log, status
        self.queue = CommandQueue(db)
        self.db = db
        with closing(sqlite3.connect(db)) as conn:
            self.active = bool(conn.execute("SELECT active FROM mail_switch").fetchone()[0])
        self.pending, self.photos, self.seen = {}, {}, set()
        self.last = {}
        self.targets = {}
        self.last_chat_warning = None
        self.initialized = set()
        self.chat_tail = {}
        self.media_seen = set()
        self.record_messages = set()
        self.observed_photo_times = {}
        self.sender_ids = {}
        self.lock = threading.RLock()
        self.closed = threading.Event()
        self.since = self.session_since = time.time()

    def switch(self, active):
        with self.lock:
            if self.active != active:
                self.since = time.time()
                self.queue.switch(active, self.since)
                self.active = active
                self.pending.clear()
                self.photos.clear()
            self.status(active)

    def stop(self, manuel=True):
        self.closed.set()

    def run(self):
        while not self.closed.is_set():
            driver = None
            try:
                options = webdriver.ChromeOptions()
                options.add_argument("--user-data-dir=" + self.profile)
                options.add_argument("--lang=tr")
                driver = webdriver.Chrome(options=options)
                driver.get("https://web.whatsapp.com/")
                self.initialized.clear()
                self.log("WhatsApp Web açıldı. Gerekirse QR kodunu okutun.")
                while not self.closed.wait(1):
                    cfg = self.config()
                    admins = list(dict.fromkeys(filter(None, map(turkish_phone, cfg.get("admins", [])))))
                    for target in [cfg.get("wa_group_name", "")] + admins:
                        if target and self.open_chat(driver, target):
                            self.scan(driver, target, target in admins, cfg)
                    self.flush(driver)
            except Exception as error:
                self.log("WhatsApp bağlantısı yeniden kurulacak: " + type(error).__name__)
            finally:
                if driver:
                    try:
                        driver.quit()
                    except Exception:
                        pass
            self.closed.wait(10)

    def open_chat(self, driver, title):
        try:
            return self._open_chat(driver, title)
        except (ElementClickInterceptedException, ElementNotInteractableException):
            now = time.monotonic()
            if self.last_chat_warning is None or now - self.last_chat_warning >= 60:
                self.log("WhatsApp sohbeti açılamadı. Açık bir pencere varsa kapatın. Chrome açık kalacak.")
                self.last_chat_warning = now
        except StaleElementReferenceException:
            # WhatsApp refreshed the list. The next scan will locate the new row.
            pass
        return False

    def _open_chat(self, driver, title):
        def normalize(value):
            clean = unicodedata.normalize("NFC", value).translate(
                dict.fromkeys(map(ord, "\u200b\u200e\u200f\ufeff"))
            )
            return " ".join(clean.split()).casefold()

        expected = normalize(title)
        phone = turkish_phone(title)

        def same_title(value):
            return normalize(value) == expected or bool(phone and turkish_phone(value) == phone)

        def matches():
            return any(same_title(value) for value in driver.execute_script(ACTIVE_CHAT_LABELS))

        if matches():
            return True
        for element in driver.find_elements(By.CSS_SELECTOR, "#pane-side [title]"):
            if not element.is_displayed() or not same_title(element.get_attribute("title") or ""):
                continue
            row = driver.execute_script(
                "return arguments[0].closest('[role=row], [role=listitem], [data-testid=cell-frame-container]') || arguments[0]",
                element,
            )
            driver.execute_script("arguments[0].scrollIntoView({block: 'nearest'})", row)
            row.click()
            for _ in range(20):
                if matches():
                    return True
                time.sleep(.1)
            break
        return False

    def scan(self, driver, target, private, cfg):
        rows = driver.execute_script(READ, cfg.get("command_prefix") or "!")
        if not rows:
            return
        with self.lock:
            baseline = target not in self.initialized
            self.initialized.add(target)
            if baseline and not private:
                self.log(f"WhatsApp grubu doğrulandı. Yeni mesajlar izleniyor ({len(rows)} mevcut mesaj atlandı). Başlatma dakikasından sonraki mesajlar alınır.")
            recent_tails = self.chat_tail.get(target, [])
            anchor = next((index for index, row in enumerate(rows) if row[0] in recent_tails), None)
            if not recent_tails or recent_tails[-1] != rows[-1][0]:
                self.chat_tail[target] = [*recent_tails[-2:], rows[-1][0]]
            visible_ids = {row[0] for row in rows}
            self.observed_photo_times = {
                mid: stamp for mid, stamp in self.observed_photo_times.items()
                if mid in visible_ids or time.time() - stamp < 600
            }
            for index, (mid, body, urls, outgoing, metadata) in enumerate(rows):
                if baseline:
                    self.seen.add(mid)
                    self.media_seen.add(mid)
                    continue
                if mid in self.seen:
                    if mid in self.media_seen or not urls:
                        continue
                    body = ""
                timestamp = message_timestamp(metadata)
                now = time.time()
                if timestamp is None and (not body or (urls and not body.lstrip().startswith(cfg.get("command_prefix") or "!"))):
                    # A photo can finish loading a few scans after the bubble first appears.
                    if anchor is not None and index > anchor and mid not in self.observed_photo_times:
                        self.observed_photo_times[mid] = now
                    timestamp = self.observed_photo_times.get(mid)
                    if timestamp is not None:
                        body = ""
                if timestamp is None or not self.session_since <= timestamp <= now:
                    continue
                self.seen.add(mid)
                if urls:
                    self.media_seen.add(mid)
                address = re.match(r"^(true|false)_([^_]+)_[^_]+(?:_(.+))?$", mid)
                if address:
                    direction, chat_id, participant = address.groups()
                    outgoing = outgoing or direction == "true"
                else:
                    chat_id, participant = "", None
                if private:
                    phone = chat_id.partition("@")[0]
                    if outgoing or not chat_id.endswith("@c.us") or phone != turkish_phone(target):
                        continue
                    chat, sender = chat_id, phone
                else:
                    if "@" in chat_id and not chat_id.endswith("@g.us"):
                        continue
                    # open_chat already verified the configured group by its title.
                    chat = "group:" + target
                    author = metadata.partition("]")[2].strip().removesuffix(":").strip()
                    author_key = (chat, "author:" + author)
                    if participant and author and not outgoing:
                        known = self.sender_ids.setdefault(author_key, set())
                        known.add(participant)
                        if len(known) == 1:
                            if buffered := self.photos.pop(author_key, []):
                                self.photos.setdefault((chat, participant), []).extend(buffered)
                            for record in self.pending.values():
                                if record[0] == author_key:
                                    record[0] = (chat, participant)
                    known = self.sender_ids.get(author_key, set())
                    fallback = next(iter(known)) if len(known) == 1 else ("author:" + author if author and not known else mid)
                    sender = "self" if outgoing else participant or fallback
                self.targets[chat] = target
                prefix = cfg.get("command_prefix") or "!"
                key = chat, sender
                def reply(message):
                    self.reply(driver, message)
                token, _, description = " ".join(body.split()).partition(" ")
                command = token.startswith(prefix)
                token = command_name(token, prefix) if command else ""
                token = ALIASES.get(token, token)
                routes = department_commands(cfg)
                allowed = command_list(cfg, private)
                if command:
                    self.log("WhatsApp komutu algılandı: " + (token if token in allowed else "tanınmayan komut"))
                if command and token not in allowed:
                    if len(routes.get(token, [])) > 1:
                        reply("Bu komut birden fazla mail grubuna tanımlı. Ayarlar → Kurallar bölümünü kontrol edin.")
                    else:
                        reply("Komut tanınmadı. Liste için " + prefix + "? yazın.")
                    continue
                if command and token == "?":
                    reply("Komutlar • " + " | ".join(prefix + k + " — " + v for k, v in allowed.items()))
                    continue
                if command and token in ("start", "stop", "durum"):
                    if token != "durum":
                        self.switch(token == "start")
                    if token == "start":
                        reply("Çalışmaya başladım. Yeni red kayıtlarını alıyorum.")
                    elif token == "stop":
                        reply("Durdum. Mail gönderimi durduruldu.")
                    else:
                        reply("Mail gönderimi " + ("aktif." if self.active else "durduruldu."))
                    continue
                if command and token == "gruplar":
                    groups = [f"{prefix}{name} → {rules[0]['ad']}"
                              for name, rules in department_commands(cfg).items() if len(rules) == 1]
                    reply("Gruplar: " + (", ".join(groups) or "Tanımlı grup komutu yok."))
                    continue
                if command and token == "son":
                    reply(self.last.get(key, "Bu oturumda tamamlanan işleminiz yok."))
                    continue
                if command and token in ("kontrol", "gönder", "iptal"):
                    ident = next((i for i in reversed(self.pending) if self.pending[i][0] == key), None)
                    if not ident:
                        reply("Bekleyen kaydınız yok.")
                    else:
                        row = self.pending[ident]
                        if token == "kontrol":
                            reply(f"{row[2][0]} • {len(row[4])} fotoğraf • {row[3]}")
                        elif token == "gönder":
                            row[1] = 0
                        else:
                            del self.pending[ident]
                            self.queue.cancel(*ident)
                            self.last[key] = "Kayıt iptal edildi."
                            reply(self.last[key])
                    continue
                if not self.active:
                    if command:
                        reply("Gönderim durduruldu.")
                    continue
                if timestamp < self.since:
                    if command:
                        reply("Kayıt alınmadı. Başlatma dakikası geçtikten sonra komutu yeniden yazın.")
                    continue
                window = max(1, int(cfg.get("bekleme_dk", 2))) * 60
                key = chat, sender
                groups = routes.get(token, [])
                group = None
                new_record = None
                if len(groups) == 1 and (not private or token == "deneme"):
                    group = (groups[0]["ad"], groups[0]["mail_list"])
                    if token == "deneme":
                        description = description or "Pregate Mail Botu deneme gönderimi."
                if group and description.strip() and all(group[1]) and group[1]:
                    if self.queue.admit(chat, mid, timestamp):
                        self.record_messages.add(mid)
                        self.pending[(chat, mid)] = [key, now + window, group, description.strip(),
                            [p for when, p in self.photos.pop(key, []) if now - when <= window]]
                        new_record = self.pending[(chat, mid)]
                        self.log(f"{group[0]} kayda alındı. Gönderim {window // 60} dk içinde planlandı.")
                elif command:
                    reply("Kayıt açılamadı. Açıklamayı ve departman alıcılarını kontrol edin.")
                if urls:
                    if mid in self.record_messages:
                        # The caption owns its photo, even if another command followed it.
                        latest = self.pending.get((chat, mid))
                        if latest is None:
                            continue
                    else:
                        latest = next((record for record in reversed(self.pending.values())
                                       if record[0] == key and (record[1] == 0 or record[1] >= now)), None)
                    for url in urls:
                        encoded = driver.execute_async_script("""
                            const done=arguments[arguments.length-1];
                            const url=arguments[0];
                            if(url.startsWith('data:image/')) return done(url);
                            fetch(url).then(r=>{if(!r.ok) throw Error(); return r.blob();}).then(b=>{
                            const reader=new FileReader();reader.onload=()=>done(reader.result);
                            reader.onerror=()=>done(null);reader.readAsDataURL(b);}).catch(()=>done(null));
                        """, url)
                        if encoded and encoded.startswith('data:image/'):
                            if latest:
                                payload = encoded.partition(",")[2]
                                if not any(photo.partition(",")[2] == payload for photo in latest[4]):
                                    latest[4].append(encoded)
                            else:
                                buffered = self.photos.setdefault(key, [])
                                payload = encoded.partition(",")[2]
                                if not any(photo.partition(",")[2] == payload
                                           for when, photo in buffered if now - when <= window):
                                    buffered.append((now, encoded))
                            self.log("WhatsApp fotoğrafı alındı.")
                        else:
                            self.log("WhatsApp fotoğrafı indirilemedi.")
                if new_record is not None:
                    count = len(new_record[4])
                    detail = f"{count} fotoğraf eklendi." if count else f"Fotoğrafı da ekleyin. {window // 60} dk bekleniyor."
                    reply(f"{group[0]} kaydı alındı. {detail}")
                self.photos[key] = [(t,p) for t,p in self.photos.get(key,[]) if now-t<=window]

    def reply(self, driver, message):
        editors = driver.find_elements(By.CSS_SELECTOR, "#main footer [contenteditable=true], #main [contenteditable=true][role=textbox]")
        for editor in reversed(editors):
            try:
                if editor.is_displayed():
                    editor.send_keys(message, Keys.ENTER)
                    return
            except (ElementNotInteractableException, StaleElementReferenceException):
                continue
        self.log("WhatsApp yanıtı yazılamadı. Mesaj kutusu bulunamadı veya kullanılamıyor.")

    def flush(self, driver):
        with self.lock:
            for identity, row in list(self.pending.items()):
                _, deadline, (group, recipients), body, photos = row
                if time.time() < deadline:
                    continue
                del self.pending[identity]
                try:
                    with tempfile.TemporaryDirectory() as folder:
                        paths = []
                        for n, photo in enumerate(photos, 1):
                            header, data = photo.split(",", 1)
                            ext = {"image/png":"png", "image/webp":"webp"}.get(header[5:].split(";")[0], "jpg")
                            path = Path(folder) / f"Kontrol_Fotografi_{n:02}.{ext}"
                            path.write_bytes(base64.b64decode(data))
                            paths.append(str(path))
                        ok = self.queue.submit(*identity, lambda: self.deliver(recipients, group, body, paths))
                except Exception as error:
                    ok = False
                    self.log("Gönderim kontrol edilmeli: " + type(error).__name__)
                result = (f"Mail atıldı. {group} • {len(photos)} fotoğraf." if ok
                          else f"{group} • Gönderim doğrulanamadı. Outlook'u kontrol edin.")
                self.last[row[0]] = result
                self.log(result)
                if self.open_chat(driver, self.targets[identity[0]]):
                    self.reply(driver, result)

