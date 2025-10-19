import pandas as pd
import datetime
import os
from telegram import Update
from telegram.ext import Application, CommandHandler, MessageHandler, filters, ContextTypes

# ------------------- KONFIGURATION -------------------
BOT_TOKEN = "8349648280:AAGqm1tsXZmGKw2m24Id0P4VTL1ihw0UYnk"
EXCEL_FILE = r"D:\Simon\zeiterfasserautomation\zeiterfassung.xlsx"

# ------------------- Excel vorbereiten -------------------
def init_excel():
    if not os.path.exists(EXCEL_FILE):
        df = pd.DataFrame(columns=[
            "Datum", "Typ", "Beginn", "Ende", "Stunden",
            "Gesamtumsatz", "Gehalt", "Bar", "Karte",
            "Ausgaben", "Kassenstand"
        ])
        df.to_excel(EXCEL_FILE, index=False)
        print("Excel-Datei erstellt")
    else:
        df = pd.read_excel(EXCEL_FILE)
        for col in ["Typ", "Bar", "Karte", "Ausgaben", "Kassenstand"]:
            if col not in df.columns:
                df[col] = ""
        df.to_excel(EXCEL_FILE, index=False)

# ------------------- Berechnungen -------------------
def berechne_stunden(beginn_str, ende_str):
    beginn = datetime.datetime.strptime(beginn_str, "%H:%M")
    ende = datetime.datetime.strptime(ende_str, "%H:%M")
    if ende < beginn:  # Nachtübertritt
        ende += datetime.timedelta(days=1)
    stunden = (ende - beginn).total_seconds() / 3600
    return round(stunden, 2)

def berechne_gehalt(stunden, umsatz=None, typ="Tag", stundenlohn=13, anteil=0.41):
    """
    - Tagesschicht: Gehalt = Stunden * 13€
    - Nachtschicht: max(13€/h * Stunden, 41% vom Umsatz)
    """
    if typ.lower() == "nachtschicht" and umsatz is not None:
        umsatzanteil = umsatz * anteil
        mindestgehalt = stunden * stundenlohn
        return round(max(mindestgehalt, umsatzanteil), 2)
    else:
        return round(stunden * stundenlohn, 2)

def berechne_kassenstand(vorheriger_kassenstand, bar, gehalt, ausgaben):
    return round(vorheriger_kassenstand + bar - gehalt - ausgaben, 2)

# ------------------- Einnahmen / Ausgaben -------------------
def verarbeite_einnahme(text):
    bar = 0.0
    karte = 0.0
    text = text.lower().replace(",", ".").replace(" ", "")
    worte = text.split()

    for wort in worte:
        if "k" in wort or "karte" in wort:
            try:
                zahl = float(wort.replace("karte", "").replace("k", "").strip())
                karte += zahl
            except ValueError:
                continue
        else:
            try:
                bar += float(wort)
            except ValueError:
                continue
    return round(bar, 2), round(karte, 2)

def verarbeite_ausgabe(text):
    betrag = 0
    t = text.lower().replace(",", ".").split()
    for wort in t:
        try:
            betrag += float(wort)
        except ValueError:
            continue
    return round(betrag, 2)

# ------------------- Telegram Handler -------------------
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "👋 Hallo! Ich bin dein Arbeitszeit- und Nachtschicht-Bot.\n\n"
        "Befehle:\n"
        "🌞 Tagesschicht:\n"
        "   • 'beginn' – Schicht starten\n"
        "   • 'ende' – Schicht beenden\n"
        "\n🌙 Nachtschicht:\n"
        "   • 'nachtschicht beginn' – Nachtschicht starten\n"
        "   • 'nachtschicht ende' – Nachtschicht beenden\n"
        "\nEinnahmen: '20', '30k', '15 karte'\n"
        "Ausgaben: 'ausgabe 50 tanken' oder 'a 20'"
    )

async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.lower().strip()
    df = pd.read_excel(EXCEL_FILE)
    datum = datetime.datetime.now().strftime("%d.%m.%Y")
    uhrzeit = datetime.datetime.now().strftime("%H:%M")

    # ------------------- Typ erkennen -------------------
    typ = "Nachtschicht" if "nachtschicht" in text else "Tag"

    # ------------------- Schichtbeginn -------------------
    if "beginn" in text or "start" in text or "ein" in text:
        neue_zeile = {
            "Datum": datum,
            "Typ": typ,
            "Beginn": uhrzeit,
            "Ende": "",
            "Stunden": 0,
            "Gesamtumsatz": 0,
            "Gehalt": 0,
            "Bar": 0,
            "Karte": 0,
            "Ausgaben": 0,
            "Kassenstand": 0
        }
        df = pd.concat([df, pd.DataFrame([neue_zeile])], ignore_index=True)
        df.to_excel(EXCEL_FILE, index=False)
        await update.message.reply_text(f"✅ {typ} gestartet um {uhrzeit}")
        return

    # ------------------- Schichtende -------------------
    elif "ende" in text or "schluss" in text or "end" in text:
        for i in range(len(df) - 1, -1, -1):
            if df.at[i, "Typ"].lower() == typ.lower() and (pd.isna(df.at[i, "Ende"]) or df.at[i, "Ende"] == ""):
                df.at[i, "Ende"] = uhrzeit

                stunden = berechne_stunden(df.at[i, "Beginn"], uhrzeit)
                umsatz = df.at[i, "Bar"] + df.at[i, "Karte"]
                gehalt = berechne_gehalt(stunden, umsatz, typ)

                if i > 0:
                    vorheriger_kassenstand = df.at[i - 1, "Kassenstand"]
                else:
                    vorheriger_kassenstand = 0

                kassenstand = berechne_kassenstand(
                    vorheriger_kassenstand,
                    df.at[i, "Bar"],
                    gehalt,
                    df.at[i, "Ausgaben"]
                )

                df.at[i, "Stunden"] = stunden
                df.at[i, "Gesamtumsatz"] = umsatz
                df.at[i, "Gehalt"] = gehalt
                df.at[i, "Kassenstand"] = kassenstand
                df.to_excel(EXCEL_FILE, index=False)

                await update.message.reply_text(
                    f"✅ {typ} beendet um {uhrzeit}\n"
                    f"⏱️ Stunden: {stunden:.2f}\n"
                    f"💰 Umsatz: {umsatz:.2f}€\n"
                    f"💵 Gehalt: {gehalt:.2f}€\n"
                    f"📊 Kassenstand: {kassenstand:.2f}€"
                )
                return

        await update.message.reply_text(f"❌ Keine offene {typ}-Schicht gefunden.")
        return

    # ------------------- Ausgaben -------------------
    elif text.startswith("ausgabe") or text.startswith("a "):
        for i in range(len(df) - 1, -1, -1):
            if pd.isna(df.at[i, "Ende"]) or df.at[i, "Ende"] == "":
                betrag = verarbeite_ausgabe(text)
                df.at[i, "Ausgaben"] += betrag
                df.to_excel(EXCEL_FILE, index=False)
                await update.message.reply_text(f"💸 Ausgabe hinzugefügt: {betrag}€")
                return
        await update.message.reply_text("❌ Keine aktive Schicht gefunden.")
        return

    # ------------------- Einnahmen -------------------
    else:
        for i in range(len(df) - 1, -1, -1):
            if pd.isna(df.at[i, "Ende"]) or df.at[i, "Ende"] == "":
                bar, karte = verarbeite_einnahme(text)
                if bar == 0 and karte == 0:
                    break
                df.at[i, "Bar"] += bar
                df.at[i, "Karte"] += karte
                df.to_excel(EXCEL_FILE, index=False)
                await update.message.reply_text(f"💵 Einnahme hinzugefügt: Bar {bar}€, Karte {karte}€")
                return

    # ------------------- Ungültiger Befehl -------------------
    await update.message.reply_text(
        "❌ Ungültiger Befehl.\n"
        "Verwende:\n"
        "• 'beginn' / 'ende'\n"
        "• 'nachtschicht beginn' / 'nachtschicht ende'\n"
        "• Einnahmen: '20', '30k', '25 karte'\n"
        "• Ausgaben: 'ausgabe 50 tanken' oder 'a 50'"
    )

# ------------------- Main -------------------
def main():
    init_excel()
    application = Application.builder().token(BOT_TOKEN).build()
    application.add_handler(CommandHandler("start", start))
    application.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))
    print("Bot gestartet...")
    application.run_polling()

if __name__ == "__main__":
    main()
