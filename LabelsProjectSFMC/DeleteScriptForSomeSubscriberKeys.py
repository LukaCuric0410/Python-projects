"""
Generira SSJS kod (DataExtension.Remove poziv po redu) za svaki subscriberKey iz CSV-a.

Ulaz:  CSV fajl s kolumnom 'subscriberkey' (case-insensitive match - radi i ako je
       SubscriberKey, subscriberKey, subscriberkey itd.)
Izlaz: .html fajl spreman za copy-paste u SFMC Script Activity (Automation Studio ili
       Email Studio Content Builder Code Resource)
"""

import csv
import sys
import os

# ==== PODESI OVO ====
# Putanje su relativne prema lokaciji OVE skripte, ne prema tome odakle je pokrećeš (cwd).
# To rješava "Read-only file system" grešku ako skriptu pokreneš iz npr. "/" ili nekog
# direktorija u kojem nemaš pravo pisanja.
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

CSV_PATH = os.path.join(SCRIPT_DIR, "9-22-2026-QueryStudioResults-at-2026-09-22T0956310000.csv")
OUTPUT_PATH = os.path.join(SCRIPT_DIR, "silos_delete_script.html")
TARGET_DE_NAME = "SILOS_SGV_NO_LOYALTY_DIR_MKTG"
COLUMN_NAME = "subscriberkey"   # case-insensitive pretraga u headeru
# =====================


def find_column_index(header, target_col):
    """Pronađi index kolumne bez obzira na velika/mala slova i whitespace."""
    normalized_target = target_col.strip().lower()
    for i, col in enumerate(header):
        if col.strip().lower() == normalized_target:
            return i
    return None


def read_subscriber_keys(csv_path, column_name):
    keys = []
    with open(csv_path, newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        header = next(reader)
        col_idx = find_column_index(header, column_name)

        if col_idx is None:
            print(f"GREŠKA: kolumna '{column_name}' nije pronađena u headeru.")
            print(f"Dostupne kolumne: {header}")
            sys.exit(1)

        for row_num, row in enumerate(reader, start=2):
            if col_idx >= len(row):
                continue
            value = row[col_idx].strip()
            if value:
                keys.append(value)

    return keys


def generate_ssjs(keys, de_name):
    """
    Generira SSJS kod - jedna ZASEBNA linija po subscriberKey-u, tocno po obrascu:

    Platform.Function.DeleteData('DE_NAME',['SubscriberKey'],['<key>']);

    Bez petlje/niza - svaki poziv je doslovno ispisan sa svojim ugradenim kljucem.
    """

    lines = []
    lines.append('<script type="javascript" runat="server">')
    lines.append('Platform.Load("core","1");')
    lines.append('')
    lines.append('/* Ukupno subscriberKey-eva za obradu: ' + str(len(keys)) + ' */')
    lines.append('')

    for k in keys:
        escaped_key = k.replace("'", "\\'")
        lines.append(
            "var rows = Platform.Function.DeleteData('" + de_name +
            "',['SubscriberKey'],['" + escaped_key + "']);"
        )

    lines.append('')
    lines.append('</script>')

    return "\n".join(lines)


def main():
    keys = read_subscriber_keys(CSV_PATH, COLUMN_NAME)
    print(f"Pronađeno {len(keys)} subscriberKey-eva u CSV-u.")

    ssjs_code = generate_ssjs(keys, TARGET_DE_NAME)

    with open(OUTPUT_PATH, "w", encoding="utf-8") as f:
        f.write(ssjs_code)

    print(f"Gotovo. SSJS kod spremljen u: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()