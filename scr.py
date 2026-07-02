import os
import sys
import traceback
import pandas as pd

def find_trzba_folder():
    """Return path to Trzba folder. Check: exe dir, _MEIPASS (bundled), script dir, cwd."""
    candidates = []
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(sys.executable)
        meipass = getattr(sys, "_MEIPASS", None)
        if exe_dir:
            candidates.append(os.path.join(exe_dir, "Trzba"))
        if meipass:
            candidates.append(os.path.join(meipass, "Trzba"))
    else:
        this_dir = os.path.dirname(os.path.abspath(__file__))
        candidates.append(os.path.join(this_dir, "Trzba"))
    candidates.append(os.path.join(os.getcwd(), "Trzba"))

    for c in candidates:
        if os.path.isdir(c):
            return c
    return candidates[0]

# OPRAVA: Správné indexy pro hodinové součty (každý 5. řádek od indexu 17 až do 107)
rows = list(range(17, 108, 5)) 

# VYLEPŠENÍ: Přehledné názvy hodin pro výsledný Excel
hour_labels = [
    "07:00 - 08:00", "08:00 - 09:00", "09:00 - 10:00", "10:00 - 11:00",
    "11:00 - 12:00", "12:00 - 13:00", "13:00 - 14:00", "14:00 - 15:00",
    "15:00 - 16:00", "16:00 - 17:00", "17:00 - 18:00", "18:00 - 19:00",
    "19:00 - 20:00", "20:00 - 21:00", "21:00 - 22:00", "22:00 - 23:00",
    "23:00 - 00:00", "00:00 - 01:00", "01:00 - 02:00"
]

output_data = {}
output_data_guests = {}
errors = []

trzba_folder = find_trzba_folder()
print("Hledám složku Trzba v:", trzba_folder)
if not os.path.isdir(trzba_folder):
    print("VAROVÁNÍ: Složka Trzba nebyla nalezena. Umístěte složku s názvem 'Trzba' vedle skriptu/exe souboru s daty 1.xls..31.xls")

for i in range(1, 32):
    filename = f"{i}.xls"
    fp = os.path.join(trzba_folder, filename)
    try:
        if not os.path.isfile(fp):
            # Přeskočit dny, které chybí (např. měsíce s 30 dny) místo ukončení s chybou
            continue

        ext = os.path.splitext(fp)[1].lower()
        engine = None
        if ext == ".xls":
            engine = "xlrd"
        elif ext in (".xlsx", ".xlsm"):
            engine = "openpyxl"
            
        # Přečíst Excel - hlavička chybí, pandas si soubor oindexuje od 0
        df = pd.read_excel(fp, header=None, engine=engine)

        vals = []
        vals_guests = []
        for r in rows:
            # Kontrola rozsahu (Sloupec 5: Prodeje, Sloupec 6: Hosté)
            if r < df.shape[0] and 5 < df.shape[1]:
                val = df.iat[r, 5]
                vals.append(val)
            else:
                vals.append(None)
                
            if r < df.shape[0] and 6 < df.shape[1]:
                val_g = df.iat[r, 6]
                vals_guests.append(val_g)
            else:
                vals_guests.append(None)

        output_data[f"Day {i}"] = vals
        output_data_guests[f"Day {i}"] = vals_guests
        print(f"Přečteno: {filename} OK")

    except Exception as exc:
        tb = traceback.format_exc()
        errors.append((fp, str(exc)))
        print(f"Chyba při čtení {fp}: {exc}")
        output_data[f"Day {i}"] = [None] * len(rows)
        output_data_guests[f"Day {i}"] = [None] * len(rows)

# Vytvoření tabulek s lidsky čitelnými názvy hodin místo čísel řádků
result_df = pd.DataFrame(output_data, index=hour_labels)
result_df_guests = pd.DataFrame(output_data_guests, index=hour_labels)

if getattr(sys, "frozen", False):
    out_dir = os.path.dirname(sys.executable)
else:
    out_dir = os.path.dirname(os.path.abspath(__file__))

out_pt = os.path.join(out_dir, "PT.xlsx")
out_pg = os.path.join(out_dir, "PG.xlsx")

# Uložení do .xlsx
result_df.to_excel(out_pt, index=True)
result_df_guests.to_excel(out_pg, index=True)

if errors:
    errpath = os.path.join(out_dir, "errors.log")
    with open(errpath, "w", encoding="utf-8") as f:
        for fp, msg in errors:
            f.write(f"Soubor: {fp}\nChyba: {msg}\n\n")
    print(f"Hotovo s počtem chyb: {len(errors)}. Zkontrolujte soubor {errpath}")
else:
    print(f"Hotovo bez chyb. Soubory PT.xlsx a PG.xlsx byly uloženy do: {out_dir}")
