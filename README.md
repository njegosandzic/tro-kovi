# tro-kovi
import pandas as pd

columns = [
    "Opis troška / prihoda",
    "Dobavljač",
    "Agent u Kini",
    "Transport",
    "Carina / Uvoz",
    "Klijent",
    "Marža €",
    "Napomena"
]

data = [
    ["Lokalni troškovi Kina (origin charges)", "X", "✔️", "", "", "✔️", 150, "Tvoja marža na lokalnim troškovima"],
    ["Morski flet (Sea Freight)", "", "✔️", "✔️", "", "✔️", 200, "Zarada na razlici između agentove i tvoje cene"],
    ["Trucking / Pick up (EXW)", "✔️", "✔️", "✔️", "", "✔️", 100, "Samo kod EXW — organizuješ transport od fabrike"],
    ["ADR handling fee", "", "✔️", "✔️", "", "✔️", 120, "Ako je roba ADR — dodatna naknada"],
    ["Osiguranje robe", "", "", "✔️", "", "✔️", 50, "Provizija od osiguranja"],
    ["Demuraža / detention", "", "", "", "", "✔️", 80, "Ako kasne s preuzimanjem — naplata klijentu"],
    ["Skladištenje / terminal handling", "", "✔️", "", "", "✔️", 70, "Dnevna naplata skladišta"],
    ["Amendment / documentation fee", "", "✔️", "✔️", "", "✔️", 40, "Ako se menjaju instrukcije ili dokumentacija"],
    ["Kursna razlika (USD/EUR)", "", "", "✔️", "", "✔️", 30, "Dodatna zarada kroz konverziju valute"],
]

df = pd.DataFrame(data, columns=columns)

fob_template = {
    "Incoterm": "FOB",
    "Uključeno": [
        "Lokalni troškovi Kina",
        "Morski flet",
        "Osiguranje robe (opciono)",
        "Amendment / dokumentacija",
    ],
    "Nije uključeno": [
        "Trucking od fabrike (nije potreban kod FOB)",
        "Carina i uvoz",
        "Demuraža",
        "Skladištenje",
    ],
    "Napomena": "FOB — Dobavljač dostavlja robu do luke ukrcaja. Ti preuzimaš troškove od luke na dalje."
}

exw_template = {
    "Incoterm": "EXW",
    "Uključeno": [
        "Lokalni troškovi Kina",
        "Pick up iz fabrike",
        "Morski flet",
        "Osiguranje robe (opciono)",
        "Amendment / dokumentacija",
    ],
    "Nije uključeno": [
        "Carina i uvoz",
        "Demuraža",
        "Skladištenje",
    ],
    "Napomena": "EXW — Ti preuzimaš robu direktno iz fabrike. Imaš kontrolu nad troškovima od početka."
}

with pd.ExcelWriter("Kalkulator_Logistika_Ostara.xlsx") as writer:
    df.to_excel(writer, sheet_name="Kalkulator", index=False)
    pd.DataFrame([fob_template]).to_excel(writer, sheet_name="FOB Šablon", index=False)
    pd.DataFrame([exw_template]).to_excel(writer, sheet_name="EXW Šablon", index=False)

print("✅ Kalkulator i šabloni su uspešno kreirani: Kalkulator_Logistika_Ostara.xlsx")
