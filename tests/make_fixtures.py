"""Génère les fichiers d'exemple utilisés par les tests."""
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook

FIXTURES = Path(__file__).resolve().parent / "fixtures"


def build():
    FIXTURES.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Ventes"
    ws.append(["Date", "Client", "Région", "Montant (FCFA)", "Statut"])
    for i in range(30):
        ws.append([
            datetime(2026, 1, 1 + i % 28),
            f"Client {i}",
            ["Abidjan", "Bouaké", "Daloa"][i % 3],
            (i + 1) * 10000,
            ["Payée", "En attente", "En retard"][i % 3],
        ])
    contacts = wb.create_sheet("Contacts")
    contacts.append(["Nom", "Email", "Téléphone"])
    contacts.append(["A", "a@x.ci", "0102030405"])
    contacts.append(["B", "b@x.ci", "0506070809"])
    wb.save(FIXTURES / "ventes.xlsx")

    wb = Workbook()
    wb.active
    wb.save(FIXTURES / "empty.xlsx")

    wb = Workbook()
    ws = wb.active
    ws.title = "Saisie"
    ws.append(["Nom", "Description", "Date", "Montant"])
    ws.append(["Test", "desc", datetime(2026, 2, 2), 5000])
    wb.save(FIXTURES / "form.xlsx")

    wb = Workbook()
    ws = wb.active
    ws.title = "Decale"
    ws.append([None, None, None])
    ws.append([None, "Produit", "Qté", None])
    ws.append([None, "A", 3, None])
    ws.append([None, "B", 5, None])
    wb.save(FIXTURES / "offset.xlsx")

    (FIXTURES / "semicolon.csv").write_text(
        "Date;Client;Montant\n01/02/2026;A;1 200,50\n02/02/2026;B;3 000,00\n03/02/2026;C;450\n",
        encoding="utf-8-sig",
    )
    (FIXTURES / "comma.csv").write_text(
        'name,amount,note\n"Smith, John",10,"hello"\nJane,20,"x"\n', encoding="utf-8"
    )
    (FIXTURES / "factures.csv").write_text(
        "Rapport des factures - Octobre 2026\n\n"
        "N° Facture;Date;Client;Téléphone;Ville;Montant HT (FCFA);TVA;Statut\n"
        "FAC-1001;01/10/2026;Awa Distribution;0102030405;Abidjan;1 250 000;0,18;Payée\n"
        "FAC-1002;03/10/2026;Ivoire Services;0708091011;Yamoussoukro;485 000;0,18;En attente\n"
        "FAC-1003;05/10/2026;Cabinet Horizon;0506070809;Abidjan;910 000;0,18;Payée\n"
        "FAC-1004;07/10/2026;École Les Pionniers;0101010101;Bouaké;325 000;0,18;Payée\n"
        "FAC-1005;09/10/2026;Sotra Conseil;0202020202;Abidjan;675 000;0,18;En attente\n"
        "FAC-1006;11/10/2026;Coopérative du Centre;0303030303;Daloa;1 480 000;0,18;Payée\n",
        encoding="utf-8-sig",
    )
    print("Fichiers d'exemple créés dans", FIXTURES)


if __name__ == "__main__":
    build()
