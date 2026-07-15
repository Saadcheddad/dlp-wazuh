#!/usr/bin/env python3
"""
generate_data.py
----------------------
Génère des données fictives pour tester le module DLP .

Produit :
  - un CSV de faux numéros de CIN marocains
  - un CSV de faux IBAN/RIB marocains
  - des documents Word (.docx) "confidentiels" avec mots-clés réalistes
  - un classeur Excel (.xlsx) "portefeuille clients"
  - un document PDF "résultats financiers"


"""

import argparse
import csv
import os
import random
import string

from faker import Faker

fake = Faker("fr_FR")
Faker.seed(42)
random.seed(42)

# ---------------------------------------------------------------------------
# Générateurs de données sensibles fictives
# ---------------------------------------------------------------------------

def generate_fake_cin():
    """Génère un faux numéro de CIN marocain (format réaliste, valeur inventée)."""
    letter_prefix = random.choice(["A", "AB", "BE", "BK", "EE", "F", "J", "K"])
    digits = "".join(random.choices(string.digits, k=6))
    return f"{letter_prefix}{digits}"


def generate_fake_iban_ma():
    """Génère un faux IBAN marocain (format valide MA + 24 chiffres, compte inventé)."""
    check_digits = "".join(random.choices(string.digits, k=2))
    bank_code = "".join(random.choices(string.digits, k=3))
    city_code = "".join(random.choices(string.digits, k=3))
    account_number = "".join(random.choices(string.digits, k=16))
    return f"MA{check_digits}{bank_code}{city_code}{account_number}"


def generate_fake_card_number():
    """Génère un faux numéro de carte bancaire (16 chiffres, format Luhn valide)."""
    digits = [random.randint(0, 9) for _ in range(15)]

    def luhn_checksum(card_digits):
        total = 0
        for i, d in enumerate(reversed(card_digits)):
            if i % 2 == 0:
                d *= 2
                if d > 9:
                    d -= 9
            total += d
        return total % 10

    checksum = luhn_checksum(digits)
    check_digit = (10 - checksum) % 10
    digits.append(check_digit)
    return "".join(map(str, digits))


SENSITIVE_KEYWORDS = [
    "CONFIDENTIEL", "OPA en préparation", "résultats Q3 non publiés",
    "portefeuille client VIP", "secret des affaires", "usage interne uniquement",
    "avant publication officielle", "données personnelles clients",
]


# ---------------------------------------------------------------------------
# Génération des fichiers CSV (CIN et IBAN)
# ---------------------------------------------------------------------------

def write_cin_csv(path, count):
    filepath = os.path.join(path, "faux_cin.csv")
    with open(filepath, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["nom", "prenom", "cin"])
        for _ in range(count):
            writer.writerow([fake.last_name(), fake.first_name(), generate_fake_cin()])
    print(f"[OK] {filepath}")


def write_iban_csv(path, count):
    filepath = os.path.join(path, "faux_iban.csv")
    with open(filepath, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["titulaire", "iban", "carte_bancaire"])
        for _ in range(count):
            writer.writerow([fake.name(), generate_fake_iban_ma(), generate_fake_card_number()])
    print(f"[OK] {filepath}")


# ---------------------------------------------------------------------------
# Génération de documents Word "confidentiels"
# ---------------------------------------------------------------------------

def write_confidential_docx(path, count):
    from docx import Document

    for i in range(count):
        doc = Document()
        doc.add_heading(f"Document {random.choice(SENSITIVE_KEYWORDS)}", level=1)
        doc.add_paragraph(
            f"Ce document contient des informations {random.choice(SENSITIVE_KEYWORDS).lower()}. "
            f"{fake.paragraph(nb_sentences=5)}"
        )
        doc.add_paragraph(f"Client concerné : {fake.name()}")
        doc.add_paragraph(f"CIN : {generate_fake_cin()}")
        doc.add_paragraph(f"IBAN : {generate_fake_iban_ma()}")
        doc.add_paragraph(fake.paragraph(nb_sentences=8))

        filepath = os.path.join(path, f"document_confidentiel_{i+1}.docx")
        doc.save(filepath)
        print(f"[OK] {filepath}")


# ---------------------------------------------------------------------------
# Génération d'un classeur Excel "portefeuille clients"
# ---------------------------------------------------------------------------

def write_client_portfolio_xlsx(path, count):
    from openpyxl import Workbook
    from openpyxl.styles import Font

    wb = Workbook()
    ws = wb.active
    ws.title = "Portefeuille clients"

    headers = ["Nom", "Prénom", "CIN", "IBAN", "Carte bancaire", "Solde (MAD)"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    for _ in range(count):
        ws.append([
            fake.last_name(),
            fake.first_name(),
            generate_fake_cin(),
            generate_fake_iban_ma(),
            generate_fake_card_number(),
            round(random.uniform(1000, 500000), 2),
        ])

    filepath = os.path.join(path, "portefeuille_clients_CONFIDENTIEL.xlsx")
    wb.save(filepath)
    print(f"[OK] {filepath}")


# ---------------------------------------------------------------------------
# Génération d'un PDF "résultats financiers"
# ---------------------------------------------------------------------------

def write_financial_results_pdf(path):
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    filepath = os.path.join(path, "resultats_financiers_Q3_NON_PUBLIE.pdf")
    c = canvas.Canvas(filepath, pagesize=A4)
    width, height = A4

    c.setFont("Helvetica-Bold", 16)
    c.drawString(50, height - 60, "CONFIDENTIEL - Résultats financiers Q3")
    c.setFont("Helvetica", 11)

    lines = [
        "Document interne - avant publication officielle.",
        f"Chiffre d'affaires trimestriel : {random.randint(50, 900)} millions MAD (fictif)",
        f"Résultat net : {random.randint(5, 90)} millions MAD (fictif)",
        "Une opération d'OPA est actuellement à l'étude (information non publique).",
        "",
        fake.paragraph(nb_sentences=6),
    ]

    y = height - 100
    for line in lines:
        c.drawString(50, y, line[:100])
        y -= 20

    c.save()
    print(f"[OK] {filepath}")


# ---------------------------------------------------------------------------
# Point d'entrée
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="Génère des données fictives pour tester le module DLP.")
    parser.add_argument("--output", default="./data-fictives", help="Dossier de sortie")
    parser.add_argument("--count", type=int, default=10, help="Nombre d'entrées/documents à générer")
    args = parser.parse_args()

    os.makedirs(args.output, exist_ok=True)

    print(f"Génération des données fictives dans : {args.output}\n")

    write_cin_csv(args.output, args.count)
    write_iban_csv(args.output, args.count)
    write_confidential_docx(args.output, min(args.count, 5))
    write_client_portfolio_xlsx(args.output, args.count)
    write_financial_results_pdf(args.output)

    print("\nTerminé. Rappel : toutes ces données sont fictives, à usage de test uniquement.")


if __name__ == "__main__":
    main()