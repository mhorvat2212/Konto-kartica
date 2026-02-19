import pdfplumber
import pandas as pd
import re

pdf_path = "input.pdf"

zapisi = []

# Row starts with BD, UR, PS
row_start_pattern = re.compile(r"^(PS|UR|BD)\s+")

# Money pattern: comma-separated numbers
money_pattern = re.compile(r"^\d[\d\.]*,\d{2}$")

with pdfplumber.open(pdf_path) as pdf:
    for page in pdf.pages:
        text = page.extract_text()
        print(text)
        if not text:
            continue

        lines = text.split("\n")

        for line in lines:
            line = line.strip()
            if not line:
                continue

            row_match = row_start_pattern.match(line)

            if row_match:
                parts = line.split()
                tem = parts[0]
                dat_tem = parts[1] if len(parts) > 1 else ""
                dat_knj = parts[2] if len(parts) > 2 else ""

                duguje = ""
                potrazuje = ""
                saldo = ""
                opis_knjiz = ""

                row_text = line

                # Find all monetary values in row
                money_parts = [p for p in parts if money_pattern.match(p)]

                # Detect saldo only if MORE THAN ONE money value exists
                if len(money_parts) > 1:
                    saldo = money_parts[-1]
                    middle_parts = parts[3:-1]
                else:
                    # only one money value -> NOT saldo
                    middle_parts = parts[3:]

                for part in middle_parts:
                    if money_pattern.match(part):

                        # BD → DUGUJE
                        if tem == "BD":
                            duguje = part

                        # UR → POTRAŽUJE
                        elif tem == "UR":
                            potrazuje = part

                        # PS special logic
                        elif tem == "PS":
                            if "Izvadak" in row_text:
                                duguje = part
                            elif "UR" in row_text:
                                potrazuje = part
                            else:
                                duguje = part  # default

                    else:
                        if opis_knjiz:
                            opis_knjiz += " " + part
                        else:
                            opis_knjiz = part

                zapisi.append({
                    "TEM": tem,
                    "DAT.TEM.": dat_tem,
                    "DAT.KNJIŽ.": dat_knj,
                    "OPIS KNJIŽENJA": opis_knjiz,
                    "DUGUJE": duguje,
                    "POTRAŽUJE": potrazuje,
                    "SALDO": saldo
                })

df = pd.DataFrame(zapisi)
df.to_excel("output.xlsx", index=False)

print("Excel uspješno kreiran.")
