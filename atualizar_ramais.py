from bs4 import BeautifulSoup
from openpyxl import load_workbook
from pathlib import Path
import re

# ==================================================
# CONFIGURAÇÕES (arquivos de entrada/saída)
# ==================================================
BASE_DIR = Path(__file__).parent

EXCEL_FILE = BASE_DIR / "data" / "extensions.xlsx"
HTML_INPUT = BASE_DIR / "data" / "extensions_list.html"
HTML_OUTPUT = BASE_DIR / "output" / "extensions_list_updated.html"

# ==================================================
# FUNÇÃO: NORMALIZAR EXTENSÃO
# ==================================================
def normalize_extension(value):
    if value is None:
        return ""
    return re.sub(r"\D", "", str(value))

# ==================================================
# LER EXCEL
# ==================================================
wb = load_workbook(EXCEL_FILE, read_only=True, data_only=True)
ws = wb.active

headers = {}
for idx, cell in enumerate(ws[1]):
    if cell.value:
        headers[str(cell.value).strip()] = idx

REQUIRED_COLUMNS = ["NAME", "DEPARTMENT", "EXTENSION", "EMAIL"]
for col in REQUIRED_COLUMNS:
    if col not in headers:
        raise RuntimeError(f"Missing required column: {col}")

data_by_extension = {}

for row in ws.iter_rows(min_row=2, values_only=True):
    extension = normalize_extension(row[headers["EXTENSION"]])
    if not extension:
        continue

    data_by_extension[extension] = {
        "NAME": str(row[headers["NAME"]] or "").strip(),
        "DEPARTMENT": str(row[headers["DEPARTMENT"]] or "").strip(),
        "EMAIL": str(row[headers["EMAIL"]] or "").strip(),
    }

wb.close()

# ==================================================
# LER HTML
# ==================================================
with open(HTML_INPUT, "r", encoding="utf-8") as f:
    soup = BeautifulSoup(f, "html.parser")

table = soup.find("table", id="myTable")
if not table:
    raise RuntimeError("Table with id='myTable' not found")

tbody = table.find("tbody")
if not tbody:
    raise RuntimeError("<tbody> not found")

updated_rows = 0
added_rows = 0
extensions_in_html = set()

# ==================================================
# ATUALIZAR EXISTENTES
# ==================================================
for tr in tbody.find_all("tr"):
    tds = tr.find_all("td")

    # Expected: Name | Department | Extension | Location | Email
    if len(tds) != 5:
        continue

    ext_html = normalize_extension(tds[2].get_text(strip=True))
    if ext_html:
        extensions_in_html.add(ext_html)

    if ext_html in data_by_extension:
        data = data_by_extension[ext_html]

        tds[0].string = data["NAME"]
        tds[1].string = data["DEPARTMENT"]
        tds[4].string = data["EMAIL"]

        updated_rows += 1

# ==================================================
# ADICIONAR NOVOS
# ==================================================
for extension, data in data_by_extension.items():
    if extension in extensions_in_html:
        continue

    new_tr = soup.new_tag("tr")

    td_name = soup.new_tag("td")
    td_name.string = data["NAME"]

    td_dep = soup.new_tag("td")
    td_dep.string = data["DEPARTMENT"]

    td_ext = soup.new_tag("td")
    td_ext.string = extension

    td_location = soup.new_tag("td")
    td_location.string = "Other"

    td_email = soup.new_tag("td")
    td_email.string = data["EMAIL"]

    new_tr.extend([td_name, td_dep, td_ext, td_location, td_email])
    tbody.append(new_tr)

    added_rows += 1

# ==================================================
# ORDENAR
# ==================================================
rows = list(tbody.find_all("tr"))

def extension_key(tr):
    tds = tr.find_all("td")
    if len(tds) < 3:
        return 0
    ext = normalize_extension(tds[2].get_text(strip=True))
    return int(ext) if ext.isdigit() else 0

rows.sort(key=extension_key)

tbody.clear()
for tr in rows:
    tbody.append(tr)

# ==================================================
# VALIDAÇÃO FINAL DO HTML
# ==================================================
html_final = str(soup)

if html_final.count("<tr") != html_final.count("</tr>"):
    raise RuntimeError("❌ HTML inválido: <tr> e </tr> não batem")

# ==================================================
# SALVAR
# ==================================================
HTML_OUTPUT.parent.mkdir(parents=True, exist_ok=True)

with open(HTML_OUTPUT, "w", encoding="utf-8") as f:
    f.write(str(soup))

print("==============================================")
print("Update completed successfully")
print(f"Updated extensions: {updated_rows}")
print(f"Added extensions: {added_rows}")
print(f"Generated file: {HTML_OUTPUT}")
print("==============================================")
