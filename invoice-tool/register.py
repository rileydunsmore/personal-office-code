"""Read and add to the Invoice Register workbook.

The workbook's XML is edited directly: openpyxl would drop the dropdown lists
(they are stored as an Excel extension) when it saves.
"""
import re
import zipfile
from datetime import date

from lxml import etree

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
Q = f"{{{NS}}}"
LAST_CONSULTING = 29999


class Register:
    def __init__(self, path):
        with zipfile.ZipFile(path) as z:
            self.infos = z.infolist()
            self.parts = {i.filename: z.read(i) for i in self.infos}
        self.book = etree.fromstring(self.parts["xl/workbook.xml"])
        rels = etree.fromstring(self.parts["xl/_rels/workbook.xml.rels"])
        targets = {r.get("Id"): r.get("Target").lstrip("/") for r in rels}
        self.files = {}
        for s in self.book.iter(Q + "sheet"):
            target = targets[s.get(f"{{{REL}}}id")]
            self.files[s.get("name")] = target if target.startswith("xl/") else "xl/" + target
        self.strings = []
        if "xl/sharedStrings.xml" in self.parts:
            for si in etree.fromstring(self.parts["xl/sharedStrings.xml"]).iter(Q + "si"):
                self.strings.append("".join(t.text or "" for t in si.iter(Q + "t")))
        self.invoices = etree.fromstring(self.parts[self.files["Invoice Register"]])
        self.clients = etree.fromstring(self.parts[self.files["Clients"]])
        self.settings = etree.fromstring(self.parts[self.files["Settings"]])

    # --- reading ---
    def cell(self, sheet, ref):
        return next((c for c in sheet.iter(Q + "c") if c.get("r") == ref), None)

    def text(self, c):
        if c is None:
            return ""
        if c.get("t") == "inlineStr":
            return "".join(t.text or "" for t in c.iter(Q + "t"))
        v = c.find(Q + "v")
        value = v.text or "" if v is not None else ""
        return self.strings[int(value)] if c.get("t") == "s" else value

    def column(self, sheet, letter):
        """{row number: text} for the filled cells of one column."""
        out = {}
        for c in sheet.iter(Q + "c"):
            m = re.fullmatch(letter + r"(\d+)", c.get("r"))
            if m and self.text(c):
                out[int(m[1])] = self.text(c)
        return out

    def setting(self, row):
        return self.text(self.cell(self.settings, f"B{row}"))

    @property
    def gst_rate(self):
        return float(self.setting(6) or 0)

    def next_number(self):
        first = int(float(self.setting(9)))
        used = [int(float(v)) for r, v in self.column(self.invoices, "A").items() if r > 1]
        number = max([n for n in used if first <= n <= LAST_CONSULTING] + [first - 1]) + 1
        if number > LAST_CONSULTING:
            raise ValueError("The consulting invoice numbers are used up.")
        return number

    def client_email(self, company):
        for row, name in self.column(self.clients, "A").items():
            if name == company:
                return self.text(self.cell(self.clients, f"D{row}"))
        return ""

    def has_note(self, note):
        """The number of the invoice whose note is `note`, unless it was voided."""
        for row, value in self.column(self.invoices, "T").items():
            if value == note and self.text(self.cell(self.invoices, f"L{row}")) != "Void":
                return self.text(self.cell(self.invoices, f"A{row}"))
        return None

    # --- writing ---
    def put(self, sheet, ref, value, formula=None):
        """Replace a cell's content, keeping its style (or the style of the cell above)."""
        c = self.cell(sheet, ref)
        if c is None:
            n = int(re.sub(r"\D", "", ref))
            row = next((r for r in sheet.iter(Q + "row") if r.get("r") == str(n)), None)
            if row is None:
                row = etree.SubElement(sheet.find(Q + "sheetData"), Q + "row", r=str(n))
            c = etree.Element(Q + "c", r=ref)
            row.insert(len([x for x in row if x.get("r") < ref]), c)  # columns are all one letter
            above = self.cell(sheet, re.sub(r"\d+", str(n - 1), ref))
            if above is not None and above.get("s"):
                c.set("s", above.get("s"))
        for child in list(c):
            c.remove(child)
        c.attrib.pop("t", None)
        if formula:
            etree.SubElement(c, Q + "f").text = formula
        if isinstance(value, str):
            c.set("t", "inlineStr")
            etree.SubElement(etree.SubElement(c, Q + "is"), Q + "t").text = value
        else:
            etree.SubElement(c, Q + "v").text = str(value)

    def show_value(self, ref, value):
        """Set what a formula cell shows until Excel recalculates; the formula stays."""
        c = self.cell(self.invoices, ref)
        if c is None or c.find(Q + "f") is None:
            raise ValueError(f"The register has no formula in {ref}.")
        for v in c.findall(Q + "v"):
            c.remove(v)
        c.attrib.pop("t", None)
        etree.SubElement(c, Q + "v").text = str(value)

    def add_invoice(self, number, day, client, description, total, terms_days, note):
        r = max(self.column(self.invoices, "A")) + 1
        serial = (day - date(1899, 12, 30)).days
        for col, value in {"A": number, "B": "Consulting", "C": serial, "D": client, "E": description,
                           "G": total, "L": "Draft", "S": "Yes", "T": note}.items():
            self.put(self.invoices, f"{col}{r}", value)
        for col, value in {"H": 0, "I": 0, "J": total, "K": serial + terms_days, "O": total}.items():
            self.show_value(f"{col}{r}", value)
        if terms_days != int(float(self.setting(7))):
            # The letter's terms win over the register's default due date.
            self.put(self.invoices, f"K{r}", serial + terms_days, f'IF(C{r}="","",C{r}+{terms_days})')
        return r

    def add_client(self, company, contact, email):
        names = self.column(self.clients, "A")
        if company in names.values():
            return False
        r = max(names) + 1
        for col, value in {"A": company, "B": "Consulting", "C": contact, "D": email, "F": "Yes"}.items():
            if value:
                self.put(self.clients, f"{col}{r}", value)
        return True

    def save(self, path):
        calc = self.book.find(Q + "calcPr")
        if calc is None:
            calc = etree.SubElement(self.book, Q + "calcPr")
        calc.set("fullCalcOnLoad", "1")
        parts = dict(self.parts)
        for name, tree in (("xl/workbook.xml", self.book), (self.files["Invoice Register"], self.invoices),
                           (self.files["Clients"], self.clients)):
            parts[name] = etree.tostring(tree, xml_declaration=True, encoding="UTF-8", standalone=True)
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for info in self.infos:
                z.writestr(info.filename, parts[info.filename])
