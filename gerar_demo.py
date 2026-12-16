"""Cria um lote fictício (nenhum dado de clientes)."""
import argparse
from pathlib import Path
from zipfile import ZipFile

from openpyxl import Workbook
from pypdf import PdfWriter


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("destino", type=Path, nargs="?", default=Path("demo"))
    args = parser.parse_args()
    raiz = args.destino
    raiz.mkdir(exist_ok=False)
    a, b = raiz / "Cliente Alfa", raiz / "Cliente Beta"
    a.mkdir()
    b.mkdir()
    for pasta, abas in ((a, 2), (b, 1)):
        wb = Workbook()
        wb.remove(wb.active)
        for numero in range(1, abas + 1):
            wb.create_sheet(f"Ficha {numero}")["A1"] = "Ficha fictícia de manutenção"
        wb.create_sheet("Em branco")
        wb.create_sheet("Controle interno")["A1"] = "Não imprimir"
        wb["Controle interno"].sheet_state = "hidden"
        wb.save(pasta / "Fichas.xlsx")
        writer = PdfWriter()
        writer.add_blank_page(595, 842)
        writer.write(pasta / "ART-exemplo.pdf")
    with ZipFile(b / "Anexo.docx", "x") as doc:
        doc.writestr("[Content_Types].xml", '''<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>''')
        doc.writestr("_rels/.rels", '''<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>''')
        doc.writestr("word/document.xml", '''<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>PMOC fictício: anexo de teste.</w:t></w:r></w:p><w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:r><w:t>Segunda página do anexo.</w:t></w:r></w:p></w:body></w:document>''')
    print(f"Lote fictício criado em {raiz}")


if __name__ == "__main__":
    main()
