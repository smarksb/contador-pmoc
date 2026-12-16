import hashlib
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook
from pypdf import PdfWriter

from pmoc import inventory


class InventoryTests(unittest.TestCase):
    def test_soma_por_pasta_e_preserva_originais(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            a = root / "PMOC A"
            (a / "Anexos").mkdir(parents=True)
            b = root / "PMOC B"
            b.mkdir()
            wb = Workbook()
            wb.active["A1"] = "Ficha"
            wb.create_sheet("Segunda")["B1"] = 0
            wb.create_sheet("Em branco")
            wb.create_sheet("Oculta")["A1"] = "Não imprimir"
            wb["Oculta"].sheet_state = "hidden"
            wb.save(a / "controle.xlsx")
            writer = PdfWriter()
            for _ in range(3):
                writer.add_blank_page(595, 842)
            writer.write(a / "Anexos" / "ART.pdf")
            writer.write(b / "ART.pdf")
            (a / "~$rascunho.docx").write_bytes(b"temporario")
            def snapshot():
                return {p: hashlib.sha256(p.read_bytes()).hexdigest()
                        for p in root.rglob("*") if p.is_file()}
            before = snapshot()
            data = inventory(root)
            self.assertEqual(data["total_conhecido"], 8)
            self.assertEqual(data["arquivos"], 3)
            self.assertEqual(data["pendencias"], 0)
            self.assertEqual([g["subtotal"] for g in data["pmocs"]], [5, 3])
            self.assertEqual(before, snapshot())

    @patch("pmoc.shutil.which", return_value=None)
    def test_word_pendente_sem_conversor(self, _):
        with tempfile.TemporaryDirectory() as tmp:
            a = Path(tmp) / "PMOC"
            a.mkdir()
            (a / "capa.docx").write_bytes(b"placeholder")
            report = inventory(Path(tmp))
            self.assertEqual(report["pendencias"], 1)
            self.assertIsNone(report["pmocs"][0]["itens"][0]["paginas"])

    def test_pdf_invalido_fica_pendente(self):
        with tempfile.TemporaryDirectory() as tmp:
            a = Path(tmp) / "PMOC"
            a.mkdir()
            (a / "art.pdf").write_bytes(b"nao e pdf")
            report = inventory(Path(tmp))
            self.assertEqual(report["pendencias"], 1)

