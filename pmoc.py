"""Estimativa de páginas por PMOC; não modifica nem gera arquivos de entrada."""
import argparse
import csv
import shutil
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook
from pypdf import PdfReader


EXTENSOES = {".xlsx", ".xlsm", ".pdf", ".doc", ".docx"}


def folhas_excel(arquivo):
    livro = load_workbook(arquivo, read_only=True, data_only=False)
    try:
        contadas, ocultas, vazias = [], [], []
        for aba in livro.worksheets:
            if aba.sheet_state != "visible":
                ocultas.append(aba.title)
                continue
            if any(valor is not None and
                   (not isinstance(valor, str) or valor.strip())
                   for linha in aba.iter_rows(values_only=True) for valor in linha):
                contadas.append(aba.title)
            else:
                vazias.append(aba.title)
        return len(contadas), (
            f"{len(contadas)} abas com conteúdo; "
            f"{len(vazias)} vazias; {len(ocultas)} ocultas"
        )
    finally:
        livro.close()


def paginas_pdf(arquivo):
    with arquivo.open("rb") as stream:
        pdf = PdfReader(stream)
        return len(pdf.pages)


def localizar_libreoffice():
    return shutil.which("soffice") or shutil.which("libreoffice")


def paginas_word(arquivo, executavel):
    if not executavel:
        raise RuntimeError("LibreOffice não localizado; use --soffice.")
    with TemporaryDirectory(prefix="pmoc-word-") as tmp:
        pasta = Path(tmp)
        fonte = pasta / ("entrada" + arquivo.suffix.lower())
        shutil.copyfile(arquivo, fonte)
        convertido = pasta / "entrada.pdf"
        resultado = subprocess.run(
            [executavel, f"-env:UserInstallation={(pasta / 'perfil').as_uri()}",
             "--headless", "--convert-to", "pdf:writer_pdf_Export",
             "--outdir", str(pasta), str(fonte)],
            capture_output=True, timeout=90, check=False
        )
        if resultado.returncode or not convertido.is_file():
            raise RuntimeError("LibreOffice não conseguiu converter o Word.")
        return paginas_pdf(convertido)


def arquivos_pasta(pasta):
    for item in sorted(pasta.iterdir(), key=lambda x: x.name.casefold()):
        if item.is_symlink() or item.name.startswith("~$"):
            continue
        if item.is_dir():
            yield from arquivos_pasta(item)
        elif item.is_file() and item.suffix.lower() in EXTENSOES:
            yield item


def inventory(raiz, soffice=None):
    raiz = Path(raiz).resolve()
    if not raiz.is_dir():
        raise ValueError("Informe uma pasta válida.")
    grupos = []
    executavel = soffice or localizar_libreoffice()
    for pasta in sorted(raiz.iterdir(), key=lambda x: x.name.casefold()):
        if not pasta.is_dir() or pasta.is_symlink():
            continue
        itens = []
        for arquivo in arquivos_pasta(pasta):
            ext = arquivo.suffix.lower()
            try:
                if ext in {".xlsx", ".xlsm"}:
                    paginas, obs = folhas_excel(arquivo)
                elif ext == ".pdf":
                    paginas, obs = paginas_pdf(arquivo), ""
                else:
                    paginas, obs = paginas_word(arquivo, executavel), "Renderizado no LibreOffice"
            except Exception as erro:
                paginas, obs = None, str(erro).splitlines()[0] if str(erro) else type(erro).__name__
            itens.append(dict(arquivo=str(arquivo.relative_to(pasta)), paginas=paginas, obs=obs))
        grupos.append(dict(nome=pasta.name, itens=itens,
                           subtotal=sum(i["paginas"] or 0 for i in itens)))
    if not any(g["itens"] for g in grupos):
        raise ValueError("Nenhum arquivo compatível nas subpastas de PMOC.")
    return dict(pmocs=grupos,
                arquivos=sum(len(g["itens"]) for g in grupos),
                total_conhecido=sum(g["subtotal"] for g in grupos),
                pendencias=sum(i["paginas"] is None for g in grupos for i in g["itens"]))


def main():
    parser = argparse.ArgumentParser(description="Conta páginas para o orçamento de PMOCs.")
    parser.add_argument("pasta", type=Path, help="Pasta-raiz com uma subpasta por PMOC")
    parser.add_argument("--soffice", help="Caminho para o executável do LibreOffice")
    parser.add_argument("--csv", type=Path, help="CSV novo, fora da pasta de entrada")
    args = parser.parse_args()
    try:
        rel = inventory(args.pasta, args.soffice)
        if args.csv:
            if args.csv.resolve().is_relative_to(args.pasta.resolve()):
                raise ValueError("O CSV precisa ficar fora da pasta de entrada.")
            with args.csv.open("x", newline="", encoding="utf-8-sig") as destino:
                writer = csv.writer(destino, delimiter=";")
                writer.writerow(["PMOC", "Arquivo", "Páginas", "Observação"])
                for grupo in rel["pmocs"]:
                    for item in grupo["itens"]:
                        writer.writerow([grupo["nome"], item["arquivo"],
                                         item["paginas"] if item["paginas"] is not None else "PENDENTE",
                                         item["obs"]])
        for grupo in rel["pmocs"]:
            print(f"{grupo['nome']}: {len(grupo['itens'])} arquivo(s), {grupo['subtotal']} página(s) contada(s)")
            for item in grupo["itens"]:
                num = item["paginas"] if item["paginas"] is not None else "PENDENTE"
                print(f"  {item['arquivo']}: {num}  {item['obs']}")
        rotulo = "TOTAL PARCIAL" if rel["pendencias"] else "TOTAL"
        print(f"{rotulo}: {rel['arquivos']} arquivo(s), {rel['total_conhecido']} página(s), "
              f"{rel['pendencias']} pendência(s)")
        return 2 if rel["pendencias"] else 0
    except (ValueError, OSError) as erro:
        print(erro, file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())

