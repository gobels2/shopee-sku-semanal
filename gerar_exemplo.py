"""Gera os dois arquivos da pasta exemplos/. Tudo neles é inventado.

    python gerar_exemplo.py

A planilha tem as colunas que o sku_unicos.py lê e mais uma, "Unidades (Pedido realizado)",
que ele não usa.
"""
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from sku_unicos import consolidar, gravar_csv, ler_exportacao

PASTA = Path(__file__).resolve().parent / "exemplos"

TABELA = [
    ["ID do Item", "Status Atual do Item", "ID da Variação", "SKU da Variação", "SKU Principle",
     "Unidades (Pedido realizado)", "Unidades (Pedido pago)"],
    ["1001", "Normal", "-", "-", "CAMISETA", 12, 10],
    ["1001", "Normal", "501", "CAM-P", "CAMISETA", 5, 4],
    ["1001", "Normal", "502", "CAM-M", "CAMISETA", 7, 6],
    ["1002", "Normal", "-", "-", "BONE-01", 3, 3],
    ["1003", "Removido", "-", "-", "BONE-01", 2, 2],
    ["1004", "Normal", "-", "-", "MEIA-01", 2, 2],
    ["1004", "Normal", "503", "-", "MEIA-01", 2, 2],
]

_XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
_PACOTE = "http://schemas.openxmlformats.org/package/2006"
_OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PLANILHA = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_TIPO = "application/vnd.openxmlformats-officedocument.spreadsheetml"


def gravar_planilha(linhas, caminho):
    """Grava um .xlsx de uma aba. Texto vira célula de texto, número vira célula numérica."""
    textos = {}  # texto -> posição na tabela de textos compartilhados
    xml_linhas = []
    for n, linha in enumerate(linhas, 1):
        celulas = []
        for coluna, valor in enumerate(linha):
            ref = f"{chr(ord('A') + coluna)}{n}"
            if isinstance(valor, str):
                celulas.append(f'<c r="{ref}" t="s"><v>{textos.setdefault(valor, len(textos))}</v></c>')
            else:
                celulas.append(f'<c r="{ref}"><v>{valor}</v></c>')
        xml_linhas.append(f'<row r="{n}">{"".join(celulas)}</row>')

    itens = "".join(f'<si><t xml:space="preserve">{escape(t)}</t></si>' for t in textos)
    partes = {
        "[Content_Types].xml":
            f'<Types xmlns="{_PACOTE}/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{_TIPO}.sheet.main+xml"/>'
            f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{_TIPO}.worksheet+xml"/>'
            f'<Override PartName="/xl/sharedStrings.xml" ContentType="{_TIPO}.sharedStrings+xml"/>'
            "</Types>",
        "_rels/.rels":
            f'<Relationships xmlns="{_PACOTE}/relationships">'
            f'<Relationship Id="rId1" Type="{_OFFICE}/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>",
        "xl/workbook.xml":
            f'<workbook xmlns="{_PLANILHA}" xmlns:r="{_OFFICE}">'
            '<sheets><sheet name="Exemplo" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels":
            f'<Relationships xmlns="{_PACOTE}/relationships">'
            f'<Relationship Id="rId1" Type="{_OFFICE}/worksheet" Target="worksheets/sheet1.xml"/>'
            f'<Relationship Id="rId2" Type="{_OFFICE}/sharedStrings" Target="sharedStrings.xml"/>'
            "</Relationships>",
        "xl/worksheets/sheet1.xml":
            f'<worksheet xmlns="{_PLANILHA}"><cols><col min="1" max="7" width="26" customWidth="1"/></cols>'
            f'<sheetData>{"".join(xml_linhas)}</sheetData></worksheet>',
        "xl/sharedStrings.xml": f'<sst xmlns="{_PLANILHA}">{itens}</sst>',
    }
    with zipfile.ZipFile(caminho, "w", zipfile.ZIP_DEFLATED) as pacote:
        for nome, conteudo in partes.items():
            # Data fixa: gerar de novo não muda o arquivo.
            info = zipfile.ZipInfo(nome, date_time=(2026, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            pacote.writestr(info, _XML + conteudo)


def main():
    PASTA.mkdir(exist_ok=True)
    exportacao = PASTA / "parentskudetail.exemplo.xlsx"
    gravar_planilha(TABELA, exportacao)
    gravar_csv(consolidar(ler_exportacao(str(exportacao))), str(PASTA / "saida.exemplo.csv"))
    print(f"Gerei os dois arquivos em {PASTA}")


if __name__ == "__main__":
    main()
