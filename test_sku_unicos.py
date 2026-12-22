"""Testes de sku_unicos.py. Rode com: python -m unittest

Todos os anúncios, SKUs e números daqui são inventados.
"""
import contextlib
import csv
import io
import tempfile
import unittest
import zipfile
from pathlib import Path

import gerar_exemplo
import sku_unicos
from sku_unicos import (
    ANUNCIO, SKU_PAI, SKU_VARIACAO, STATUS, UNIDADES, VARIACAO,
    ColunaAusente, ExportacaoInvalida, consolidar, gravar_csv, ler_exportacao,
)

AQUI = Path(__file__).resolve().parent
ID_L1, ID_L2, ID_L3, ID_L4 = "1001", "1002", "1003", "1004"


def linha(anuncio, unidades, variacao="-", sku="-", sku_pai="-", status="Normal"):
    return {ANUNCIO: anuncio, VARIACAO: variacao, SKU_VARIACAO: sku, SKU_PAI: sku_pai,
            STATUS: status, UNIDADES: unidades}


LINHAS = [
    linha(ID_L1, 10, sku_pai="CAMISETA"),
    linha(ID_L1, 4, variacao="501", sku="CAM-P", sku_pai="CAMISETA"),
    linha(ID_L1, 6, variacao="502", sku="CAM-M", sku_pai="CAMISETA"),
    linha(ID_L2, 3, sku_pai="BONE-01"),
    linha(ID_L3, 2, sku_pai="BONE-01", status="Removido"),
    linha(ID_L4, 2, sku_pai="MEIA-01"),
    linha(ID_L4, 2, variacao="503", sku_pai="MEIA-01"),
]

PAI_MAIOR = [linha("77", 9), linha("77", 4, variacao="1", sku="A")]
PAI_MENOR = [linha("78", 3), linha("78", 4, variacao="1", sku="A")]


def por_sku(linhas):
    return {s.sku: s for s in consolidar(linhas)}


def tabela(linhas):
    """As linhas como uma tabela, com o cabeçalho primeiro."""
    return [list(linhas[0])] + [list(item.values()) for item in linhas]


def xlsx_cru(caminho, xml_das_linhas):
    """Um .xlsx mínimo com o XML das linhas escrito à mão, sem textos compartilhados."""
    ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    with zipfile.ZipFile(caminho, "w") as z:
        z.writestr("xl/workbook.xml", f'<workbook {ns} xmlns:r="{rel}"><sheets>'
                                      '<sheet name="A" sheetId="1" r:id="rId7"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels",
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   f'<Relationship Id="rId7" Type="{rel}/worksheet" Target="/xl/worksheets/dados.xml"/>'
                   "</Relationships>")
        z.writestr("xl/worksheets/dados.xml",
                   f"<worksheet {ns}><sheetData>{xml_das_linhas}</sheetData></worksheet>")
    return str(caminho)


class ComPasta(unittest.TestCase):
    def setUp(self):
        pasta = tempfile.TemporaryDirectory()
        self.addCleanup(pasta.cleanup)
        self.pasta = Path(pasta.name)

    def planilha(self, linhas, nome="parentskudetail.teste.xlsx"):
        caminho = self.pasta / nome
        gerar_exemplo.gravar_planilha(linhas, caminho)
        return str(caminho)


class Consolidar(unittest.TestCase):
    def test_parent_row_is_not_counted_twice(self):
        self.assertEqual(sum(item[UNIDADES] for item in LINHAS), 29)
        self.assertEqual(sum(s.unidades for s in consolidar(LINHAS)), 17)

    def test_listing_without_variation_keeps_its_row(self):
        self.assertEqual(por_sku(LINHAS)["BONE-01"].unidades, 5)

    def test_merge_keeps_the_live_listing_id(self):
        self.assertEqual(por_sku(LINHAS)["BONE-01"].id_anuncio, ID_L2)

    def test_live_listing_wins_over_a_removed_one_that_sold_more(self):
        linhas = [linha("1", 9, sku_pai="A", status="Removido"), linha("2", 1, sku_pai="A")]
        self.assertEqual(consolidar(linhas), [("A", 10, "2")])

    def test_between_two_live_listings_the_best_seller_gives_the_id(self):
        linhas = [linha("1", 1, sku_pai="A"), linha("2", 9, sku_pai="A")]
        self.assertEqual(consolidar(linhas), [("A", 10, "2")])

    def test_with_no_live_listing_the_best_seller_gives_the_id(self):
        linhas = [linha("1", 1, sku_pai="A", status="Removido"),
                  linha("2", 9, sku_pai="A", status="Removido")]
        self.assertEqual(consolidar(linhas), [("A", 10, "2")])

    def test_variation_without_sku_takes_the_parent_sku(self):
        self.assertEqual(por_sku(LINHAS)["MEIA-01"].unidades, 2)

    def test_variation_reads_sku_and_status_from_the_parent_row_when_its_own_are_empty(self):
        linhas = [linha("1", 5, sku_pai="A"), linha("1", 5, variacao="7", status="-"),
                  linha("2", 8, sku_pai="A", status="Removido")]
        self.assertEqual(consolidar(linhas), [("A", 13, "1")])

    def test_best_seller_first_and_zero_stays(self):
        linhas = [linha("1", 0, sku_pai="ZERO"), linha("2", 3, sku_pai="TRES")]
        self.assertEqual([s.sku for s in consolidar(linhas)], ["TRES", "ZERO"])

    def test_skus_with_different_case_are_not_merged(self):
        linhas = [linha("1", 4, sku_pai="BONE-01"), linha("2", 3, sku_pai="bone-01")]
        self.assertEqual(consolidar(linhas), [("BONE-01", 4, "1"), ("bone-01", 3, "2")])

    def test_listings_with_no_sku_are_not_merged(self):
        linhas = [linha("1", 4), linha("2", 3)]
        self.assertEqual([(s.unidades, s.id_anuncio) for s in consolidar(linhas)], [(4, "1"), (3, "2")])

    def test_parent_larger_than_the_sum_adds_a_row_with_the_difference(self):
        self.assertEqual(consolidar(PAI_MAIOR), [("(diferença no anúncio)", 5, "77"), ("A", 4, "77")])

    def test_parent_smaller_than_the_sum_adds_no_row(self):
        self.assertEqual(consolidar(PAI_MENOR), [("A", 4, "78")])

    def test_each_listing_keeps_its_own_difference_row(self):
        outro = [linha("79", 3), linha("79", 1, variacao="1", sku="A")]
        self.assertEqual(consolidar(PAI_MAIOR + outro), [
            ("A", 5, "77"), ("(diferença no anúncio)", 5, "77"), ("(diferença no anúncio)", 2, "79")])

    def test_stops_on_a_repeated_row(self):
        with self.assertRaises(ExportacaoInvalida):
            consolidar(LINHAS + LINHAS[:1])


class LerExportacao(ComPasta):
    def test_reads_what_the_export_holds(self):
        self.assertEqual(ler_exportacao(self.planilha(tabela(LINHAS))), LINHAS)

    def test_missing_header_is_named(self):
        for coluna in LINHAS[0]:
            with self.subTest(coluna=coluna):
                sem_uma = [{k: v for k, v in item.items() if k != coluna} for item in LINHAS]
                with self.assertRaises(ColunaAusente) as e:
                    ler_exportacao(self.planilha(tabela(sem_uma)))
                self.assertIn(coluna, str(e.exception))

    def test_every_missing_header_is_named(self):
        with self.assertRaises(ColunaAusente) as e:
            ler_exportacao(self.planilha([[ANUNCIO, VARIACAO], ["1", "-"]]))
        for coluna in (SKU_VARIACAO, SKU_PAI, STATUS, UNIDADES):
            self.assertIn(coluna, str(e.exception))

    def test_header_ignores_case_and_outer_spaces(self):
        dados = tabela(LINHAS)
        dados[0] = [f"  {titulo.upper()} " for titulo in dados[0]]
        self.assertEqual(ler_exportacao(self.planilha(dados)), LINHAS)

    def test_repeated_header_stops(self):
        dados = [item + [99] for item in tabela(LINHAS)]
        dados[0][-1] = UNIDADES
        with self.assertRaises(ExportacaoInvalida) as e:
            ler_exportacao(self.planilha(dados))
        self.assertIn(UNIDADES, str(e.exception))

    def test_units_that_are_not_a_whole_number_stop_with_the_row(self):
        for valor in ("0.123", "1.234,567", "1,234.567", "000.000", "1.5", "12,34", "1.2345", "1234.567", "1.234 ,5", "-", "", "abc", -1, 2.5, 1.234):
            with self.subTest(valor=valor):
                dados = tabela([linha("1", 5, sku_pai="A"), linha("2", valor, sku_pai="B")])
                with self.assertRaises(ExportacaoInvalida) as e:
                    ler_exportacao(self.planilha(dados))
                self.assertIn("linha 3", str(e.exception))

    def test_text_with_a_thousands_separator_is_a_whole_number(self):
        for texto, valor in (("1.234", 1234), ("1,234", 1234), ("12.345.678", 12345678)):
            with self.subTest(texto=texto):
                linhas = ler_exportacao(self.planilha(tabela([linha("1", texto, sku_pai="A")])))
                self.assertEqual(linhas, [linha("1", valor, sku_pai="A")])

    def test_row_without_listing_id_stops(self):
        dados = tabela([linha("1", 5, sku_pai="A"), linha("", 5, sku_pai="Total")])
        with self.assertRaises(ExportacaoInvalida) as e:
            ler_exportacao(self.planilha(dados))
        self.assertIn("linha 3", str(e.exception))

    def test_listing_id_that_is_not_digits_stops(self):
        for texto in ("Total", "1001 e 1002", 1.5):
            with self.subTest(texto=texto):
                dados = tabela([linha("1", 5, sku_pai="A"), linha(texto, 5)])
                with self.assertRaises(ExportacaoInvalida) as e:
                    ler_exportacao(self.planilha(dados))
                self.assertIn("linha 3", str(e.exception))
                self.assertIn(str(texto), str(e.exception))

    def test_header_with_no_rows_stops(self):
        with self.assertRaises(ExportacaoInvalida):
            ler_exportacao(self.planilha(tabela(LINHAS)[:1]))

    def test_inline_text_numeric_ids_and_skipped_cells(self):
        def texto(ref, valor):
            return f'<c r="{ref}" t="inlineStr"><is><t>{valor}</t></is></c>'
        titulos = [ANUNCIO, VARIACAO, SKU_VARIACAO, SKU_PAI, STATUS, UNIDADES]
        cabecalho = "".join(texto(f"{letra}1", t) for letra, t in zip("ABCDEF", titulos))
        # Faltam as células B e C. O ID vem como número em notação científica.
        dados = f'<c r="A2"><v>1.2345678901E10</v></c>{texto("D2", " A ")}{texto("E2", "Normal")}<c r="F2"><v>7.0</v></c>'
        caminho = xlsx_cru(self.pasta / "cru.xlsx", f'<row r="1">{cabecalho}</row><row r="2">{dados}</row>')
        self.assertEqual(ler_exportacao(caminho), [linha("12345678901", 7, "", "", "A")])

    def test_file_that_is_not_xlsx_stops(self):
        falso = self.pasta / "falso.xlsx"
        falso.write_text("SKU;Unidades", encoding="utf-8")
        zip_comum = self.pasta / "zip.xlsx"
        with zipfile.ZipFile(zip_comum, "w") as z:
            z.writestr("leia.txt", "oi")
        for caminho in (falso, zip_comum):
            with self.subTest(caminho=caminho.name), self.assertRaises(ExportacaoInvalida):
                ler_exportacao(str(caminho))


class GravarCsv(ComPasta):
    def test_csv_opens_in_excel_ptbr(self):
        destino = self.pasta / "saida.csv"
        gravar_csv(consolidar(LINHAS), str(destino))
        dados = destino.read_bytes()
        self.assertTrue(dados.startswith(b"\xef\xbb\xbf"))
        self.assertIn(b";", dados.splitlines()[0])
        with open(destino, encoding="utf-8-sig", newline="") as f:
            linhas = list(csv.reader(f, delimiter=";"))
        self.assertEqual(linhas[1:], [["CAM-M", "6", ID_L1], ["BONE-01", "5", ID_L2],
                                      ["CAM-P", "4", ID_L1], ["MEIA-01", "2", ID_L4]])


class LinhaDeComando(ComPasta):
    def rodar(self, *args):
        saida, erro = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(saida), contextlib.redirect_stderr(erro):
            codigo = sku_unicos.main(list(args))
        return codigo, saida.getvalue(), erro.getvalue()

    def assert_para_com_uma_linha(self, *args):
        codigo, saida, erro = self.rodar(*args)
        self.assertEqual((codigo, saida, len(erro.splitlines())), (2, "", 1), erro)
        return erro

    def test_writes_the_csv_beside_the_export_and_prints_the_summary(self):
        codigo, saida, erro = self.rodar(self.planilha(tabela(LINHAS)))
        destino = self.pasta / "parentskudetail.teste.sku-unicos.csv"
        self.assertEqual((codigo, erro), (0, ""))
        self.assertTrue(destino.exists())
        for parte in ("Linhas lidas: 7", "SKUs: 4", "Unidades pagas: 17", "29", str(destino)):
            self.assertIn(parte, saida)

    def test_saida_chooses_the_file(self):
        destino = self.pasta / "outro.csv"
        self.assertEqual(self.rodar(self.planilha(tabela(LINHAS)), "--saida", str(destino))[0], 0)
        self.assertTrue(destino.exists())

    def test_listings_with_no_sku_are_announced(self):
        _, saida, _ = self.rodar(self.planilha(tabela([linha("1", 4), linha("2", 3)])))
        self.assertIn("2 anúncios sem SKU", saida)

    def test_parent_larger_than_the_sum_is_a_warning(self):
        codigo, saida, erro = self.rodar(self.planilha(tabela(PAI_MAIOR)))
        self.assertEqual((codigo, erro), (0, ""))
        self.assertIn("SKUs: 1\nUnidades pagas: 9 ", saida)
        self.assertIn("Atenção: no anúncio 77, a linha do anúncio tem 9 unidades e as variações somam 4. "
                      'A diferença está na linha "(diferença no anúncio)".\n', saida)

    def test_parent_smaller_than_the_sum_is_a_warning(self):
        codigo, saida, erro = self.rodar(self.planilha(tabela(PAI_MENOR)))
        self.assertEqual((codigo, erro), (0, ""))
        self.assertIn("SKUs: 1\nUnidades pagas: 4 ", saida)
        self.assertIn("Atenção: no anúncio 78, a linha do anúncio tem 3 unidades e as variações somam 4. "
                      "Usei a soma das variações.\n", saida)

    def test_errors_are_one_line_and_exit_2(self):
        boa = self.planilha(tabela(LINHAS))
        self.assert_para_com_uma_linha()
        self.assert_para_com_uma_linha(boa, "--opcao-que-nao-existe")
        self.assert_para_com_uma_linha(str(self.pasta / "nao-existe.xlsx"))
        self.assert_para_com_uma_linha("")
        self.assert_para_com_uma_linha(str(self.pasta))
        quebrada = tabela([linha("1", "4\n5", sku_pai="A")])
        self.assert_para_com_uma_linha(self.planilha(quebrada, "quebrada.xlsx"))
        self.assert_para_com_uma_linha(boa, "--saida", str(self.pasta / "sem-pasta" / "a.csv"))
        self.assertIn(UNIDADES, self.assert_para_com_uma_linha(self.planilha([[ANUNCIO], ["1"]], "ruim.xlsx")))

    def test_never_writes_over_the_export(self):
        boa = self.planilha(tabela(LINHAS))
        antes = Path(boa).read_bytes()
        self.assert_para_com_uma_linha(boa, "--saida", boa)
        self.assertEqual(Path(boa).read_bytes(), antes)


class Exemplo(ComPasta):
    def test_example_files_match_the_scripts(self):
        exemplo = AQUI / "exemplos" / "parentskudetail.exemplo.xlsx"
        novo = self.pasta / "novo.xlsx"
        gerar_exemplo.gravar_planilha(gerar_exemplo.TABELA, novo)
        self.assertEqual(ler_exportacao(str(exemplo)), ler_exportacao(str(novo)))
        saida = self.pasta / "saida.csv"
        gravar_csv(consolidar(ler_exportacao(str(exemplo))), str(saida))
        esperado = AQUI / "exemplos" / "saida.exemplo.csv"
        self.assertEqual(saida.read_text("utf-8-sig"), esperado.read_text("utf-8-sig"))

    def test_example_shows_the_double_count(self):
        linhas = ler_exportacao(str(AQUI / "exemplos" / "parentskudetail.exemplo.xlsx"))
        self.assertEqual(sum(item[UNIDADES] for item in linhas), 29)
        self.assertEqual(sum(s.unidades for s in consolidar(linhas)), 17)


if __name__ == "__main__":
    unittest.main()
