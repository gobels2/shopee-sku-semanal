"""Exportação "parentskudetail" da Shopee -> um CSV com uma linha por SKU e as unidades pagas.

    python sku_unicos.py <arquivo.xlsx> [--saida <arquivo.csv>]

Só usa a biblioteca padrão do Python. Se o arquivo tiver algo que o script não entende,
ele para com uma linha de erro e código 2, sem gravar o CSV.
"""
import argparse
import csv
import os
import posixpath
import re
import sys
import zipfile
import zlib
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import NamedTuple
from xml.etree import ElementTree

# Os títulos das colunas, como a Shopee escreve na exportação em português.
ANUNCIO = "ID do Item"
VARIACAO = "ID da Variação"
SKU_VARIACAO = "SKU da Variação"
SKU_PAI = "SKU Principle"
STATUS = "Status Atual do Item"
UNIDADES = "Unidades (Pedido pago)"
COLUNAS = (ANUNCIO, VARIACAO, SKU_VARIACAO, SKU_PAI, STATUS, UNIDADES)

VAZIOS = ("", "-")  # a Shopee escreve "-" em uma célula sem valor
NO_AR = "normal"  # qualquer outro status conta como fora do ar
SEM_SKU = "(sem SKU)"
DIFERENCA = "(diferença no anúncio)"
# "1.234" ou "1,234". Não mistura os dois separadores e não começa com zero: "1.234,567" é um decimal.
COM_MILHAR = re.compile(r"[1-9][0-9]{0,2}(?:(?:\.[0-9]{3})+|(?:,[0-9]{3})+)")


class ExportacaoInvalida(Exception):
    """O arquivo tem algo que impede um total correto."""


class ColunaAusente(ExportacaoInvalida):
    """Falta pelo menos uma das colunas que o script lê."""


class NumeroQuebrado(str):
    """Uma célula numérica com casas decimais. Aqui, "1.234" não é mil duzentos e trinta e quatro."""


class Sku(NamedTuple):
    sku: str
    unidades: int
    id_anuncio: str


# ---------------------------------------------------------------- leitura do .xlsx

def ler_exportacao(caminho: str) -> list[dict]:
    """Lê a primeira aba. Cada linha vira um dict com as colunas de COLUNAS."""
    try:
        linhas = _linhas_da_primeira_aba(caminho)
    except (zipfile.BadZipFile, zlib.error, ElementTree.ParseError,
            LookupError, ValueError, RuntimeError) as erro:
        raise ExportacaoInvalida(f"{caminho} não é uma planilha .xlsx que eu consiga ler.") from erro

    if not linhas:
        raise ExportacaoInvalida("A primeira aba da planilha está vazia.")
    (_, cabecalho), *dados = linhas
    if not dados:
        raise ExportacaoInvalida("A planilha tem o cabeçalho, mas nenhum anúncio.")

    posicao = _localizar_colunas(cabecalho)
    resultado = []
    for numero, celulas in dados:
        linha = {coluna: celulas.get(posicao[coluna], "") for coluna in COLUNAS}
        if _vazio(linha[ANUNCIO]):
            raise ExportacaoInvalida(f'A linha {numero} da planilha não tem "{ANUNCIO}".')
        if not _so_digitos(linha[ANUNCIO]):
            # Uma linha de "Total" no fim da planilha dobraria a soma.
            raise ExportacaoInvalida(_nao_e_inteiro(numero, ANUNCIO, linha[ANUNCIO]))
        linha[UNIDADES] = _inteiro(linha[UNIDADES], numero)
        resultado.append(linha)
    return resultado


def _inteiro(texto, numero_da_linha):
    # Unidades são inteiras: em um texto como "1.234" ou "1,234", o separador é de milhar.
    if COM_MILHAR.fullmatch(texto) and not isinstance(texto, NumeroQuebrado):
        texto = texto.replace(".", "").replace(",", "")
    if not _so_digitos(texto):
        raise ExportacaoInvalida(_nao_e_inteiro(numero_da_linha, UNIDADES, texto))
    return int(texto)


def _so_digitos(texto):
    return texto.isascii() and texto.isdigit()


def _nao_e_inteiro(numero_da_linha, coluna, texto):
    valor = " ".join(texto.split())  # a mensagem fica em uma linha só
    return f'Na linha {numero_da_linha} da planilha, "{coluna}" não é um número inteiro: "{valor}".'


def _localizar_colunas(cabecalho):
    """-> {coluna: posição}. A comparação ignora maiúsculas e espaços nas pontas."""
    titulos = {}
    for posicao, titulo in cabecalho.items():
        titulos.setdefault(titulo.casefold(), []).append(posicao)
    ausentes = [c for c in COLUNAS if c.casefold() not in titulos]
    if ausentes:
        raise ColunaAusente("Colunas que faltam na planilha: " + ", ".join(f'"{c}"' for c in ausentes) + ".")
    repetidas = [c for c in COLUNAS if len(titulos[c.casefold()]) > 1]
    if repetidas:
        raise ExportacaoInvalida("Colunas repetidas na planilha: " + ", ".join(f'"{c}"' for c in repetidas) + ".")
    return {c: titulos[c.casefold()][0] for c in COLUNAS}


def _linhas_da_primeira_aba(caminho):
    """-> [(número da linha, {posição da coluna: texto})], sem as linhas vazias."""
    with zipfile.ZipFile(caminho) as pacote:
        def xml(parte):
            return ElementTree.fromstring(pacote.read(parte))

        partes = {}  # id da relação -> (tipo, caminho dentro do pacote)
        for rel in xml("xl/_rels/workbook.xml.rels"):
            alvo = posixpath.normpath(posixpath.join("/xl", rel.get("Target"))).lstrip("/")
            partes[rel.get("Id")] = (rel.get("Type").rsplit("/", 1)[-1], alvo)

        textos = []
        for tipo, alvo in partes.values():
            if tipo == "sharedStrings":
                textos = [_texto(item) for item in xml(alvo).findall("{*}si")]

        ids = [valor for aba in xml("xl/workbook.xml").findall("{*}sheets/{*}sheet")
               for atributo, valor in aba.attrib.items() if atributo.endswith("}id")]
        primeira = next((partes[i][1] for i in ids if partes[i][0] == "worksheet"), None)
        if primeira is None:
            raise LookupError("nenhuma aba")
        aba = xml(primeira)

    linhas, numero = [], 0
    for linha in aba.findall("{*}sheetData/{*}row"):
        numero = int(linha.get("r", numero + 1))
        celulas, posicao = {}, -1
        for celula in linha.findall("{*}c"):
            posicao = _posicao(celula.get("r")) if celula.get("r") else posicao + 1
            valor = _valor(celula, textos)
            if valor:
                celulas[posicao] = valor
        if celulas:
            linhas.append((numero, celulas))
    return linhas


def _posicao(referencia):
    """Coluna de uma referência: A1 -> 0, AB7 -> 27."""
    posicao = 0
    for letra in re.match(r"[A-Z]+", referencia).group():
        posicao = posicao * 26 + ord(letra) - ord("A") + 1
    return posicao - 1


def _texto(no):
    return "".join(t.text or "" for t in no.findall("{*}t") + no.findall("{*}r/{*}t"))


def _valor(celula, textos):
    tipo = celula.get("t", "n")
    if tipo == "inlineStr":
        return "".join(_texto(no) for no in celula.findall("{*}is")).strip()
    bruto = (celula.findtext("{*}v") or "").strip()
    if tipo == "s" and bruto:
        return textos[int(bruto)].strip()
    if tipo == "n" and bruto:
        # Um ID pode vir como 1.2345678901E10. Um número com casas decimais fica como está.
        try:
            numero = Decimal(bruto)
        except InvalidOperation:
            return bruto
        if numero == numero.to_integral_value():
            return str(int(numero))
        return NumeroQuebrado(bruto)
    return bruto


# ---------------------------------------------------------------- as três regras

def consolidar(linhas: list[dict]) -> list[Sku]:
    """Uma linha por SKU, do mais vendido para o menos vendido."""
    grupos = {}  # chave do SKU -> {id do anúncio: [está no ar, unidades]}
    for id_anuncio, pai, contadas in _por_anuncio(linhas):
        for linha in contadas:
            # Regra 2: a variação sem SKU usa o SKU do pai.
            sku = _primeiro_preenchido(linha[SKU_VARIACAO], linha[SKU_PAI], pai.get(SKU_PAI))
            status = _primeiro_preenchido(linha[STATUS], pai.get(STATUS))
            # Sem SKU nenhum, não há como saber se dois anúncios são o mesmo produto.
            chave = (sku, None) if sku else (SEM_SKU, id_anuncio)
            parcial = grupos.setdefault(chave, {}).setdefault(id_anuncio, [False, 0])
            parcial[0] = parcial[0] or status.casefold() == NO_AR
            parcial[1] += linha[UNIDADES]
        diferenca = pai.get(UNIDADES, 0) - _somar(contadas)
        if diferenca > 0:
            # O pai tem vendas que nenhuma variação explica. Sem esta linha, o total ficaria menor.
            grupos[(DIFERENCA, id_anuncio)] = {id_anuncio: [False, diferenca]}

    skus = []
    for (sku, _), parciais in grupos.items():
        # Regra 3: as unidades somam. O ID é o do anúncio no ar que mais vendeu.
        # Se nenhum está no ar, é o do que mais vendeu.
        id_escolhido = max(parciais, key=parciais.get)
        skus.append(Sku(sku, sum(unidades for _, unidades in parciais.values()), id_escolhido))
    return sorted(skus, key=lambda s: -s.unidades)


def divergencias(linhas: list[dict]) -> list[tuple]:
    """-> (id do anúncio, unidades do pai, soma das variações) de cada pai que não bate com a soma."""
    return [(id_anuncio, pai[UNIDADES], _somar(contadas))
            for id_anuncio, pai, contadas in _por_anuncio(linhas)
            if pai and pai[UNIDADES] != _somar(contadas)]


def _por_anuncio(linhas):
    """-> (id do anúncio, linha do pai ou {}, linhas que contam) de cada anúncio."""
    anuncios = {}
    for linha in linhas:
        anuncios.setdefault(linha[ANUNCIO], []).append(linha)
    for id_anuncio, do_anuncio in anuncios.items():
        yield id_anuncio, *_separar_pai(id_anuncio, do_anuncio)


def _separar_pai(id_anuncio, linhas):
    """Regra 1 -> (linha do pai ou {}, linhas que contam)."""
    por_variacao = {}
    for linha in linhas:
        variacao = "" if _vazio(linha[VARIACAO]) else linha[VARIACAO]
        if variacao in por_variacao:
            raise ExportacaoInvalida(f"O anúncio {id_anuncio} tem uma linha repetida na planilha.")
        por_variacao[variacao] = linha

    pai = por_variacao.pop("", {})
    variacoes = list(por_variacao.values())
    return pai, variacoes or [pai]


def _somar(linhas):
    return sum(linha[UNIDADES] for linha in linhas)


def _vazio(texto):
    return texto is None or texto.strip() in VAZIOS


def _primeiro_preenchido(*textos):
    return next((t.strip() for t in textos if not _vazio(t)), "")


# ---------------------------------------------------------------- saída

def gravar_csv(skus: list[Sku], destino: str) -> None:
    """Separador ";" e UTF-8 com BOM: o Excel em português abre com os acentos e as colunas certas."""
    with open(destino, "w", encoding="utf-8-sig", newline="") as arquivo:
        escritor = csv.writer(arquivo, delimiter=";")
        escritor.writerow(["SKU", UNIDADES, ANUNCIO])
        escritor.writerows(skus)


def _resumo(linhas, skus, destino):
    total = sum(s.unidades for s in skus)
    soma_simples = _somar(linhas)
    com_sku = sum(s.sku not in (SEM_SKU, DIFERENCA) for s in skus)
    partes = [f"Linhas lidas: {len(linhas)}", f"SKUs: {com_sku}", f"Unidades pagas: {total}"]
    if soma_simples != total:
        partes[-1] += f" (a soma simples da coluna daria {soma_simples})"
    sem_sku = sum(s.sku == SEM_SKU for s in skus)
    if sem_sku:
        nome = "anúncio" if sem_sku == 1 else "anúncios"
        partes.append(f'Atenção: {sem_sku} {nome} sem SKU. No CSV, a linha tem o nome "{SEM_SKU}".')
    for id_anuncio, do_pai, soma in divergencias(linhas):
        fim = f'A diferença está na linha "{DIFERENCA}".' if do_pai > soma else "Usei a soma das variações."
        partes.append(f"Atenção: no anúncio {id_anuncio}, a linha do anúncio tem {do_pai} unidades "
                      f"e as variações somam {soma}. {fim}")
    partes.append(f"CSV: {destino}")
    return "\n".join(partes)


class _Argumentos(argparse.ArgumentParser):
    def error(self, message):
        raise ExportacaoInvalida("Uso: python sku_unicos.py <arquivo.xlsx> [--saida <arquivo.csv>]")


def main(argv=None) -> int:
    try:
        opcoes = _Argumentos(description="Uma linha por SKU, com as unidades pagas.")
        opcoes.add_argument("arquivo", help='a exportação "parentskudetail" da Shopee')
        opcoes.add_argument("--saida", help="o CSV de saída (padrão: ao lado da exportação)")
        args = opcoes.parse_args(argv)
        try:
            linhas = ler_exportacao(args.arquivo)
            destino = args.saida or str(Path(args.arquivo).with_suffix(".sku-unicos.csv"))
            mesmo_arquivo = os.path.exists(destino) and os.path.samefile(args.arquivo, destino)
        except OSError as erro:
            raise ExportacaoInvalida(f"Não consegui abrir {args.arquivo}. Confira o caminho.") from erro
        if mesmo_arquivo:
            raise ExportacaoInvalida("A saída não pode ser a própria exportação.")
        skus = consolidar(linhas)
        try:
            gravar_csv(skus, destino)
        except OSError as erro:
            raise ExportacaoInvalida(
                f"Não consegui gravar {destino}. Se ele estiver aberto no Excel, feche. "
                "Confira também se a pasta existe.") from erro
    except ExportacaoInvalida as erro:
        print(f"Erro: {erro}", file=sys.stderr)
        return 2
    print(_resumo(linhas, skus, destino))
    return 0


if __name__ == "__main__":
    # No Windows, uma saída redirecionada usa outra codificação e estraga os acentos.
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    sys.exit(main())
