"""Gera um Word consolidado para as matrículas solicitadas pela DivGP."""
import argparse
import re
from datetime import date
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries

from atualizar_tratativas import EXCEL, RAIZ, ler, mes

HISTORICO = RAIZ / "data" / "processed" / "historico"
SAIDA = RAIZ / "data" / "processed" / "relatorios"


def janela_seis_meses(referencia):
    indice = referencia.year * 12 + referencia.month - 1
    return [date(ano, mes_zero + 1, 1)
            for ano, mes_zero in (divmod(i, 12) for i in range(indice - 5, indice + 1))]


def linhas_vinculo(pasta, arquivo, matricula):
    return [linha for linha in ler(pasta, arquivo) if linha["matricula"].strip() == matricula]


def justificativas(arquivo, matriculas, inicio, fim):
    registros = {m: [] for m in matriculas}
    wb = load_workbook(arquivo, read_only=False, data_only=True)
    try:
        aba = wb["Tratativas"]
        c1, r1, c2, r2 = range_boundaries(aba.tables["tbl_tratativas"].ref)
        linhas = aba.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2, values_only=True)
        cabecalhos = next(linhas)
        for valores in linhas:
            linha = dict(zip(cabecalhos, valores))
            matricula = str(linha["matricula"]).strip()
            if matricula not in registros or not linha["id_tratativa"]:
                continue
            origem = mes(linha["competencia_origem"])
            if not inicio <= origem <= fim:
                continue
            partes = []
            for campo in ("justificativa", "descricao_conduta"):
                texto = str(linha[campo] or "").strip()
                if texto and texto not in partes:
                    partes.append(texto)
            if partes:
                registros[matricula].append((origem, " ".join(partes)))
    finally:
        wb.close()
    return registros


def montar_word(inicio, referencia, registros):
    doc = Document()
    secao = doc.sections[0]
    secao.page_width, secao.page_height = Cm(21), Cm(29.7)
    secao.left_margin = secao.right_margin = Cm(2.2)
    secao.top_margin = secao.bottom_margin = Cm(2.2)
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.paragraph_format.space_after = Pt(6)
    titulo = doc.add_paragraph()
    titulo.add_run("Relatório de Banco de Horas").bold = True
    doc.add_paragraph("Prezados(as),")
    doc.add_paragraph(
        "Em atendimento à solicitação da Divisão de Gestão de Pessoas (DivGP), "
        "apresentam-se as justificativas e as condutas registradas para as matrículas solicitadas, "
        f"referentes às competências de {inicio:%m/%Y} a {referencia:%m/%Y}."
    )
    tabela = doc.add_table(rows=1, cols=3)
    tabela.style = "Table Grid"
    tabela.autofit = False
    larguras = (2.4, 4.5, 9.7)
    for coluna, largura in zip(tabela.columns, larguras):
        coluna.width = Cm(largura)
    cabecalho = tabela.rows[0]
    cabecalho._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    for celula, largura, nome in zip(cabecalho.cells, larguras, ("Matrícula", "Nome", "Justificativas e condutas")):
        celula.width = Cm(largura)
        celula.paragraphs[0].add_run(nome).bold = True
    for matricula, nome, textos in registros:
        c_matricula, c_nome, c_justificativa = tabela.add_row().cells
        for celula, largura in zip((c_matricula, c_nome, c_justificativa), larguras):
            celula.width = Cm(largura)
        c_matricula.text, c_nome.text = matricula, nome
        if not textos:
            c_justificativa.text = "[Sem justificativa ou conduta registrada no recorte. Revisar antes do envio.]"
            continue
        for i, (competencia, texto) in enumerate(textos):
            p = c_justificativa.paragraphs[0] if i == 0 else c_justificativa.add_paragraph()
            p.add_run(f"{competencia:%m/%Y} — ").bold = True
            p.add_run(texto)
    doc.add_paragraph("Atenciosamente,")
    return doc


def gerar(matriculas, referencia, excel=EXCEL, historico=HISTORICO, saida=SAIDA):
    inicio = janela_seis_meses(referencia)[0]
    pasta = historico / f"{referencia:%Y-%m}"
    nomes = {}
    for linha in ler(pasta, "vinculos.csv"):
        m = linha["matricula"].strip()
        if m in matriculas:
            if m in nomes or mes(linha["competencia_fechamento"]) != referencia or not linha["nome"].strip():
                raise ValueError(f"Confira o registro da matrícula {m} em vinculos.csv.")
            nomes[m] = linha["nome"].strip()
    faltantes = [m for m in matriculas if m not in nomes]
    if faltantes:
        raise ValueError(f"Matrículas ausentes no fechamento {referencia:%m/%Y} — {', '.join(faltantes)}.")
    textos = justificativas(excel, matriculas, inicio, referencia)
    registros = [(m, nomes[m], sorted(set(textos[m]))) for m in matriculas]
    doc = montar_word(inicio, referencia, registros)
    saida.mkdir(parents=True, exist_ok=True)
    arquivo = saida / f"Relatorio_Banco_de_Horas_{referencia:%Y-%m}.docx"
    contador = 2
    while arquivo.exists():
        arquivo = saida / f"Relatorio_Banco_de_Horas_{referencia:%Y-%m}_{contador}.docx"
        contador += 1
    with arquivo.open("xb") as destino:
        doc.save(destino)
    return arquivo


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--matriculas", nargs="+", required=True, help="Separe as matrículas por espaços.")
    cli.add_argument("--referencia", required=True, help="Fechamento no formato AAAA-MM.")
    cli.add_argument("--excel", type=Path, default=EXCEL)
    args = cli.parse_args()
    try:
        if not all(re.fullmatch(r"[0-9]+", m) for m in args.matriculas):
            raise ValueError("Informe matrículas com dígitos, incluindo eventuais zeros iniciais.")
        arquivo = gerar(list(dict.fromkeys(args.matriculas)), mes(args.referencia), args.excel)
        print(f"Minuta gerada em {arquivo}")
    except (OSError, KeyError, ValueError) as erro:
        cli.exit(1, f"Não foi possível gerar o Word. {erro}\n")
