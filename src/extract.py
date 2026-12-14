import pdfplumber
import re

import argparse
from pathlib import Path

parser = argparse.ArgumentParser()
parser.add_argument("pdf", help="Nome do PDF salvo em data/raw")
args = parser.parse_args()

nome_pdf = Path(args.pdf)
padrao_nome = r"banco_horas_(\d{4})_(0[1-9]|1[0-2])\.pdf"

if nome_pdf.name != args.pdf or not re.fullmatch(padrao_nome, nome_pdf.name):
    parser.error("Informe um nome no formato banco_horas_ANO_MES.pdf.")

raiz_projeto = Path(__file__).resolve().parents[1]
caminho_pdf = raiz_projeto / "data" / "raw" / nome_pdf

if not caminho_pdf.is_file():
    parser.error(f"PDF não encontrado: {caminho_pdf}")

competencia_fechamento = nome_pdf.stem.removeprefix("banco_horas_").replace("_", "-")

texto_completo = ""

with pdfplumber.open(caminho_pdf) as pdf:
    for pagina in pdf.pages:
        texto = pagina.extract_text()
        texto_completo += texto + "\n"

print(f"Total de caracteres: {len(texto_completo)}")

linhas = texto_completo.splitlines()

print(f"Total de linhas: {len(linhas)}")

total_funcionarios = 0

for linha in linhas:
    if linha.startswith("Empregad"):
        total_funcionarios += 1

print(f"Total de funcionários: {total_funcionarios}")

funcionarios = []

for linha in linhas:
    if linha.startswith("Empregad"):
        funcionarios.append(linha)

print(f"Funcionários armazenados: {len(funcionarios)}")

registros = []

for funcionario in funcionarios:
    partes = funcionario.split(" - ", 1)

    matricula = partes[0].split()[-1]
    nome = partes[1]

    registro = {
        "matricula": matricula,
        "nome": nome
    }

    registros.append(registro)

print(f"Registros estruturados: {len(registros)}")

matriculas = set()

for registro in registros:
    matriculas.add(registro["matricula"])

print(f"Matrículas únicas: {len(matriculas)}")

nomes = set()

for registro in registros:
    nomes.add(registro["nome"])

print(f"Nomes distintos: {len(nomes)}")

saldos = []

for linha in linhas:
    if linha.startswith("Saldo Horas"):
        saldos.append(linha)

print(f"Saldos identificados: {len(saldos)}")

for registro, saldo in zip(registros, saldos):
    registro["saldo_total"] = saldo.split()[-1]

print(f"Registros com saldo: {len(registros)}")

registros_mensais = []

for linha in linhas:
    if re.match(r"^\s*\d{2}/\d{4}\s", linha):
        registros_mensais.append(linha)

print(f"Linhas candidatas a registros mensais: {len(registros_mensais)}")

candidatas_com_data = []

for linha in registros_mensais:
    if re.search(r"\b\d{2}/\d{2}/\d{4}\b", linha):
        candidatas_com_data.append(linha)

expiracoes = re.findall(
    r"\bSaldo\s+Expirado\b", texto_completo, flags=re.IGNORECASE
)

compensacoes = re.findall(
    r"\bCompensação\b[^\n]*(?:\n[^\n]*)?\bAgendada\b",
    texto_completo,
    flags=re.IGNORECASE,
)

print(f"Linhas candidatas com data completa: {len(candidatas_com_data)}")
print(f"Ocorrências de Saldo Expirado: {len(expiracoes)}")
print(f"Ocorrências de Compensação Agendada: {len(compensacoes)}")

for termo in ("Compensação", "Agendada", "Compensa"):
    encontrados = re.findall(re.escape(termo), texto_completo, flags=re.IGNORECASE)
    print(f"Texto contém '{termo}': {len(encontrados)} vezes")

distancias = {}

for indice, linha in enumerate(linhas):
    if not re.search(r"\bAgendada\b", linha, flags=re.IGNORECASE):
        continue

    for deslocamento in (0, -1, 1, -2, 2, -3, 3):
        vizinha = indice + deslocamento

        if 0 <= vizinha < len(linhas):
            if re.search(r"\bCompensação\b", linhas[vizinha], flags=re.IGNORECASE):
                distancias[deslocamento] = distancias.get(deslocamento, 0) + 1
                break
    else:
        distancias["sem par próximo"] = distancias.get("sem par próximo", 0) + 1

print(f"Posição de 'Compensação' em relação a 'Agendada': {distancias}")

padrao_movimento = re.compile(
    r"^\s*(\d{2}/\d{4})\s+([+-]?\d+:[0-5]\d)\b"
)

posicoes_movimento = {}

for indice, linha in enumerate(linhas):
    if not re.search(r"\bAgendada\b", linha, flags=re.IGNORECASE):
        continue

    posicoes = []

    for deslocamento in (-2, -1, 0, 1):
        vizinha = indice + deslocamento

        if 0 <= vizinha < len(linhas):
            if padrao_movimento.match(linhas[vizinha]):
                posicoes.append(deslocamento)

    chave = tuple(posicoes)
    posicoes_movimento[chave] = posicoes_movimento.get(chave, 0) + 1

print(f"Linhas com mês e horas perto de 'Agendada': {posicoes_movimento}")

contagem = {
    "Saldo Expirado": 0,
    "Compensação Agendada": 0,
}
campos_pendentes = 0

with pdfplumber.open(caminho_pdf) as pdf:
    for pagina in pdf.pages:
        for tabela in pagina.extract_tables():
            for linha in tabela:
                for coluna, celula in enumerate(linha):
                    rotulo = " ".join((celula or "").split())

                    if rotulo not in contagem:
                        continue

                    contagem[rotulo] += 1

                    if coluna < 2:
                        campos_pendentes += 1
                        continue

                    mes = (linha[coluna - 2] or "").strip()
                    quantidade = (linha[coluna - 1] or "").strip()

                    if not (
                        re.fullmatch(r"(0[1-9]|1[0-2])/\d{4}", mes)
                        and re.fullmatch(r"[+-]?\d+:[0-5]\d", quantidade)
                    ):
                        campos_pendentes += 1

print(f"Ocorrências reconhecidas nas tabelas: {contagem}")
print(f"Ocorrências com mês ou quantidade a revisar: {campos_pendentes}")

movimentacoes = []
saldos_mensais = []
pendencias_saldo = 0
pendencias_vinculo = 0
matricula_atual = None
competencia_atual = None

with pdfplumber.open(caminho_pdf) as pdf:
    for pagina in pdf.pages:
        itens = []

        for trecho in pagina.extract_text_lines():
            texto = trecho["text"].strip()
            if texto.startswith("Empregad") and " - " in texto:
                identificacao = texto.split(" - ", 1)[0]
                matricula = identificacao.split()[-1]
                itens.append((trecho["top"], "matricula", matricula))

        for tabela in pagina.find_tables():
            for linha_visual, linha in zip(tabela.rows, tabela.extract()):
                itens.append((linha_visual.bbox[1], "linha", linha))

        itens.sort(key=lambda item: item[0])

        for _, tipo_item, valor in itens:
            if tipo_item == "matricula":
                matricula_atual = valor
                competencia_atual = None
                continue

            linha = valor
            if len(linha) != 8:
                continue

            periodo = (linha[0] or "").strip()
            if re.fullmatch(r"(0[1-9]|1[0-2])/\d{4}", periodo):
                competencia_atual = periodo

                saldo_folha = (linha[1] or "").strip()
                saldo_restante = (linha[5] or "").strip()
                vencimento = (linha[6] or "").strip()

                if (
                    matricula_atual is None
                    or not re.fullmatch(r"[+-]?\d+:[0-5]\d", saldo_restante)
                    or not re.fullmatch(r"\d{2}/\d{2}/\d{4}", vencimento)
                ):
                    pendencias_saldo += 1
                    continue

                saldos_mensais.append({
                    "matricula": matricula_atual,
                    "competencia": periodo,
                    "saldo_folha": saldo_folha,
                    "saldo_restante": saldo_restante,
                    "vencimento": vencimento,
                    "pagina": pagina.page_number,
                })
                continue

            ocorrencia = " ".join((linha[4] or "").split())
            if ocorrencia not in ("Saldo Expirado", "Compensação Agendada"):
                continue

            if matricula_atual is None or competencia_atual is None:
                pendencias_vinculo += 1
                continue

            movimentacoes.append({
                "matricula": matricula_atual,
                "competencia_origem": competencia_atual,
                "mes_movimentacao": (linha[2] or "").strip(),
                "quantidade": (linha[3] or "").strip(),
                "ocorrencia": ocorrencia,
                "pagina": pagina.page_number,
            })

print(f"Movimentações vinculadas: {len(movimentacoes)}")
print(f"Movimentações sem matrícula ou competência: {pendencias_vinculo}")

print(f"Saldos mensais estruturados: {len(saldos_mensais)}")
print(f"Saldos mensais com pendência: {pendencias_saldo}")

def horas_para_minutos(valor):
    sinal = -1 if valor.startswith("-") else 1
    horas, minutos = valor.lstrip("+-").split(":")
    return sinal * (int(horas) * 60 + int(minutos))


positivos = 0
negativos = 0
zerados = 0

for saldo in saldos_mensais:
    minutos = horas_para_minutos(saldo["saldo_restante"])
    saldo["saldo_restante_minutos"] = minutos

    if minutos > 0:
        positivos += 1
    elif minutos < 0:
        negativos += 1
    else:
        zerados += 1

for movimentacao in movimentacoes:
    movimentacao["quantidade_minutos"] = horas_para_minutos(
        movimentacao["quantidade"]
    )

print(f"Saldos positivos: {positivos}")
print(f"Saldos negativos: {negativos}")
print(f"Saldos zerados: {zerados}")

saldo_por_matricula = {}

for saldo in saldos_mensais:
    matricula = saldo["matricula"]
    minutos = saldo["saldo_restante_minutos"]
    saldo_por_matricula[matricula] = saldo_por_matricula.get(matricula, 0) + minutos

batem = 0
divergem = 0
sem_comparacao = 0

for registro in registros:
    matricula = registro["matricula"]

    if matricula not in saldo_por_matricula or "saldo_total" not in registro:
        sem_comparacao += 1
        continue

    total_calculado = saldo_por_matricula[matricula]
    total_cabecalho = horas_para_minutos(registro["saldo_total"])

    if total_calculado == total_cabecalho:
        batem += 1
    else:
        divergem += 1

print(f"Totais por matrícula que batem: {batem}")
print(f"Totais por matrícula que divergem: {divergem}")
print(f"Matrículas sem comparação: {sem_comparacao}")

saldos_por_bloco = {}
matricula_do_bloco = None

for linha in linhas:
    texto = linha.strip()

    if texto.startswith("Empregad"):
        matricula_do_bloco = None
        if " - " in texto:
            identificacao = texto.split(" - ", 1)[0]
            matricula_do_bloco = identificacao.split()[-1]
        continue

    if texto.startswith("Saldo Horas") and matricula_do_bloco is not None:
        saldo = texto.split()[-1]
        saldos_por_bloco.setdefault(matricula_do_bloco, []).append(saldo)

associacoes_diferentes = 0
cabecalhos_a_revisar = 0

for registro in registros:
    saldos_do_bloco = saldos_por_bloco.get(registro["matricula"], [])

    if len(saldos_do_bloco) != 1:
        cabecalhos_a_revisar += 1
    elif horas_para_minutos(saldos_do_bloco[0]) != horas_para_minutos(
        registro["saldo_total"]
    ):
        associacoes_diferentes += 1

print(f"Associações diferentes entre os métodos: {associacoes_diferentes}")
print(f"Matrículas sem saldo de cabeçalho único: {cabecalhos_a_revisar}")

for matricula, total_calculado in saldo_por_matricula.items():
    cabecalhos = saldos_por_bloco.get(matricula, [])

    if len(cabecalhos) != 1:
        continue

    total_cabecalho = horas_para_minutos(cabecalhos[0])
    diferenca = total_calculado - total_cabecalho

    if diferenca == 0:
        continue

    paginas = sorted({
        saldo["pagina"]
        for saldo in saldos_mensais
        if saldo["matricula"] == matricula
    })

    print(
        f"Matrícula final {matricula[-4:]} | páginas {paginas} | "
        f"cabeçalho {cabecalhos[0]} ({total_cabecalho:+d} min) | "
        f"soma das competências {total_calculado:+d} min | "
        f"diferença {diferenca:+d} min"
    )
for registro in registros:
    matricula = registro["matricula"]
    cabecalhos = saldos_por_bloco.get(matricula, [])

    total_cabecalho = None
    if len(cabecalhos) == 1:
        total_cabecalho = horas_para_minutos(cabecalhos[0])

    total_competencias = saldo_por_matricula.get(matricula)

    registro["saldo_cabecalho_minutos"] = total_cabecalho
    registro["soma_competencias_minutos"] = total_competencias
    registro["diferenca_minutos"] = None

    if total_cabecalho is None or total_competencias is None:
        registro["status_conferencia"] = "Sem comparação"
        continue

    diferenca = total_competencias - total_cabecalho
    registro["diferenca_minutos"] = diferenca

    if diferenca == 0:
        registro["status_conferencia"] = "Conciliado"
    else:
        registro["status_conferencia"] = "Divergência a revisar"

for status in ("Conciliado", "Divergência a revisar", "Sem comparação"):
    quantidade = sum(
        1 for registro in registros
        if registro["status_conferencia"] == status
    )
    print(f"{status}: {quantidade}")    

import csv
from pathlib import Path

pasta_processados = raiz_projeto / "data" / "processed"
pasta_historico = pasta_processados / "historico"
pasta_saida = pasta_historico / competencia_fechamento
pasta_saida.mkdir(parents=True, exist_ok=True)

for registro in registros:
    registro["competencia_fechamento"] = competencia_fechamento


def exportar_csv(nome_arquivo, dados, campos):
    destino = pasta_saida / nome_arquivo

    with destino.open("w", encoding="utf-8-sig", newline="") as arquivo:
        escritor = csv.DictWriter(
            arquivo,
            fieldnames=campos,
            delimiter=";",
            extrasaction="ignore",
        )
        escritor.writeheader()
        escritor.writerows(dados)

    print(f"{destino} — {len(dados)} registros")


exportar_csv("vinculos.csv", registros, [
    "competencia_fechamento",
    "matricula",
    "nome",
    "saldo_total",
    "saldo_cabecalho_minutos",
    "soma_competencias_minutos",
    "diferenca_minutos",
    "status_conferencia",
])

exportar_csv("saldos_mensais.csv", saldos_mensais, [
    "matricula",
    "competencia",
    "saldo_folha",
    "saldo_restante",
    "saldo_restante_minutos",
    "vencimento",
    "pagina",
])

exportar_csv("movimentacoes.csv", movimentacoes, [
    "matricula",
    "competencia_origem",
    "mes_movimentacao",
    "quantidade",
    "quantidade_minutos",
    "ocorrencia",
    "pagina",
])

from shutil import copy2

fechamento_mais_recente = max(
    pasta.name
    for pasta in pasta_historico.iterdir()
    if pasta.is_dir()
    and re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])", pasta.name)
)

if competencia_fechamento == fechamento_mais_recente:

    pasta_atual = pasta_processados / "atual"
    pasta_atual.mkdir(parents=True, exist_ok=True)

    for nome_csv in (
        "vinculos.csv",
        "saldos_mensais.csv",
        "movimentacoes.csv"
    ):
        copy2(
            pasta_saida / nome_csv,
            pasta_atual / nome_csv
        )

    print(f"Dados atuais atualizados para {competencia_fechamento}.")

    # Atualização automática das tratativas
    from atualizar_tratativas import atualizar

    print("\n" + "=" * 60)
    print("ATUALIZAÇÃO DA PLANILHA DE TRATATIVAS")
    print("=" * 60)

    atualizar(
        gravar=True,
        incluir_antigos=True
    )

    print("\n" + "=" * 60)
    print("PIPELINE CONCLUÍDO COM SUCESSO")
    print("=" * 60)

else:
    print(f"Histórico de {competencia_fechamento} atualizado.")
