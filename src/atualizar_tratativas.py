"""Execute na raiz do projeto. Sem --gravar, apenas simula."""
import argparse
import csv
import hashlib
import os
import shutil
import tempfile
from datetime import date, datetime
from pathlib import Path
from uuid import uuid4
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
import warnings

# As listas entre abas podem ser salvas como extensões x14 pelo Excel Online.
# Usamos intervalos nomeados para gravar regras padrão do Excel.
LISTAS = (("H", "B", "Status", "UEC_Status", 8),
          ("I", "C", "Conduta", "UEC_Condutas", 15))


def configurar_listas(wb):
    p = wb["Parametros"]
    t = wb["Tratativas"]
    for alvo, fonte, titulo, nome, minimo in LISTAS:
        if str(p[fonte+"5"].value).strip().casefold() != titulo.casefold():
            raise ValueError(f"Confira o cabeçalho {titulo} em Parametros!{fonte}5.")
        valores = []
        for n in range(6, p.max_row+1):
            valor = p[f"{fonte}{n}"].value
            if valor is None or not str(valor).strip():
                continue
            if n != 6+len(valores) or not isinstance(valor, str) or valor.startswith("="):
                raise ValueError(f"Confira as opções de {titulo} em Parametros. Use texto sem linhas vazias.")
            valores.append(valor)
        if len(valores) < minimo or len(set(valores)) != len(valores):
            raise ValueError(f"Confira Parametros!{fonte}6 em diante. Esperadas ao menos {minimo} opções distintas de {titulo}.")
        if alvo == "H" and "Pendente" not in valores:
            raise ValueError("Falta a opção Pendente na coluna Status de Parametros.")
        ref = f"'Parametros'!${fonte}$6:${fonte}${5+len(valores)}"
        wb.defined_names[nome] = DefinedName(nome, attr_text=ref)
    for dv in list(t.data_validations.dataValidation):
        intervalos = list(dv.ranges.ranges)
        if any(r.min_col <= 9 and r.max_col >= 8 and r.max_row >= 6 for r in intervalos):
            if dv.type != "list" or any(r.min_col < 8 or r.max_col > 9 or r.min_row < 6 for r in intervalos):
                raise ValueError("Validação personalizada sobreposta nas colunas H ou I. Confira a planilha.")
            t.data_validations.dataValidation.remove(dv)
    for alvo, _, titulo, nome, _ in LISTAS:
        dv = DataValidation(type="list", formula1=nome, allow_blank=True,
                            showDropDown=False, showErrorMessage=True)
        dv.errorTitle = "Opção inválida"
        dv.error = "Escolha uma opção da lista."
        t.add_data_validation(dv)
        dv.add(f"{alvo}6:{alvo}5005")


def conferir_listas(wb, teste):
    regras = teste["Tratativas"].data_validations.dataValidation
    for alvo, _, titulo, nome, _ in LISTAS:
        if nome not in teste.defined_names or teste.defined_names[nome].attr_text != wb.defined_names[nome].attr_text:
            raise ValueError(f"Falha ao verificar a origem da lista {titulo}.")
        if not any(d.type == "list" and d.formula1 == nome and not d.showDropDown
                   and f"{alvo}6" in d and f"{alvo}5005" in d for d in regras):
            raise ValueError(f"Falha ao verificar a lista {titulo}.")
    if list(wb["Parametros"].values) != list(teste["Parametros"].values):
        raise ValueError("Falha ao conferir as opções de Parametros.")


RAIZ = Path(__file__).resolve().parents[1]
ATUAL = RAIZ / "data" / "processed" / "atual"
EXCEL = Path(os.environ.get("BANCO_HORAS_EXCEL", RAIZ / "data" / "Tratativas.xlsx"))
LIMITE_TRATATIVA_MINUTOS = 12 * 60
CAMPOS = {
    "Saldos": "nome matricula competencia_origem vencimento tipo_saldo saldo_inicial_identificado saldo_restante saldo_restante_minutos ultimo_fechamento status_conferencia id_saldo",
    "Tratativas": "nome matricula competencia_origem vencimento saldo_abertura data_tratativa status_tratativa tipo_conduta descricao_conduta justificativa mes_compensacao data_prevista horas_programadas horas_compensadas data_conclusao observacoes id_saldo id_tratativa tipo_saldo",
}


def ler(pasta, nome):
    with (pasta / nome).open(encoding="utf-8-sig", newline="") as f:
        linhas = list(csv.DictReader(f, delimiter=";"))
    if not linhas:
        raise ValueError(f"{nome} está vazio.")
    return linhas


def mes(valor):
    if isinstance(valor, (date, datetime)):
        return date(valor.year, valor.month, 1)
    for fmt in ("%m/%Y", "%Y-%m", "%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(str(valor).strip(), fmt).date().replace(day=1)
        except ValueError:
            pass
    raise ValueError("Competência inválida ou ausente.")


def data_final(valor):
    if not valor or valor.strip() in ("-", "--"):
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%m/%Y", "%Y-%m"):
        try:
            dt = datetime.strptime(valor.strip(), fmt).date()
            if fmt in ("%m/%Y", "%Y-%m"):
                from calendar import monthrange
                dt = dt.replace(day=monthrange(dt.year, dt.month)[1])
            return dt
        except ValueError:
            pass
    raise ValueError("Confira o formato de vencimento em saldos_mensais.csv.")


def preparar(pasta):
    vinculos = {}
    matriculas_prioritarias = set()
    fechamentos = set()
    for v in ler(pasta, "vinculos.csv"):
        m = v["matricula"].strip()
        if not m or m in vinculos or not v["nome"].strip():
            raise ValueError("Confira matrículas repetidas, vazias ou sem nome em vinculos.csv.")
        try:
            saldo_oficial = int(v["saldo_cabecalho_minutos"])
        except (KeyError, TypeError, ValueError) as erro:
            raise ValueError("Confira a coluna saldo_cabecalho_minutos em vinculos.csv. O saldo oficial deve estar em minutos inteiros.") from erro
        if abs(saldo_oficial) > LIMITE_TRATATIVA_MINUTOS:
            matriculas_prioritarias.add(m)
        vinculos[m] = v
        fechamentos.add(mes(v["competencia_fechamento"]))
    if len(fechamentos) != 1:
        raise ValueError("Há vários fechamentos na pasta atual.")
    fim = fechamentos.pop()
    dados = {}
    for i, s in enumerate(ler(pasta, "saldos_mensais.csv"), 2):
        m = s["matricula"].strip()
        if m not in vinculos:
            raise ValueError(f"Saldo sem vínculo na linha {i}.")
        origem = mes(s["competencia"])
        chave = f"{m}_{origem:%Y%m}"
        if chave in dados:
            raise ValueError(f"Matrícula e competência repetidas na linha {i}. Revise antes de gravar.")
        minutos = int(s["saldo_restante_minutos"])
        idade = (fim.year - origem.year)*12 + fim.month - origem.month
        if idade < 0:
            raise ValueError(f"Competência posterior ao fechamento na linha {i}.")
        h, mi = divmod(abs(minutos), 60)
        texto = ("-" if minutos < 0 else "") + f"{h:03d}:{mi:02d}"
        venc = data_final(s["vencimento"]) if minutos else None
        v = vinculos[m]
        dados[chave] = (idade, [v["nome"].strip(), m, origem, venc,
            "Positivo" if minutos > 0 else "Negativo" if minutos < 0 else "Zerado",
            texto, texto, minutos, fim, v["status_conferencia"].strip(), chave])
    return fim, dados, matriculas_prioritarias


def estrutura(ws):
    campos = CAMPOS[ws.title].split()
    tabela = ws.tables["tbl_" + ws.title.lower()]
    if [ws.cell(5, c).value for c in range(2, len(campos)+2)] != campos:
        raise ValueError(f"Cabeçalhos diferentes do modelo na aba {ws.title}.")
    if not tabela.ref.startswith("B5:"):
        raise ValueError("A tabela precisa começar em B5.")
    return tabela


def escrever(ws, linha, coluna, valor):
    cel = ws.cell(linha, coluna)
    cel.value = valor
    if isinstance(valor, str):
        cel.data_type = "s"


def adicionar(ws, tabela, linha, valores):
    if linha > 5005 and ws.title == "Tratativas":
        raise ValueError("Amplie as listas suspensas antes de exceder 5.000 tratativas.")
    for c, valor in enumerate(valores, 2):
        ws.cell(linha, c)._style = ws.cell(6, c)._style
        escrever(ws, linha, c, valor)
    fim = ws.cell(linha, len(valores)+1).column_letter
    tabela.ref = f"B5:{fim}{linha}"
    if tabela.autoFilter:
        tabela.autoFilter.ref = tabela.ref


def registros(ws):
    for r in range(6, ws.max_row+1):
        if any(c.value is not None for c in ws[r][1:]):
            yield r


def digest(p):
    return hashlib.sha256(p.read_bytes()).digest()


def atualizar(arquivo=EXCEL, pasta=ATUAL, gravar=False, incluir_antigos=False):
    fim, dados, matriculas_prioritarias = preparar(pasta)
    if not arquivo.is_file():
        raise FileNotFoundError(f"Confira a sincronização do armazenamento local. Arquivo ausente: {arquivo}")
    trava = arquivo.with_name("~$" + arquivo.name)
    if gravar and trava.exists():
        raise ValueError("Feche a planilha no Excel e aguarde a sincronização.")
    assinatura = digest(arquivo)
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", message="Data Validation extension is not supported and will be removed", category=UserWarning)
        warnings.filterwarnings("error", message="(?!Data Validation).*extension is not supported", category=UserWarning)
        wb = load_workbook(arquivo)
    s, t = wb["Saldos"], wb["Tratativas"]
    ts, tt = estrutura(s), estrutura(t)
    configurar_listas(wb)
    print("Listas de status e conduta preparadas em memória a partir de Parametros.")
    antigos, tratados, ids = {}, set(), set()
    for r in registros(s):
        k = s[f"L{r}"].value
        if not k or k in antigos or mes(s[f"J{r}"].value) > fim:
            raise ValueError(f"Saldo inválido, duplicado ou mais recente na linha {r}.")
        antigos[k] = r
    for r in registros(t):
        k, uid = t[f"R{r}"].value, t[f"S{r}"].value
        if k not in antigos or not uid or uid in ids:
            raise ValueError(f"Confira os identificadores na linha {r} de Tratativas. Nenhum registro foi apagado.")
        tratados.add(k)
        ids.add(uid)
    rs, rt = max(antigos.values(), default=5), max(registros(t), default=5)
    novos = alterados = abertas = fora = sem_data = 0
    futuros = anteriores = sem_data_antigos = candidatos = 0
    fora_do_recorte = 0
    for k, (idade, vals) in dados.items():
        saldo = vals[7]
        prioritario = vals[1] in matriculas_prioritarias
        # O fechamento é mensal. A competência seguinte inicia o novo ciclo.
        futuro = vals[3] is not None and mes(vals[3]) > fim
        if saldo and idade >= 6:
            fora += 1
            if vals[3] is None:
                sem_data_antigos += 1
            elif futuro:
                futuros += 1
                if prioritario and k not in tratados:
                    candidatos += 1
            else:
                anteriores += 1
        if saldo and vals[3] is None:
            sem_data += 1
        if k in antigos:
            r = antigos[k]
            mudou = False
            for c in (2, 5, 6, 8, 9, 10, 11):
                valor = vals[c-2]
                if c == 5 and valor is None:
                    continue
                antes = s.cell(r, c).value
                if isinstance(antes, datetime):
                    antes = antes.date()
                if antes != valor:
                    escrever(s, r, c, valor)
                    mudou = True
            alterados += int(mudou)
        elif saldo:
            rs += 1
            adicionar(s, ts, rs, vals)
            novos += 1
        elegivel = saldo != 0 and (idade < 6 or (incluir_antigos and futuro))
        if elegivel and k not in tratados and not prioritario:
            fora_do_recorte += 1
        if elegivel and k not in tratados and prioritario:
            rt += 1
            adicionar(t, tt, rt, vals[:4]+[vals[5], None, "Pendente"]+[None]*9+[k, uuid4().hex, vals[4]])
            abertas += 1
    ausentes = len(antigos.keys() - dados.keys())
    print(f"Fechamento: {fim:%m/%Y} | Saldos novos: {novos} | Atualizados: {alterados}")
    print(f"Vínculos acima de 12h em módulo no fechamento: {len(matriculas_prioritarias)}")
    print(f"Parcelas aptas pela data, sem tratativa, fora do limite de abertura: {fora_do_recorte}")
    print(f"Novas tratativas: {abertas} | Tratativas preservadas: {len(ids)}")
    print(f"Fora dos seis meses: {fora} saldos não zerados")
    print(f"  Vencimento após o fechamento: {futuros}")
    print(f"  Vencimento até o fechamento: {anteriores}")
    print(f"  Sem data de vencimento: {sem_data_antigos}")
    print(f"Antigos prioritários com vencimento futuro e sem tratativa antes desta execução: {candidatos}")
    print("Inclusão de antigos com vencimento futuro:", "ativada" if incluir_antigos else "desativada")
    print(f"Total sem vencimento: {sem_data} | Anteriores ausentes no CSV e mantidos: {ausentes}")
    if not gravar or not (novos or alterados or abertas):
        print("SIMULAÇÃO: nada foi gravado." if not gravar else "Sem mudanças. Arquivo preservado.")
        return
    with tempfile.TemporaryDirectory(dir=arquivo.parent) as temp:
        destino = Path(temp) / arquivo.name
        wb.save(destino)
        teste = load_workbook(destino)
        for ws in (s, t):
            copia = teste[ws.title]
            if estrutura(copia).ref != estrutura(ws).ref or list(copia.values) != list(ws.values):
                # O Excel devolve datas como datetime à meia-noite.
                def normalizar(w):
                    return [[x.date() if isinstance(x, datetime) and x.time() == datetime.min.time() else x
                             for x in linha] for linha in w.values]
                if estrutura(copia).ref != estrutura(ws).ref or normalizar(copia) != normalizar(ws):
                    raise ValueError("Falha na verificação da cópia. Original preservado.")
        conferir_listas(wb, teste)
        teste.close()
        backups = arquivo.parent / "Backups"
        backups.mkdir(exist_ok=True)
        backup = backups / f"{arquivo.stem}_{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx"
        shutil.copy2(arquivo, backup)
        if trava.exists() or digest(backup) != assinatura or digest(arquivo) != assinatura:
            raise ValueError("O Excel mudou durante o processamento. Aguarde a sincronização e tente de novo.")
        os.replace(destino, arquivo)
        print(f"Planilha atualizada. Cópia de segurança: {backup}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--gravar", action="store_true", help="Faz backup e grava as mudanças.")
    parser.add_argument("--incluir-antigos", action="store_true",
                        help="Inclui também saldos antigos com vencimento posterior ao mês de fechamento.")
    parser.add_argument("--excel", type=Path, default=EXCEL, help="Caminho alternativo da planilha")
    args = parser.parse_args()
    try:
        atualizar(arquivo=args.excel, gravar=args.gravar, incluir_antigos=args.incluir_antigos)
    except (OSError, ValueError, KeyError, BadZipFile, UserWarning) as erro:
        parser.exit(1, f"Atualização interrompida: {erro}\n")
