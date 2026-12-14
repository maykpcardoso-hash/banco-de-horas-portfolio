"""Cria um fechamento sintético e executa as etapas de Excel e Word."""
from datetime import date
from shutil import copyfile

from openpyxl import load_workbook

from atualizar_tratativas import RAIZ, atualizar
from gerar_relatorio_divgp import gerar

REFERENCIA = date(2026, 11, 1)


def demonstrar():
    # Cria uma pasta exclusiva para cada execução e usa apenas dados gerados aqui.
    pasta = RAIZ / "demo_saida"
    pasta.mkdir(exist_ok=False)
    historico = pasta / "historico"
    fechamento = historico / "2026-11"
    fechamento.mkdir(parents=True)
    (fechamento / "vinculos.csv").write_text(
        "matricula;nome;competencia_fechamento;status_conferencia;saldo_cabecalho_minutos\n"
        "001;Pessoa Fictícia A;2026-11;Conciliado;721\n"
        "002;Pessoa Fictícia B;2026-11;Conciliado;-721\n"
        "003;Pessoa Fictícia C;2026-11;Conciliado;720\n"
        "004;Pessoa Fictícia D;2026-11;Conciliado;-720\n",
        encoding="utf-8",
    )
    (fechamento / "saldos_mensais.csv").write_text(
        "matricula;competencia;saldo_restante_minutos;vencimento\n"
        "001;06/2026;721;31/12/2026\n"
        "002;06/2026;-721;31/12/2026\n"
        "003;07/2026;720;31/01/2027\n"
        "004;07/2026;-720;31/01/2027\n",
        encoding="utf-8",
    )
    excel = pasta / "Tratativas.xlsx"
    copyfile(RAIZ / "exemplos" / "modelo_tratativas.xlsx", excel)
    atualizar(arquivo=excel, pasta=fechamento, gravar=True, incluir_antigos=True)
    wb = load_workbook(excel)
    t = wb["Tratativas"]
    assert [t["C6"].value, t["C7"].value] == ["001", "002"] and t.max_row == 7
    t["H6"] = "Em andamento"
    t["J6"] = "Programar saída antecipada em dia de menor demanda."
    t["K7"] = "Verificar possibilidade de reposição no próximo mês."
    wb.save(excel)
    wb.close()
    atualizar(arquivo=excel, pasta=fechamento, gravar=True, incluir_antigos=True)
    caminho = gerar(["001", "002"], REFERENCIA, excel=excel, historico=historico, saida=pasta)
    print(f"Relatório de exemplo gerado em {caminho}")


if __name__ == "__main__":
    try:
        demonstrar()
    except FileExistsError:
        raise SystemExit("A pasta demo_saida já existe. Renomeie-a antes de rodar novamente.")
