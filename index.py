import argparse
import re
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

MATRICULAS = {
    "Jobson Moura Silva": "00017311",
    "Edmarcos Alves Da Silva": "00064207",
    "Wallace Barbosa Da Silva Junior": "00104498",
    "Flavia De Carvalho Silva": "00065233",
    "Eduardo Melo Santos": "000123456",
    "Edson Shin Iti Shimada": "00034185",
    "IRONE AGUIAR PINHEIRO": "00071972",
    "JORGE RIOS FERREIRA": "03509488",
    "RUBEVALDO DE ARAUJO OLIVEIRA": "00071982",
    "WELDEM CARLOS PENTEADO": "00071067",
    "WILLIAM SOUZA SANTOS": "03525512",
}

# Períodos de sobreaviso dentro de um dia
MADRUGADA = ("00:00", "07:00")
DIA = ("07:01", "18:59")
NOITE = ("19:00", "23:59")

# Código lançado na escala (horas de sobreaviso no dia) -> períodos gerados na carga
CODIGOS = {
    5: [NOITE],
    7: [MADRUGADA],
    12: [MADRUGADA, NOITE],
    17: [DIA, NOITE],
    24: [MADRUGADA, DIA, NOITE],
}

MESES = {
    "janeiro": 1,
    "fevereiro": 2,
    "marco": 3,
    "abril": 4,
    "maio": 5,
    "junho": 6,
    "julho": 7,
    "agosto": 8,
    "setembro": 9,
    "outubro": 10,
    "novembro": 11,
    "dezembro": 12,
}

DIAS_SEMANA = ["seg", "ter", "qua", "qui", "sex", "sab", "dom"]

CABECALHO = [
    "Matrícula",
    "Data Início Sobreaviso",
    "Data Fim Sobreaviso",
    "Hora Início Sobreaviso",
    "Hora Fim Sobreaviso",
]
LARGURAS = {"A": 15, "B": 25, "C": 23, "D": 25, "E": 23}


def normalizar(texto):
    """Remove acentos, espaços extras e caixa para comparar textos."""
    texto = unicodedata.normalize("NFKD", str(texto))
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return " ".join(texto.lower().split())


MATRICULAS_NORM = {normalizar(nome): mat for nome, mat in MATRICULAS.items()}


def detectar_mes_ano(caminho):
    """Extrai mês/ano do nome do arquivo, ex.: '..._Dezembro_26.xlsx' -> (12, 2026)."""
    nome = normalizar(Path(caminho).stem)
    for nome_mes, num in MESES.items():
        m = re.search(nome_mes + r"\D*(\d{2,4})", nome)
        if m:
            ano = int(m.group(1))
            return num, ano + 2000 if ano < 100 else ano
    return None, None


def localizar_cabecalho(ws):
    """Encontra a célula 'COLABORADOR' e devolve (linha, coluna)."""
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and normalizar(c.value) == "colaborador":
                return c.row, c.column
    raise ValueError("Não encontrei a coluna 'COLABORADOR' na escala.")


def ler_escala(caminho, mes, ano):
    wb = load_workbook(caminho, data_only=True)
    ws = wb.active

    lin_cab, col_nome = localizar_cabecalho(ws)

    # Colunas dos dias: números de 1 a 31 na linha do cabeçalho
    colunas_dias = {}
    for col in range(col_nome + 1, ws.max_column + 1):
        v = ws.cell(lin_cab, col).value
        if isinstance(v, (int, float)) and 1 <= int(v) <= 31:
            colunas_dias[col] = int(v)
    if not colunas_dias:
        raise ValueError("Não encontrei os dias do mês no cabeçalho da escala.")

    # Confere o dia da semana (linha logo abaixo dos dias) com o mês/ano informado
    for col, dia in colunas_dias.items():
        sem = ws.cell(lin_cab + 1, col).value
        if isinstance(sem, str) and sem.strip():
            esperado = DIAS_SEMANA[datetime(ano, mes, dia).weekday()]
            if normalizar(sem)[:3] != esperado:
                raise ValueError(
                    f"Dia {dia} está como '{sem}' na escala, mas {dia:02d}/{mes:02d}/{ano} "
                    f"é '{esperado}'. Confira o mês/ano (--mes / --ano)."
                )

    registros, erros = [], []
    for lin in range(lin_cab + 1, ws.max_row + 1):
        nome = ws.cell(lin, col_nome).value
        if not isinstance(nome, str) or not nome.strip():
            continue

        matricula = MATRICULAS_NORM.get(normalizar(nome))
        tem_lancamento = any(
            ws.cell(lin, col).value not in (None, "") for col in colunas_dias
        )
        if matricula is None:
            if tem_lancamento:
                erros.append(
                    f"Linha {lin}: colaborador '{nome.strip()}' sem matrícula em MATRICULAS."
                )
            continue

        for col, dia in colunas_dias.items():
            celula = ws.cell(lin, col)
            valor = celula.value
            if valor in (None, "") or (isinstance(valor, str) and not valor.strip()):
                continue
            try:
                codigo = int(float(str(valor).strip()))
            except ValueError:
                codigo = None
            if codigo not in CODIGOS:
                erros.append(
                    f"Célula {celula.coordinate} ({nome.strip()}, dia {dia}): código '{valor}' desconhecido."
                )
                continue

            data = datetime(ano, mes, dia)
            for inicio, fim in CODIGOS[codigo]:
                registros.append((matricula, data, data, inicio, fim))

    if erros:
        raise ValueError(
            "Problemas encontrados na escala:\n  - " + "\n  - ".join(erros)
        )

    # Ordem da carga: data, hora de início, matrícula
    registros.sort(key=lambda r: (r[1], r[3], r[0]))
    return registros


def gravar_carga(registros, caminho_saida):
    wb = Workbook()
    ws = wb.active
    ws.title = "Sobreaviso Massa"

    ws.append(CABECALHO)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(horizontal="center", vertical="center")

    for matricula, data_ini, data_fim, hora_ini, hora_fim in registros:
        # Todas as colunas são gravadas como texto (formato "@")
        ws.append(
            [
                str(matricula),
                data_ini.strftime("%d/%m/%Y"),
                data_fim.strftime("%d/%m/%Y"),
                str(hora_ini),
                str(hora_fim),
            ]
        )
        linha = ws.max_row
        for col in range(1, 6):
            ws.cell(linha, col).number_format = "@"

    for col, largura in LARGURAS.items():
        ws.column_dimensions[col].width = largura

    wb.save(caminho_saida)


def main():
    parser = argparse.ArgumentParser(
        description="Gera a Carga de Sobreaviso a partir da Escala."
    )
    parser.add_argument("escala", nargs="?", help="Arquivo da escala (.xlsx)")
    parser.add_argument(
        "--mes", type=int, help="Mês da escala (1-12). Padrão: lido do nome do arquivo"
    )
    parser.add_argument(
        "--ano", type=int, help="Ano da escala. Padrão: lido do nome do arquivo"
    )
    parser.add_argument(
        "--saida", help="Arquivo de saída. Padrão: Carga_Sobreaviso_MM_AAAA.xlsx"
    )
    args = parser.parse_args()

    pasta = Path(__file__).resolve().parent
    if args.escala:
        escala = Path(args.escala)
    else:
        candidatos = sorted(
            p
            for p in pasta.glob("Escala Sobreaviso*.xlsx")
            if not p.name.startswith("~$")
        )
        if not candidatos:
            sys.exit("Nenhum arquivo 'Escala Sobreaviso*.xlsx' encontrado na pasta.")
        escala = candidatos[0]

    mes, ano = detectar_mes_ano(escala)
    mes = args.mes or mes
    ano = args.ano or ano
    if not mes or not ano:
        sys.exit(
            "Não consegui identificar mês/ano pelo nome do arquivo. Use --mes e --ano."
        )

    saida = (
        Path(args.saida)
        if args.saida
        else escala.parent / f"Carga_Sobreaviso_{mes:02d}_{ano}.xlsx"
    )

    try:
        registros = ler_escala(escala, mes, ano)
    except ValueError as e:
        sys.exit(f"ERRO: {e}")

    try:
        gravar_carga(registros, saida)
    except PermissionError:
        sys.exit(
            f"ERRO: não consegui salvar '{saida}'. Feche o arquivo no Excel e tente de novo."
        )

    print(f"Escala lida : {escala.name} ({mes:02d}/{ano})")
    print(f"Carga gerada: {saida} ({len(registros)} linhas)")


if __name__ == "__main__":
    main()
