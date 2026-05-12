import glob
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from config import (
    CAPACIDADE_EIXOS,
    DOMINIOS_SOCIEDADE_CIVIL,
    PASTA_DADOS,
    ARQUIVO_RELATORIO,
    ARQUIVO_PLANILHA,
    COLUNA_INGRESSO,
    COLUNA_EMAIL,
    COLUNA_NOME,
    COLUNA_SOBRENOME,
    COLUNA_PAGAMENTO,
    PAGAMENTO_APROVADO,
    PAGAMENTO_CANCELADO,
    COLUNA_REPRESENTACAO,
    COLUNA_SEXO,
    COLUNA_ORIENTACAO,
    COLUNA_RACA,
    COLUNA_PCD,
    COLUNA_PCD_TIPO,
    COLUNA_PCD_AUXILIO,
    PCD_SIM,
)

COR_GOVERNO = "D6E4F0"        # azul claro
COR_SOCIEDADE = "D5F5E3"      # verde claro
COR_INDEFINIDO = "FDEBD0"     # laranja claro
COR_CANCELADO = "FADBD8"      # vermelho claro
COR_CABECALHO = "2E4057"      # azul escuro
COR_CABECALHO_FONT = "FFFFFF"


def carregar_planilha():
    arquivos = glob.glob(f"{PASTA_DADOS}/*.xlsx") + glob.glob(f"{PASTA_DADOS}/*.csv")
    if not arquivos:
        raise FileNotFoundError(
            f"Nenhuma planilha encontrada em '{PASTA_DADOS}/'. "
            "Coloque o arquivo .xlsx ou .csv exportado do Sympla nessa pasta."
        )
    arquivo = arquivos[0]
    print(f"Carregando: {arquivo}")
    if arquivo.endswith(".csv"):
        return pd.read_csv(arquivo, encoding="utf-8-sig")
    return pd.read_excel(arquivo)


def classificar_email(email: str) -> str:
    if not isinstance(email, str) or "@" not in email:
        return "Indefinido"
    dominio = email.strip().lower().split("@")[-1]
    if dominio in DOMINIOS_SOCIEDADE_CIVIL:
        return "Sociedade Civil"
    return "Governo"


def analisar_eixos(df: pd.DataFrame) -> dict:
    contagem = df[COLUNA_INGRESSO].value_counts().to_dict()
    resultado = {}
    for eixo, capacidade in CAPACIDADE_EIXOS.items():
        inscritos = contagem.get(eixo, 0)
        resultado[eixo] = {
            "inscritos": inscritos,
            "capacidade": capacidade,
            "disponiveis": capacidade - inscritos,
        }
    return resultado


def analisar_emails(df: pd.DataFrame) -> dict:
    df = df.copy()
    df["tipo_email"] = df[COLUNA_EMAIL].apply(classificar_email)
    contagem = df["tipo_email"].value_counts().to_dict()
    detalhe = df.groupby("tipo_email")[COLUNA_EMAIL].apply(list).to_dict()
    return {"contagem": contagem, "detalhe": detalhe}


def gerar_relatorio_txt(df: pd.DataFrame, eixos: dict, emails: dict, cancelados: pd.DataFrame) -> str:
    linhas = []
    sep = "=" * 52

    linhas.append(sep)
    linhas.append(" RELATÓRIO DE INSCRIÇÕES — ODS EVENTO")
    linhas.append(sep)
    linhas.append(f"Total de inscritos (Aprovados): {len(df)}")
    linhas.append(f"Total de cancelados:            {len(cancelados)}\n")

    linhas.append("--- CANCELADOS POR EIXO ---")
    cancelados_por_eixo = cancelados[COLUNA_INGRESSO].value_counts().to_dict()
    for eixo in CAPACIDADE_EIXOS:
        qtd = cancelados_por_eixo.get(eixo, 0)
        linhas.append(f"{eixo:<10} | Cancelados: {qtd:>3}")
    linhas.append("")

    linhas.append("--- VAGAS POR EIXO ---")
    for eixo, dados in eixos.items():
        status = "OK" if dados["disponiveis"] >= 0 else "EXCEDIDO"
        linhas.append(
            f"{eixo:<10} | Inscritos: {dados['inscritos']:>3} / {dados['capacidade']:>3}"
            f" | Disponíveis: {dados['disponiveis']:>3}  [{status}]"
        )

    linhas.append("")
    linhas.append("--- TIPO DE REPRESENTAÇÃO (campo declarado) ---")
    if COLUNA_REPRESENTACAO in df.columns:
        for valor, qtd in df[COLUNA_REPRESENTACAO].value_counts(dropna=False).items():
            rotulo = valor if pd.notna(valor) else "Não informado"
            linhas.append(f"{rotulo:<25}: {qtd}")
    else:
        linhas.append("  Coluna não encontrada na planilha.")

    linhas.append("")
    linhas.append("--- CLASSIFICAÇÃO POR E-MAIL (comparativo) ---")
    for tipo, qtd in sorted(emails["contagem"].items()):
        linhas.append(f"{tipo:<25}: {qtd}")

    linhas.append("")
    linhas.append("--- INSCRITOS DO GOVERNO ---")
    gov = emails["detalhe"].get("Governo", [])
    if gov:
        for email in sorted(gov):
            row = df[df[COLUNA_EMAIL] == email]
            nome = f"{row[COLUNA_NOME].values[0]} {row[COLUNA_SOBRENOME].values[0]}" if len(row) > 0 else "—"
            linhas.append(f"  {nome:<40} {email}")
    else:
        linhas.append("  Nenhum inscrito com e-mail governamental.")

    linhas.append(sep)
    return "\n".join(linhas)


def _estilo_cabecalho(ws, row, ncols):
    for col in range(1, ncols + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = Font(bold=True, color=COR_CABECALHO_FONT)
        cell.fill = PatternFill("solid", fgColor=COR_CABECALHO)
        cell.alignment = Alignment(horizontal="center", vertical="center")


def _ajustar_colunas(ws):
    for col in ws.columns:
        max_len = max((len(str(c.value)) for c in col if c.value), default=10)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 50)


def _cor_tipo(tipo: str) -> str:
    return {"Governo": COR_GOVERNO, "Sociedade Civil": COR_SOCIEDADE}.get(tipo, COR_INDEFINIDO)


def gerar_planilha(df: pd.DataFrame, eixos: dict, cancelados: pd.DataFrame):
    """Gera o arquivo Excel com múltiplas abas."""
    df = df.copy()
    df["Tipo de Participante"] = df[COLUNA_EMAIL].apply(classificar_email)
    df["Nome Completo"] = df[COLUNA_NOME].str.strip() + " " + df[COLUNA_SOBRENOME].str.strip()

    cancelados = cancelados.copy()
    cancelados["Tipo de Participante"] = cancelados[COLUNA_EMAIL].apply(classificar_email)
    cancelados["Nome Completo"] = cancelados[COLUNA_NOME].str.strip() + " " + cancelados[COLUNA_SOBRENOME].str.strip()

    with pd.ExcelWriter(ARQUIVO_PLANILHA, engine="openpyxl") as writer:
        _aba_resumo(writer, eixos, df, cancelados)
        _aba_inscritos(writer, df)
        _aba_por_tipo(writer, df, "Governo")
        _aba_por_tipo(writer, df, "Sociedade Civil")
        _aba_por_tipo(writer, df, "Indefinido")
        _aba_cancelados(writer, cancelados)
        _aba_perfil(writer, df)

    print(f"Planilha salva em: {ARQUIVO_PLANILHA}")


def _aba_resumo(writer, eixos: dict, df: pd.DataFrame, cancelados: pd.DataFrame):
    wb = writer.book
    ws = wb.create_sheet("Resumo", 0)

    # Título
    ws.append(["RELATÓRIO DE INSCRIÇÕES — ODS EVENTO"])
    ws["A1"].font = Font(bold=True, size=14)
    ws.append([])

    # Totais gerais
    ws.append(["TOTAIS GERAIS", ""])
    ws["A3"].font = Font(bold=True)
    ws.append(["Total de inscritos (Aprovados)", len(df)])
    ws.append(["Total de cancelados", len(cancelados)])

    contagem_tipo = df["Tipo de Participante"].value_counts()
    ws.append(["Governo", contagem_tipo.get("Governo", 0)])
    ws.append(["Sociedade Civil", contagem_tipo.get("Sociedade Civil", 0)])
    ws.append(["Indefinido", contagem_tipo.get("Indefinido", 0)])
    ws.append([])

    # Vagas por eixo
    ws.append(["VAGAS POR EIXO", "Inscritos", "Capacidade", "Disponíveis", "Status"])
    _estilo_cabecalho(ws, ws.max_row, 5)

    cancelados_por_eixo = cancelados[COLUNA_INGRESSO].value_counts().to_dict()
    for eixo, dados in eixos.items():
        status = "OK" if dados["disponiveis"] >= 0 else "EXCEDIDO"
        ws.append([eixo, dados["inscritos"], dados["capacidade"], dados["disponiveis"], status])
    ws.append([])

    # Tipo de Representação (declarado pelo inscrito)
    ws.append(["TIPO DE REPRESENTAÇÃO (declarado)", "Quantidade"])
    _estilo_cabecalho(ws, ws.max_row, 2)
    if COLUNA_REPRESENTACAO in df.columns:
        for valor, qtd in df[COLUNA_REPRESENTACAO].value_counts(dropna=False).items():
            rotulo = valor if pd.notna(valor) else "Não informado"
            ws.append([rotulo, int(qtd)])
    else:
        ws.append(["Coluna não encontrada na planilha.", ""])
    ws.append([])

    # Classificação por e-mail (comparativo)
    ws.append(["CLASSIFICAÇÃO POR E-MAIL (comparativo)", "Quantidade"])
    _estilo_cabecalho(ws, ws.max_row, 2)
    contagem_email = df["Tipo de Participante"].value_counts().to_dict()
    for tipo in ["Governo", "Sociedade Civil", "Indefinido"]:
        ws.append([tipo, contagem_email.get(tipo, 0)])
    ws.append([])

    # Cancelados por eixo
    ws.append(["CANCELADOS POR EIXO", "Quantidade"])
    _estilo_cabecalho(ws, ws.max_row, 2)
    for eixo in CAPACIDADE_EIXOS:
        ws.append([eixo, cancelados_por_eixo.get(eixo, 0)])

    _ajustar_colunas(ws)


def _colunas_inscritos():
    return ["Nome Completo", COLUNA_INGRESSO, "Tipo de Participante", COLUNA_EMAIL, COLUNA_PAGAMENTO]


def _aba_inscritos(writer, df: pd.DataFrame):
    cols = _colunas_inscritos()
    out = df[cols].sort_values(["Tipo de Participante", COLUNA_INGRESSO, "Nome Completo"])
    out.to_excel(writer, sheet_name="Todos os Inscritos", index=False)

    ws = writer.sheets["Todos os Inscritos"]
    _estilo_cabecalho(ws, 1, len(cols))

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        tipo = row[2].value  # coluna Tipo de Participante
        cor = _cor_tipo(tipo)
        for cell in row:
            cell.fill = PatternFill("solid", fgColor=cor)

    _ajustar_colunas(ws)


def _aba_por_tipo(writer, df: pd.DataFrame, tipo: str):
    cols = _colunas_inscritos()
    filtrado = df[df["Tipo de Participante"] == tipo][cols].sort_values([COLUNA_INGRESSO, "Nome Completo"])
    if filtrado.empty:
        return
    nome_aba = tipo[:31]  # limite de 31 chars do Excel
    filtrado.to_excel(writer, sheet_name=nome_aba, index=False)

    ws = writer.sheets[nome_aba]
    _estilo_cabecalho(ws, 1, len(cols))
    cor = _cor_tipo(tipo)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.fill = PatternFill("solid", fgColor=cor)

    _ajustar_colunas(ws)


def _aba_perfil(writer, df: pd.DataFrame):
    wb = writer.book
    ws = wb.create_sheet("Perfil dos Inscritos")

    colunas_perfil = [COLUNA_SEXO, COLUNA_ORIENTACAO, COLUNA_RACA, COLUNA_PCD]
    colunas_presentes = [c for c in colunas_perfil if c in df.columns]

    linha = 1

    def _titulo(texto, cor="2E4057"):
        ws.cell(row=linha, column=1, value=texto).font = Font(bold=True, size=12, color="FFFFFF")
        ws.cell(row=linha, column=1).fill = PatternFill("solid", fgColor=cor)
        ws.merge_cells(start_row=linha, start_column=1, end_row=linha, end_column=3)

    def _cab(col1, col2):
        for col, val in enumerate([col1, col2], start=1):
            cell = ws.cell(row=linha, column=col, value=val)
            cell.font = Font(bold=True, color=COR_CABECALHO_FONT)
            cell.fill = PatternFill("solid", fgColor=COR_CABECALHO)

    # --- Contagens por campo ---
    for coluna in colunas_presentes:
        _titulo(f"Distribuição: {coluna}")
        linha += 1
        _cab("Valor", "Quantidade")
        linha += 1
        for valor, qtd in df[coluna].value_counts(dropna=False).items():
            rotulo = valor if pd.notna(valor) else "Não informado"
            ws.cell(row=linha, column=1, value=rotulo)
            ws.cell(row=linha, column=2, value=int(qtd))
            linha += 1
        linha += 1  # linha em branco entre seções

    # --- Pessoas com deficiência ---
    _titulo("Pessoas com Deficiência", cor="6C3483")
    linha += 1

    pcd_col_presente = COLUNA_PCD in df.columns
    if not pcd_col_presente:
        ws.cell(row=linha, column=1, value="Coluna não encontrada na planilha.")
        linha += 1
    else:
        pcds = df[df[COLUNA_PCD].astype(str).str.strip().str.lower() == PCD_SIM.lower()].copy()

        ws.cell(row=linha, column=1, value=f"Total de PCDs: {len(pcds)}")
        ws.cell(row=linha, column=1).font = Font(bold=True)
        linha += 1
        linha += 1

        if pcds.empty:
            ws.cell(row=linha, column=1, value="Nenhuma pessoa com deficiência inscrita.")
            linha += 1
        else:
            cabecalhos = ["Nome Completo", "Tipo de ingresso", "Tipo de deficiência", "Auxílio necessário"]
            for col, cab in enumerate(cabecalhos, start=1):
                cell = ws.cell(row=linha, column=col, value=cab)
                cell.font = Font(bold=True, color=COR_CABECALHO_FONT)
                cell.fill = PatternFill("solid", fgColor=COR_CABECALHO)
            linha += 1

            for _, row in pcds.sort_values("Nome Completo").iterrows():
                tipo_def = row.get(COLUNA_PCD_TIPO, "") if COLUNA_PCD_TIPO in pcds.columns else ""
                auxilio = row.get(COLUNA_PCD_AUXILIO, "") if COLUNA_PCD_AUXILIO in pcds.columns else ""
                ws.cell(row=linha, column=1, value=row["Nome Completo"])
                ws.cell(row=linha, column=2, value=row[COLUNA_INGRESSO])
                ws.cell(row=linha, column=3, value=tipo_def if pd.notna(tipo_def) else "")
                ws.cell(row=linha, column=4, value=auxilio if pd.notna(auxilio) else "")
                for col in range(1, 5):
                    ws.cell(row=linha, column=col).fill = PatternFill("solid", fgColor="E8DAEF")
                linha += 1

    _ajustar_colunas(ws)


def _aba_cancelados(writer, cancelados: pd.DataFrame):
    if cancelados.empty:
        return
    cols = ["Nome Completo", COLUNA_INGRESSO, "Tipo de Participante", COLUNA_EMAIL, COLUNA_PAGAMENTO]
    out = cancelados[cols].sort_values([COLUNA_INGRESSO, "Nome Completo"])
    out.to_excel(writer, sheet_name="Cancelados", index=False)

    ws = writer.sheets["Cancelados"]
    _estilo_cabecalho(ws, 1, len(cols))
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.fill = PatternFill("solid", fgColor=COR_CANCELADO)

    _ajustar_colunas(ws)


def main():
    df = carregar_planilha()

    colunas_necessarias = [COLUNA_INGRESSO, COLUNA_EMAIL, COLUNA_NOME, COLUNA_SOBRENOME, COLUNA_PAGAMENTO]
    faltando = [c for c in colunas_necessarias if c not in df.columns]
    if faltando:
        print(f"\nColunas encontradas na planilha: {list(df.columns)}")
        print(
            f"\nATENÇÃO: As seguintes colunas não foram encontradas: {faltando}\n"
            "Ajuste os nomes em config.py para corresponder aos cabeçalhos reais da planilha do Sympla."
        )
        return

    cancelados = df[df[COLUNA_PAGAMENTO] == PAGAMENTO_CANCELADO]
    df = df[df[COLUNA_PAGAMENTO] == PAGAMENTO_APROVADO]

    eixos = analisar_eixos(df)
    emails = analisar_emails(df)

    relatorio = gerar_relatorio_txt(df, eixos, emails, cancelados)
    print("\n" + relatorio)

    with open(ARQUIVO_RELATORIO, "w", encoding="utf-8") as f:
        f.write(relatorio)
    print(f"Relatório TXT salvo em: {ARQUIVO_RELATORIO}")

    gerar_planilha(df, eixos, cancelados)


if __name__ == "__main__":
    main()
