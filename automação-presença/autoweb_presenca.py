import csv
import glob
from io import StringIO
import math
import os
import re
import pandas as pd


def encontrar_ultimo_csv():
    """Encontra o arquivo CSV mais recente no mesmo diretório onde o script está salvo."""
    diretorio_script = os.path.dirname(os.path.abspath(__file__))
    padrao_busca = os.path.join(diretorio_script, "*.csv")

    arquivos_csv = glob.glob(padrao_busca)
    if not arquivos_csv:
        return None
    # Retorna o arquivo modificado mais recentemente
    return max(arquivos_csv, key=os.path.getmtime)


def converter_para_minutos(tempo_str):
    """Converte formato '1h 31m 55s' em minutos inteiros arredondados para cima."""
    if not isinstance(tempo_str, str) or pd.isna(tempo_str):
        return 0
    horas = re.search(r"(\d+)\s*h", tempo_str)
    minutos = re.search(r"(\d+)\s*m", tempo_str)
    segundos = re.search(r"(\d+)\s*s", tempo_str)

    h = int(horas.group(1)) if horas else 0
    m = int(minutos.group(1)) if minutos else 0
    s = int(segundos.group(1)) if segundos else 0

    total_segundos = (h * 3600) + (m * 60) + s
    return math.ceil(total_segundos / 60)


def extrair_mes(data_str):
    """Converte a data para o nome do mês por extenso."""
    meses = {
        1: "Janeiro",
        2: "Fevereiro",
        3: "Março",
        4: "Abril",
        5: "Maio",
        6: "Junho",
        7: "Julho",
        8: "Agosto",
        9: "Setembro",
        10: "Outubro",
        11: "Novembro",
        12: "Dezembro",
    }
    try:
        data_dt = pd.to_datetime(data_str, dayfirst=True, errors="coerce")
        if not pd.isna(data_dt):
            return meses.get(data_dt.month, "")
    except Exception:
        pass
    return ""


def processar_relatorio_teams(caminho_csv):
    if not caminho_csv or not os.path.exists(caminho_csv):
        print("❌ Nenhum arquivo CSV encontrado na pasta do script!")
        return

    print(
        f"📄 Processando arquivo: '{os.path.basename(caminho_csv)}'..."
    )

    # Detecta codificação (UTF-16 ou UTF-8)
    encoding = "utf-16"
    try:
        with open(caminho_csv, "r", encoding=encoding) as f:
            lines = f.readlines()
    except Exception:
        encoding = "utf-8"
        with open(caminho_csv, "r", encoding=encoding) as f:
            lines = f.readlines()

    titulo_evento = "Treinamento Técnico"
    data_evento = ""
    carga_horaria = ""

    # 1. Extrai Metadados do Resumo
    for line in lines:
        if "Título da reunião" in line:
            partes = line.split("\t")
            if len(partes) > 1:
                titulo_evento = partes[1].strip()
        elif "Hora de início" in line:
            partes = line.split("\t")
            if len(partes) > 1:
                data_bruta = partes[1].strip().split(",")[0]
                try:
                    dt = pd.to_datetime(data_bruta, errors="coerce")
                    data_evento = (
                        dt.strftime("%d/%m/%Y") if not pd.isna(dt) else data_bruta
                    )
                except Exception:
                    data_evento = data_bruta
        elif "Duração da reunião" in line:
            partes = line.split("\t")
            if len(partes) > 1:
                carga_horaria = partes[1].strip()

    mes_evento = extrair_mes(data_evento)

    # 2. Isola exclusivamente a Seção 2 (Participantes)
    linhas_participantes = []
    em_participantes = False

    for line in lines:
        if "2. Participantes" in line or (
            "Nome" in line and "Email" in line and "Duração da Reunião" in line
        ):
            em_participantes = True
            if "2. Participantes" in line:
                continue

        if em_participantes:
            # Para ao encontrar a Seção 3 (Atividades In-Meeting)
            if "3. Atividades In-Meeting" in line or (
                line.startswith("3.") and "\t" not in line
            ):
                break
            if line.strip():
                linhas_participantes.append(line)

    if not linhas_participantes:
        print("❌ Erro: Tabela de participantes não encontrada no arquivo.")
        return

    # Converte para DataFrame do Pandas
    conteudo_tsv = "".join(linhas_participantes)
    df = pd.read_csv(StringIO(conteudo_tsv), sep="\t")
    df.columns = [col.strip() for col in df.columns]

    if "Nome" not in df.columns:
        print(f"❌ Colunas encontradas: {list(df.columns)}")
        print("Erro: A coluna 'Nome' não foi identificada corretamente.")
        return

    # Limpeza e remoção de duplicatas (mantendo a primeira entrada)
    df = df.dropna(subset=["Nome"]).copy()
    df = df.drop_duplicates(subset=["Nome"]).copy()

    # Trata e-mails
    col_email = "Email" if "Email" in df.columns else "E-mail"
    if col_email in df.columns:
        df[col_email] = df[col_email].fillna("(Sem e-mail)")
        df[col_email] = df[col_email].apply(
            lambda x: "(Sem e-mail)" if str(x).strip() == "" else x
        )
    else:
        df["Email"] = "(Sem e-mail)"
        col_email = "Email"

    # Converte Duração em Minutos
    col_duracao = (
        "Duração da Reunião"
        if "Duração da Reunião" in df.columns
        else "Duração"
    )
    if col_duracao in df.columns:
        df["Minutos de permanência"] = df[col_duracao].apply(
            converter_para_minutos
        )
    else:
        df["Minutos de permanência"] = 0

    # Separar Verificados vs Não Verificados
    verificados = df[
        ~df["Nome"].str.contains("Não verificado", case=False, na=False)
    ].copy()
    nao_verificados = df[
        df["Nome"].str.contains("Não verificado", case=False, na=False)
    ].copy()

    # Ordena alfabeticamente os verificados
    verificados["sort_key"] = verificados["Nome"].astype(str).str.lower()
    verificados = verificados.sort_values(by="sort_key").drop(
        columns=["sort_key"]
    )

    # Reúne colocando Não Verificados ao final
    df_final = pd.concat([verificados, nao_verificados], ignore_index=True)

    # Monta a estrutura final das 7 colunas do controle
    df_controle = pd.DataFrame(
        {
            "Nome": df_final["Nome"],
            "Inscrições": df_final[col_email],
            "Treinamento / Evento": titulo_evento,
            "Minutos de permanência": df_final["Minutos de permanência"],
            "Data da realização do evento": data_evento,
            "Carga horária": carga_horaria,
            "Mês da realização do evento": mes_evento,
        }
    )

    # Define o caminho de saída para salvar dentro da mesma pasta do script
    diretorio_script = os.path.dirname(os.path.abspath(__file__))

    # Salva em Excel (.xlsx)
    nome_saida_excel = os.path.join(diretorio_script, "controle_presenca.xlsx")
    df_controle.to_excel(nome_saida_excel, index=False)

    # Salva em Bloco de Notas (.txt)
    caminho_txt = os.path.join(diretorio_script, "copiar_e_colar.txt")
    with open(caminho_txt, "w", encoding="utf-8") as f:
        f.write("=== NOMES ===\n")
        f.write("\n".join(df_controle["Nome"].astype(str)))
        f.write("\n\n=== EMAILS (INSCRIÇÕES) ===\n")
        f.write("\n".join(df_controle["Inscrições"].astype(str)))

    print("\n" + "=" * 50)
    print(" ✅ PROCESSAMENTO CONCLUÍDO COM SUCESSO!")
    print("=" * 50)
    print(f"📊 Planilha gerada em: {nome_saida_excel}")
    print(f"📝 Bloco de textos em: {caminho_txt}")
    print(f"👥 Total de participantes: {len(df_controle)}")
    print("=" * 50)


# ----------------------------------------------------------------------
# EXECUÇÃO DO SCRIPT
# ----------------------------------------------------------------------
if __name__ == "__main__":
    # Localiza automaticamente o último CSV na pasta do script
    arquivo_csv = encontrar_ultimo_csv()
    processar_relatorio_teams(arquivo_csv)