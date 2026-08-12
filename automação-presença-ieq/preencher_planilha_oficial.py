import csv
from datetime import date, datetime
import glob
from io import StringIO
import os
import re
import unicodedata
import openpyxl
import pandas as pd

# Mapeamento de meses em português para normalização de datas
MESES_PT = {
    'jan': '01',
    'fev': '02',
    'mar': '03',
    'abr': '04',
    'mai': '05',
    'jun': '06',
    'jul': '07',
    'ago': '08',
    'set': '09',
    'out': '10',
    'nov': '11',
    'dez': '12',
}


def remover_acentos_e_limpar(texto):
    """Remove acentos, sufixos comuns do Teams, parênteses e caracteres especiais."""
    if not texto or pd.isna(texto):
        return ''

    str_texto = str(texto)

    # 1. Remove qualquer texto dentro de parênteses (ex: "(Não verificado)", "(Externo)", "(ULTRACARGO)")
    str_texto = re.sub(r'\(.*?\)', '', str_texto)

    # 2. Normaliza unicode para remover acentos (ex: Rômulo -> Romulo, ALBÉRICO -> ALBERICO)
    str_texto = unicodedata.normalize('NFD', str_texto)
    str_texto = ''.join(c for c in str_texto if unicodedata.category(c) != 'Mn')

    # 3. Mantém apenas letras e espaços
    str_texto = re.sub(r'[^a-zA-Z\s]', '', str_texto)

    return ' '.join(str_texto.lower().split())


def alunos_sao_equivalentes(nome_teams_raw, nome_planilha_raw):
    """Verifica se o nome registrado no Teams corresponde ao aluno cadastrado na planilha."""
    nome_teams = remover_acentos_e_limpar(nome_teams_raw)
    nome_planilha = remover_acentos_e_limpar(nome_planilha_raw)

    if not nome_teams or not nome_planilha:
        return False

    # 1. Comparação Direta Total ou Contenção Completa
    if (
        nome_teams == nome_planilha
        or nome_teams in nome_planilha
        or nome_planilha in nome_teams
    ):
        return True

    tokens_teams = nome_teams.split()
    tokens_planilha = nome_planilha.split()

    if not tokens_teams or not tokens_planilha:
        return False

    # 2. Todos os termos digitados no Teams pertencem ao nome da planilha (ex: "Pedro Suzano" em "Pedro Suzano Souza")
    if all(t in tokens_planilha for t in tokens_teams):
        return True

    primeiro_nome_teams = tokens_teams[0]
    primeiro_nome_planilha = tokens_planilha[0]

    # 3. Se o Primeiro Nome for idêntico e houver pelo menos UM sobrenome coincidente
    if primeiro_nome_teams == primeiro_nome_planilha:
        sobrenomes_teams = set(tokens_teams[1:])
        sobrenomes_planilha = set(tokens_planilha[1:])

        # Se houver interseção entre os sobrenomes (ex: Pedro Henrique vs Pedro Suzano Souza -> se compartilham algum sobrenome)
        if sobrenomes_teams & sobrenomes_planilha:
            return True

        # Se o aluno só entrou com o Primeiro Nome no Teams e o primeiro nome for longo/específico (>= 4 letras)
        if len(tokens_teams) == 1 and len(primeiro_nome_teams) >= 4:
            return True

    return False


def converter_duracao_para_minutos(texto_duracao):
    """Converte textos de duração do Teams (ex: '3h 34m 38s', '45m 12s') para minutos decimais."""
    if not texto_duracao or pd.isna(texto_duracao):
        return 0.0

    texto = str(texto_duracao).strip().lower()

    horas = re.search(r'(\d+)\s*h', texto)
    minutos = re.search(r'(\d+)\s*m', texto)
    segundos = re.search(r'(\d+)\s*s', texto)

    h = int(horas.group(1)) if horas else 0
    m = int(minutos.group(1)) if minutos else 0
    s = int(segundos.group(1)) if segundos else 0

    return (h * 60) + m + (s / 60.0)


def normalizar_data(val, ano_padrao='2026'):
    """Converte datas em múltiplos formatos para 'YYYY-MM-DD'."""
    if val is None:
        return None

    if isinstance(val, (datetime, date)):
        return val.strftime('%Y-%m-%d')

    val_str = str(val).strip().lower()

    if val_str.startswith('='):
        return None

    # Padrão ISO: AAAA-MM-DD
    match_iso = re.search(r'(\d{4})[-/](\d{1,2})[-/](\d{1,2})', val_str)
    if match_iso:
        ano = match_iso.group(1)
        m1, m2 = int(match_iso.group(2)), int(match_iso.group(3))
        mes, dia = (m1, m2) if m1 <= 12 else (m2, m1)
        return f'{ano}-{mes:02d}-{dia:02d}'

    # Padrão: '19 mai', '19/mai'
    match_texto_mes = re.search(
        r'(\d{1,2})[\s\/\-]*([a-z]{3})', val_str, re.IGNORECASE
    )
    if match_texto_mes:
        dia = int(match_texto_mes.group(1))
        mes_txt = match_texto_mes.group(2).lower()
        if mes_txt in MESES_PT:
            mes = MESES_PT[mes_txt]
            return f'{ano_padrao}-{mes}-{dia:02d}'

    # Padrão US do arquivo Teams: M-D-YY (ex: 5-19-26 -> 2026-05-19)
    match_us = re.search(r'(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})', val_str)
    if match_us:
        mes = int(match_us.group(1))
        dia = int(match_us.group(2))
        ano = match_us.group(3)
        if len(ano) == 2:
            ano = f'20{ano}'
        return f'{ano}-{mes:02d}-{dia:02d}'

    return None


def ler_dataframe_com_encoding(caminho_arquivo):
    """Lê relatórios CSV ou XLSX do Teams localizando a tabela principal de participantes."""
    if caminho_arquivo.endswith('.csv'):
        encodings = ['utf-16', 'utf-8-sig', 'utf-8', 'latin1']

        for enc in encodings:
            try:
                with open(caminho_arquivo, 'r', encoding=enc) as f:
                    linhas = f.readlines()

                idx_inicio = -1
                for i, l in enumerate(linhas):
                    if 'Nome' in l and (
                        'Duração' in l or 'Primeira Entrada' in l
                    ):
                        idx_inicio = i
                        break

                if idx_inicio != -1:
                    linhas_tabela = linhas[idx_inicio:]
                    df = pd.read_csv(
                        StringIO(''.join(linhas_tabela)),
                        sep='\t',
                        on_bad_lines='skip',
                        engine='python',
                    )
                    if len(df.columns) > 1:
                        return df

                df_direct = pd.read_csv(
                    caminho_arquivo,
                    encoding=enc,
                    sep='\t',
                    on_bad_lines='skip',
                    engine='python',
                )
                if len(df_direct.columns) > 1:
                    return df_direct
            except Exception:
                continue

        raise Exception('Não foi possível ler a estrutura do CSV do Teams.')
    else:
        return pd.read_excel(caminho_arquivo)


def preencher_planilha_oficial():
    diretorio_script = os.path.dirname(os.path.abspath(__file__))

    caminho_oficial = os.path.join(
        diretorio_script, 'Turma 0122026. FORMAÇAO IEQ (ORIGINAL).xlsx'
    )
    pasta_aulas = os.path.join(diretorio_script, 'arquivos_aulas_diarias')

    if not os.path.exists(caminho_oficial):
        print(f'❌ Planilha oficial não encontrada em: {caminho_oficial}')
        return

    arquivos_aulas = glob.glob(
        os.path.join(pasta_aulas, '*.xlsx')
    ) + glob.glob(os.path.join(pasta_aulas, '*.csv'))

    if not arquivos_aulas:
        print(f'❌ Nenhum arquivo de aula encontrado em: {pasta_aulas}')
        return

    # 1. Leitura secundária (data_only=True) para extrair os valores reais das datas na linha 11
    wb_valores = openpyxl.load_workbook(caminho_oficial, data_only=True)
    mapa_datas_col = {}

    for nome_aba in wb_valores.sheetnames:
        ws_val = wb_valores[nome_aba]
        for col in range(1, ws_val.max_column + 1):
            val = ws_val.cell(row=11, column=col).value
            if val is not None:
                d_norm = normalizar_data(val)
                if d_norm:
                    mapa_datas_col[d_norm] = (nome_aba, col)

    print(
        f'📅 Mapeamento concluído. {len(mapa_datas_col)} datas encontradas na planilha oficial.'
    )

    # 2. Leitura principal (data_only=False, keep_links=True) para preservar fórmulas e salvar
    wb = openpyxl.load_workbook(
        caminho_oficial, data_only=False, keep_links=True
    )

    print(
        f'📂 Processando {len(arquivos_aulas)} relatórios diários de presença...\n'
    )

    for arq in arquivos_aulas:
        nome_arq = os.path.basename(arq)
        data_aula = normalizar_data(nome_arq)

        try:
            df_aula = ler_dataframe_com_encoding(arq)

            if not data_aula:
                for col_name in df_aula.columns:
                    d = normalizar_data(col_name)
                    if d:
                        data_aula = d
                        break

            if not data_aula:
                print(
                    f"⚠️ Data não identificada para o arquivo '{nome_arq}'. Ignorando..."
                )
                continue

            col_nome = next(
                (
                    c
                    for c in df_aula.columns
                    if 'NOME' in str(c).upper()
                    or 'PARTICIPANTE' in str(c).upper()
                    or 'ALUNO' in str(c).upper()
                ),
                None,
            )
            col_duracao = next(
                (
                    c
                    for c in df_aula.columns
                    if 'DURAÇÃO' in str(c).upper() or 'DURACAO' in str(c).upper()
                ),
                None,
            )

            # Soma o tempo acumulado por aluno no dia (caso ele tenha entrado/saído várias vezes)
            tempo_por_aluno = {}
            for _, row_data in df_aula.iterrows():
                nome_raw = str(row_data[col_nome]) if col_nome else ''
                duracao = (
                    converter_duracao_para_minutos(row_data[col_duracao])
                    if col_duracao and pd.notna(row_data[col_duracao])
                    else 0.0
                )

                if nome_raw.strip():
                    tempo_por_aluno[nome_raw] = (
                        tempo_por_aluno.get(nome_raw, 0.0) + duracao
                    )

            if data_aula in mapa_datas_col:
                nome_aba, col_destino = mapa_datas_col[data_aula]
                ws = wb[nome_aba]

                # Mapeia linhas e nomes originais dos alunos na planilha oficial (a partir da linha 12)
                mapa_alunos_planilha = {}
                for row in range(12, ws.max_row + 1):
                    nome_val = ws.cell(row=row, column=3).value  # Coluna C (Nome)
                    if nome_val and str(nome_val).strip():
                        mapa_alunos_planilha[row] = str(nome_val).strip()

                # Marca 'A' (Ausência) por padrão em células que não possuem fórmulas
                for row_aluno in mapa_alunos_planilha.keys():
                    val_atual = str(
                        ws.cell(row=row_aluno, column=col_destino).value or ''
                    )
                    if not val_atual.startswith('='):
                        ws.cell(row=row_aluno, column=col_destino, value='A')

                # Cruza os nomes do Teams com a Planilha Oficial
                alunos_marcados_p = 0
                for row_aluno, nome_oficial in mapa_alunos_planilha.items():
                    for (
                        nome_teams,
                        tempo_total,
                    ) in tempo_por_aluno.items():
                        if alunos_sao_equivalentes(nome_teams, nome_oficial):
                            if tempo_total >= 30.0:
                                ws.cell(
                                    row=row_aluno,
                                    column=col_destino,
                                    value='P',
                                )
                                alunos_marcados_p += 1
                                break

                print(
                    f'✅ Data {data_aula} [{nome_aba}]: {alunos_marcados_p} presenças (P) registradas com sucesso!'
                )
            else:
                print(
                    f'⚠️ Data {data_aula} ({nome_arq}) não encontrada no cabeçalho da planilha oficial.'
                )

        except Exception as e:
            print(f'❌ Erro ao processar o arquivo {nome_arq}: {e}')

    caminho_saida = os.path.join(
        diretorio_script, 'PLANILHA_OFICIAL_ATUALIZADA.xlsx'
    )
    wb.save(caminho_saida)

    print('\n' + '=' * 60)
    print(' 🎉 AUTOMAÇÃO CONCLUÍDA COM SUCESSO!')
    print(f'💾 Arquivo final salvo em: {caminho_saida}')
    print('=' * 60)


if __name__ == '__main__':
    preencher_planilha_oficial()