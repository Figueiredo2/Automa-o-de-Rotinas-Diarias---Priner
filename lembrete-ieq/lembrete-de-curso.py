import os
from datetime import datetime
import pandas as pd
import win32com.client as win32


# ==========================================
# 1. FUNÇÃO PARA ENVIAR E-MAIL VIA OUTLOOK (COM ANEXOS)
# ==========================================
def enviar_email_outlook(assunto, corpo_mensagem, emails_destino, anexos=None):
    try:
        outlook = win32.Dispatch("outlook.application")
        mail = outlook.CreateItem(0)

        mail.To = emails_destino
        mail.Subject = assunto
        mail.Body = corpo_mensagem

        # Adiciona anexos (se passados)
        if anexos:
            # Se for uma lista de caminhos de arquivos
            if isinstance(anexos, list):
                for caminho in anexos:
                    caminho_absoluto = os.path.abspath(caminho)
                    if os.path.exists(caminho_absoluto):
                        mail.Attachments.Add(caminho_absoluto)
                        print(f"📎 Anexo adicionado: {caminho_absoluto}")
                    else:
                        print(f"⚠️ Anexo não encontrado: {caminho_absoluto}")
            # Se for apenas um caminho em string
            elif isinstance(anexos, str):
                caminho_absoluto = os.path.abspath(anexos)
                if os.path.exists(caminho_absoluto):
                    mail.Attachments.Add(caminho_absoluto)
                    print(f"📎 Anexo adicionado: {caminho_absoluto}")
                else:
                    print(f"⚠️ Anexo não encontrado: {caminho_absoluto}")

        # Envia o e-mail
        mail.Send()
        print(f"📧 E-mail enviado com sucesso para: {emails_destino}")
    except Exception as e:
        print(f"❌ Erro ao enviar e-mail via Outlook: {e}")


# ==========================================
# 2. FUNÇÃO AUXILIAR DE BUSCA DE COLUNA
# ==========================================
def buscar_valor_coluna(linha, nomes_possiveis, valor_padrao="N/A"):
    for col in linha.columns:
        for nome in nomes_possiveis:
            if nome.lower() in col.lower().strip():
                val = linha[col].values[0]
                return val if pd.notna(val) else valor_padrao
    return valor_padrao


# ==========================================
# 3. VERIFICAÇÃO DO CALENDÁRIO E NOTIFICAÇÃO
# ==========================================
def verificar_e_notificar_email(
    caminho_arquivo, emails_destino, lista_anexos=None
):
    if caminho_arquivo.endswith(".csv"):
        df = pd.read_csv(caminho_arquivo)
    else:
        df = pd.read_excel(caminho_arquivo)

    # Limpa cabeçalhos
    df.columns = df.columns.str.strip()

    # Ajusta formato da data (garantindo conversão correta)
    # ⚠️ Certifique-se que 'c' é o nome exato da coluna de data na sua planilha
    df["c"] = pd.to_datetime(df["c"], dayfirst=True).dt.strftime("%Y-%m-%d")
    hoje = datetime.now().strftime("%Y-%m-%d")

    linha_hoje = df[df["c"] == hoje]

    if linha_hoje.empty:
        print(f"🗓️ Data {hoje}: Nenhuma linha encontrada no calendário.")
        return

    raw_status = str(linha_hoje["Status"].values[0])
    status_limpo = raw_status.strip().lower()

    # Se NÃO tiver aula
    if "aula" not in status_limpo and status_limpo not in [
        "sim",
        "ok",
        "1",
        "true",
    ]:
        motivo = buscar_valor_coluna(
            linha_hoje, ["motivo"], "Sem motivo especificado"
        )
        print(f"⏸️ Hoje ({hoje}) NÃO tem aula. Motivo: {motivo}")

    # Se TIVER aula
    else:
        materia = buscar_valor_coluna(
            linha_hoje, ["conteúdo", "conteudo", "materia", "disciplina"]
        )
        horario = buscar_valor_coluna(linha_hoje, ["horário", "horario"])
        facilitador = buscar_valor_coluna(
            linha_hoje, ["facilitador", "professor", "instrutor"]
        )
        ch_dia = buscar_valor_coluna(
            linha_hoje, ["ch / dia", "ch/dia", "ch dia", "ch_dia", "ch"]
        )

        mensagem = (
            f"Bom dia,\n\n"
            f"Hoje começa seu conteúdo no curso de IEQ:\n\n"
            f"📖 Conteúdo: {materia}\n"
            f"👤 Facilitador: {facilitador}\n"
            f"⏰ Horário: {horario} (CH: {ch_dia})\n"
            f"🗓️ Data: {hoje}\n\n"
            f"Boa aula!"
        )

        assunto_email = f"TESTE1 IEQ: Hoje começa o curso de: {materia}"

        print(f"🚀 Hoje ({hoje}) tem aula! Disparando e-mail...")

        # CORRIGIDO: Passando 'emails_destino' e repassando 'lista_anexos'
        enviar_email_outlook(
            assunto_email, mensagem, emails_destino, anexos=lista_anexos
        )


# ==========================================
# 4. EXECUÇÃO
# ==========================================
ARQUIVO = "calendario_sequencial_ieq_19_05_2026_3hAtual.xlsx"

SEUS_EMAILS_DESTINO = "gabriel.figueiredo@priner.com.br; haisa.fernandes@priner.com.br"

MEUS_ANEXOS = [
     r"C:\Users\gabriel.figueiredo\OneDrive - GRUPO PRINER\Documentos\Listas de presença\Turma 0122026. FORMAÇAO IEQ (19-05 18-06).xlsx",
     #r"C:\Users\gabriel.figueiredo\OneDrive - GRUPO PRINER\Documentos\OutroArquivoReal.pdf",
]

verificar_e_notificar_email(
    ARQUIVO, SEUS_EMAILS_DESTINO, lista_anexos=MEUS_ANEXOS
)