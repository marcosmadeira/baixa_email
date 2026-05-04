import imaplib
import email
import os
from datetime import datetime, timedelta
from dotenv import load_dotenv
import locale
import sys

try:
    # Tenta configurar para um locale comum em sistemas Linux
    locale.setlocale(locale.LC_ALL, 'pt_BR.UTF-8')
except locale.Error:
    try:
        # Fallback para um locale genérico
        locale.setlocale(locale.LC_ALL, 'C.UTF-8')
    except locale.Error:
        print("Aviso: Não foi possível definir o locale para UTF-8. Podem ocorrer erros de codificação.")
        # Força a saída padrão a usar UTF-8 como último recurso
        if sys.version_info[0] < 3:
            reload(sys)
            sys.setdefaultencoding('utf-8')
        else:
            # Em Python 3, a saída padrão já é UTF-8 na maioria dos casos,
            # mas garantir que o terminal entenda é a chave (Solução 1).
            pass


load_dotenv()
# --- Configurações de Conexão (IMPORTANTE: Use a Senha de Aplicativo, não sua senha normal!) ---
EMAIL_ADDRESS = os.getenv("EMAIL_ADDRESS")  # Seu endereço de e-mail
APP_PASSWORD = os.getenv("APP_PASSWORD") # A senha gerada no Google (veja instruções abaixo)
IMAP_SERVER = os.getenv("IMAP_SERVER")

def download_attachments(start_date_str, end_date_str, subject_filter, download_folder):
    """
    Localiza emails com um assunto específico dentro de um intervalo de datas e baixa os anexos.

    :param start_date_str: Data inicial (ex: '2025-11-01').
    :param end_date_str: Data final (ex: '2025-11-30').
    :param subject_filter: O assunto do email a ser procurado.
    :param download_folder: Caminho para a pasta onde os arquivos serão salvos.
    """
    try:
        # 1. Preparar o ambiente
        if not os.path.exists(download_folder):
            os.makedirs(download_folder)
            print(f"Pasta de destino criada: {download_folder}")

        # 2. Formatar as datas para o formato de pesquisa IMAP
        # O IMAP usa o formato 'DD-Mon-YYYY' (ex: '01-Nov-2025')
        # A pesquisa 'BEFORE' é exclusiva, então ajustamos a data final para incluir o dia final.
        
        months_en = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

        start_date = datetime.strptime(start_date_str, '%Y-%m-%d')
        # Adiciona 1 dia à data final para garantir que o último dia seja incluído na pesquisa 'BEFORE'
        end_date = datetime.strptime(end_date_str, '%Y-%m-%d') + timedelta(days=1) 
        
        # Formatação manual e garantida em inglês
        start_date_imap = f"{start_date.day:02d}-{months_en[start_date.month-1]}-{start_date.year}"
        end_date_imap = f"{end_date.day:02d}-{months_en[end_date.month-1]}-{end_date.year}"

        # 3. Conectar ao servidor IMAP
        print("Conectando ao Gmail...")
        mail = imaplib.IMAP4_SSL(IMAP_SERVER)
        mail.login(EMAIL_ADDRESS, APP_PASSWORD)
        mail.select('inbox') # Seleciona a caixa de entrada

        print("Login bem-sucedido! Iniciando busca por e-mails...")

        print("Realizando busca IMAP (SEARCH UID)...")

        criteria = f'(SINCE {start_date_imap} BEFORE {end_date_imap} HEADER Subject "{subject_filter}")'
        print("Critério IMAP:", criteria)

        status, data = mail.uid("SEARCH", None, criteria)

        if status != "OK":
            print("Erro no SEARCH:", status, data)
            return

        email_ids = data[0].split() if data and data[0] else []

        print(f"E-mails encontrados: {len(email_ids)}")
        
        total_emails = len(email_ids)
        print(f"E-mails encontrados: {total_emails}")
        
        if not email_ids:
            print("Nenhum e-mail encontrado com o assunto e intervalo de datas especificados.")
            return

        # 6. Iterar sobre os e-mails e baixar anexos
        total_attachments_downloaded = 0
        
        for num, email_id in enumerate(email_ids, 1):
            # Fetch the email by ID
            status, data = mail.uid('FETCH', email_id, '(RFC822)')
            raw_email = data[0][1]
            msg = email.message_from_bytes(raw_email)

            print(f"\n[{num}/{total_emails}] Processando email de '{msg['From']}' - Data: {msg['Date']}")

            for part in msg.walk():
                # Verifica se é um anexo
                if part.get_content_maintype() == 'multipart':
                    continue
                if part.get('Content-Disposition') is None:
                    continue

                filename = part.get_filename()
                if filename:

                    email_date = msg['Date']
                    safe_date = email_date.replace(" ", "_").replace(":", "-")

                    new_filename = f"{safe_date}_{num}_{filename}"
                    filepath = os.path.join(download_folder, new_filename)
                    
                    
                    # Salva o arquivo
                    with open(filepath, 'wb') as f:
                        f.write(part.get_payload(decode=True))
                    
                    print(f"  -> Baixado: {filename}")
                    total_attachments_downloaded += 1

        # 7. Finalizar a conexão
        mail.logout()
        print(f"\nProcesso concluído! Total de arquivos baixados: {total_attachments_downloaded}")

    except imaplib.IMAP4.error as e:
        print(f"\nERRO de Conexão ou Autenticação IMAP: {e}")
        print("Verifique se a Senha de Aplicativo e o endereço de email estão corretos.")
    except Exception as e:
        print(f"\nOcorreu um erro: {e}")



import pandas as pd
import os
from glob import glob
import openpyxl
    
def concatenar_excel(pasta, nome_saida="concatenado.xlsx"):
    arquivos = glob(os.path.join(pasta, "*.xlsx"))

    if not arquivos:
        print("Nenhum arquivo .xlsx encontrado para concatenar.")
        return

    print(f"Foram encontrados {len(arquivos)} arquivos para concatenar.")

    dfs = []

    for arquivo in arquivos:
        try:
            print(f"Lendo: {arquivo}")
            df = pd.read_excel(arquivo, engine="openpyxl")
            df["arquivo_origem"] = os.path.basename(arquivo)
            dfs.append(df)
        except Exception as e:
            print(f"Erro ao ler {arquivo}: {e}")

    # concat sem engine
    df_final = pd.concat(dfs, ignore_index=True)

    df_final = df_final.loc[:, ~df_final.columns.duplicated()]

    caminho_saida = os.path.join(pasta, nome_saida)
    df_final.to_excel(caminho_saida, index=False)

    print(f"\n✔ Arquivo final criado: {caminho_saida}")
    print(f"✔ Total de linhas: {len(df_final)}")

    return df_final


# =========================================================================
# === PARÂMETROS DE EXECUÇÃO ===
# =========================================================================

# 1. Defina o intervalo de datas (Formato: 'AAAA-MM-DD')
# Exemplo para pesquisar o mês de Novembro de 2025:
DATA_INICIAL = '2025-08-01'
DATA_FINAL = '2025-08-31' 

# 2. Defina o assunto do e-mail
ASSUNTO_BUSCA = "Processamento de PDFs"

# 3. Defina a pasta de destino para salvar os arquivos
PASTA_DESTINO = "./downloads_relatorios_nov_2025"

MES_COMP = 'nov_2025'

# Executar a função
download_attachments(
    start_date_str=DATA_INICIAL,
    end_date_str=DATA_FINAL,
    subject_filter=ASSUNTO_BUSCA,
    download_folder=PASTA_DESTINO
)

# download_attachments(
#     start_date_str=DATA_INICIAL,
#     end_date_str=DATA_FINAL,
#     subject_filter=ASSUNTO_BUSCA,
#     download_folder=PASTA_DESTINO
# )

concatenar_excel(PASTA_DESTINO, nome_saida=f"relatorio_concatenado{MES_COMP}.xlsx")