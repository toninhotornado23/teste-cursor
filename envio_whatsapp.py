import io
import os
import re
import sys
import time
import random
import shutil
from datetime import datetime

# Ao rodar como .exe, trabalhar na pasta onde o exe está
if getattr(sys, "frozen", False):
    os.chdir(os.path.dirname(sys.executable))

import pandas as pd

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

from webdriver_manager.chrome import ChromeDriverManager


# ================= CONFIGURAÇÕES =================

PASTA_BASE = "Contatos compilados"
ARQUIVO_TEMPLATE = "mensagem.txt"
ARQUIVO_TEMPLATE_ATRASO_ALTO = "mensagem_atraso_alto.txt"  # usado quando Dias > DIAS_LIMITE

COLUNA_CONTATO = "Celular Resp."
COLUNA_DIAS = "Dias"
DIAS_LIMITE_ATRASO_ALTO = 50  # se Dias > 50, usa ARQUIVO_TEMPLATE_ATRASO_ALTO

PAIS_PADRAO = "55"
TEMPO_ESPERA_LOGIN = 120

# Ignora N primeiras linhas de dados (depois do cabeçalho) em CADA planilha lida.
# Use 0 para não ignorar nenhuma.
IGNORAR_PRIMEIRAS_LINHAS = 1

# Intervalo (segundos) entre envios
TEMPO_ESPERA_MIN = 5
TEMPO_ESPERA_MAX = 7


# ================= FUNÇÕES =================

def limpar_numero(numero):

    numero = str(numero).strip()

    if numero.endswith(".0"):
        numero = numero[:-2]

    numero = re.sub(r"\D", "", numero)

    if not numero.startswith(PAIS_PADRAO):
        numero = PAIS_PADRAO + numero

    return numero


def limpar_valores_para_template(dados):
    """Converte floats inteiros (ex: 12345.0) para int, para exibir '12345' na mensagem.
    Trata células vazias (NaN) como string vazia para não quebrar o format()."""
    resultado = {}
    for k, v in dados.items():
        if pd.isna(v):
            resultado[k] = ""
        elif isinstance(v, float) and v == int(v):
            resultado[k] = int(v)
        else:
            resultado[k] = v
    return resultado


def obter_pasta_mais_recente():

    os.makedirs(PASTA_BASE, exist_ok=True)

    subpastas = [
        os.path.join(PASTA_BASE, d)
        for d in os.listdir(PASTA_BASE)
        if os.path.isdir(os.path.join(PASTA_BASE, d))
    ]

    if not subpastas:
        pasta_nova = os.path.join(PASTA_BASE, datetime.now().strftime("%d.%m"))
        os.makedirs(pasta_nova, exist_ok=True)
        print(f"Pasta criada: {pasta_nova}")
        print("Coloque seus arquivos Excel (.xlsx) nela e execute novamente.")
        raise SystemExit(0)


    # Usa data de CRIAÇÃO (não de modificação), para pegar a pasta criada mais recentemente
    pasta_recente = max(subpastas, key=os.path.getctime)

    print("Usando pasta:", pasta_recente)

    return pasta_recente


def carregar_planilhas_da_pasta(pasta):

    from bs4 import BeautifulSoup

    arquivos = [
        os.path.join(pasta, f)
        for f in os.listdir(pasta)
        if f.lower().endswith((".xls", ".xlsx", ".csv"))
        and not f.startswith("~$")
    ]

    if not arquivos:
        raise Exception("Nenhum arquivo de planilha encontrado na pasta")

    dfs = []

    for arquivo in arquivos:

        print("Lendo:", arquivo)

        try:
            # Arquivo temporário do Excel (ou arquivo aberto/bloqueado) pode dar "Permission denied"
            if os.path.basename(arquivo).startswith("~$"):
                continue

            if arquivo.lower().endswith(".csv"):

                df = pd.read_csv(arquivo)

            else:
                # .xls → xlrd; .xlsx → openpyxl (pandas não infere sozinho)
                engine = "xlrd" if arquivo.lower().endswith(".xls") else "openpyxl"
                try:
                    df = pd.read_excel(arquivo, engine=engine)
                except Exception as e1:
                    if isinstance(e1, PermissionError):
                        raise RuntimeError("Arquivo está aberto/bloqueado (Permission denied). Feche o Excel e tente novamente.") from e1
                    # Arquivo .xls pode ser "Excel Frameset": os dados estão em {nome}_arquivos/sheet001.htm
                    df = None
                    pasta_arquivo = os.path.dirname(os.path.abspath(arquivo))
                    base_nome = os.path.splitext(os.path.basename(arquivo))[0]
                    sheet_dir = os.path.join(pasta_arquivo, base_nome + "_arquivos")
                    sheet_path = os.path.join(sheet_dir, "sheet001.htm")
                    if os.path.isfile(sheet_path):
                        for enc in ("cp1252", "utf-8", "latin1"):
                            try:
                                with open(sheet_path, "r", encoding=enc, errors="replace") as f:
                                    html_content = f.read()
                                soup = BeautifulSoup(html_content, "html.parser")
                                tabela = soup.find("table")
                                if tabela is not None:
                                    linhas = []
                                    for tr in tabela.find_all("tr"):
                                        cols = [td.get_text(strip=True) for td in tr.find_all(["td", "th"])]
                                        linhas.append(cols)
                                    if linhas:
                                        num_cols = max(len(r) for r in linhas)
                                        pad = lambda r: (r + [""] * num_cols)[:num_cols]
                                        linhas_ok = [pad(r) for r in linhas]
                                        df = pd.DataFrame(linhas_ok[1:], columns=linhas_ok[0])
                                        break
                            except Exception:
                                continue
                    if df is None:
                        for encoding in ("utf-8", "utf-8-sig", "latin1", "cp1252"):
                            try:
                                with open(arquivo, "r", encoding=encoding, errors="replace") as f:
                                    html_content = f.read()
                                soup = BeautifulSoup(html_content, "html.parser")
                                tabela = soup.find("table")
                                if tabela is not None:
                                    linhas = [[td.get_text(strip=True) for td in tr.find_all(["td", "th"])] for tr in tabela.find_all("tr")]
                                    if linhas:
                                        num_cols = max(len(r) for r in linhas)
                                        pad = lambda r: (r + [""] * num_cols)[:num_cols]
                                        df = pd.DataFrame([pad(r) for r in linhas[1:]], columns=pad(linhas[0]))
                                        break
                            except Exception:
                                continue
                    if df is None:
                        try:
                            with open(arquivo, "r", encoding="latin1", errors="replace") as f:
                                soup = BeautifulSoup(f.read(), "html.parser")
                            tabela = soup.find("table")
                            if tabela is not None:
                                linhas = []
                                for tr in tabela.find_all("tr"):
                                    cols = [td.get_text(strip=True) for td in tr.find_all(["td", "th"])]
                                    linhas.append(cols)
                                if linhas:
                                    df = pd.DataFrame(linhas[1:], columns=linhas[0])
                        except Exception:
                            pass
                    if df is None:
                        # Se chegou aqui, não conseguimos extrair como Excel nem como HTML/frameset
                        raise RuntimeError(
                            "Não foi possível ler este arquivo como Excel nem extrair tabela do HTML/frameset. "
                            f"Erro original: {e1}. Se estiver em formato Web/HTML, salve como .xlsx."
                        ) from e1

            df.columns = df.columns.astype(str).str.strip()

            if IGNORAR_PRIMEIRAS_LINHAS > 0 and len(df.index) > 0:
                df = df.iloc[IGNORAR_PRIMEIRAS_LINHAS:].reset_index(drop=True)

            dfs.append(df)

        except Exception as e:

            print("Erro lendo", arquivo, e)

    if not dfs:
        raise Exception("Nenhuma tabela válida encontrada")

    df_final = pd.concat(dfs, ignore_index=True)

    df_final = df_final.dropna(subset=[COLUNA_CONTATO])

    df_final = df_final.drop_duplicates(subset=[COLUNA_CONTATO])

    return df_final

def salvar_compilado(df, pasta):

    caminho = os.path.join(pasta, "Todos_os_contatos.xlsx")

    df.to_excel(caminho, index=False)

    print("Arquivo compilado salvo:", caminho)

    return caminho


def carregar_templates():
    """Carrega o template normal e o alternativo (atraso alto), se existir."""
    if not os.path.exists(ARQUIVO_TEMPLATE):
        raise FileNotFoundError(f"Arquivo {ARQUIVO_TEMPLATE} não encontrado")
    with open(ARQUIVO_TEMPLATE, "r", encoding="utf-8") as f:
        template_normal = f.read()
    template_atraso_alto = None
    if os.path.exists(ARQUIVO_TEMPLATE_ATRASO_ALTO):
        with open(ARQUIVO_TEMPLATE_ATRASO_ALTO, "r", encoding="utf-8") as f:
            template_atraso_alto = f.read()
    return template_normal, template_atraso_alto


def escolher_template(dados, template_normal, template_atraso_alto):
    """Escolhe o template conforme o valor da coluna Dias."""
    if template_atraso_alto is None:
        return template_normal
    if COLUNA_DIAS not in dados:
        return template_normal
    v = dados.get(COLUNA_DIAS)
    try:
        dias = int(float(v)) if v not in (None, "") and not pd.isna(v) else 0
    except (ValueError, TypeError):
        dias = 0
    return template_atraso_alto if dias > DIAS_LIMITE_ATRASO_ALTO else template_normal

def verificar_chrome():

    caminhos_possiveis = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    ]

    for caminho in caminhos_possiveis:
        if os.path.exists(caminho):
            return caminho

    if shutil.which("chrome"):
        return shutil.which("chrome")

    print("\nGoogle Chrome não encontrado.")
    print("Instale o Google Chrome para usar este programa.")
    input("Pressione ENTER para sair...")
    sys.exit()

def iniciar_driver():

    chrome_path = verificar_chrome()

    options = Options()

    profile_dir = os.path.abspath("chrome_profile")
    os.makedirs(profile_dir, exist_ok=True)

    options.add_argument(f"--user-data-dir={profile_dir}")
    options.add_argument("--start-maximized")

    # flags de estabilidade
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-notifications")
    options.add_argument("--remote-allow-origins=*")

    options.binary_location = chrome_path

    service = Service(ChromeDriverManager().install())

    driver = webdriver.Chrome(service=service, options=options)

    return driver


def aguardar_login(driver):

    driver.get("https://web.whatsapp.com")

    print("Escaneie o QR Code...")

    WebDriverWait(driver, TEMPO_ESPERA_LOGIN).until(
        EC.presence_of_element_located((By.ID, "pane-side"))
    )

    print("Login realizado com sucesso!")


def abrir_chat(driver, telefone):

    url = f"https://web.whatsapp.com/send?phone={telefone}"

    driver.get(url)

    try:

        campo_msg = WebDriverWait(driver, 30).until(
            EC.presence_of_element_located((
                By.XPATH,
                '//footer//div[@contenteditable="true"]'
            ))
        )

        return campo_msg

    except:

        return None


def enviar_mensagem(campo_msg, mensagem):

    campo_msg.click()

    campo_msg.send_keys(mensagem)

    time.sleep(1)

    campo_msg.send_keys(Keys.ENTER)


def salvar_relatorio(dados, pasta):

    nome = f"relatorio_envio_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    caminho = os.path.join(pasta, nome)

    df = pd.DataFrame(dados)

    df.to_excel(caminho, index=False)

    return caminho


# ================= MAIN =================

def main():

    pasta_envio = obter_pasta_mais_recente()

    df = carregar_planilhas_da_pasta(pasta_envio)

    salvar_compilado(df, pasta_envio)

    template_normal, template_atraso_alto = carregar_templates()

    driver = iniciar_driver()

    aguardar_login(driver)

    relatorio = []

    for i, row in df.iterrows():

        numero_original = row[COLUNA_CONTATO]

        telefone = limpar_numero(numero_original)

        try:
            dados = limpar_valores_para_template(row.to_dict())
            template = escolher_template(dados, template_normal, template_atraso_alto)
            mensagem = template.format(**dados)
        except:
            mensagem = template_normal

        print(f"\nEnviando para {telefone}")

        if not telefone:

            status = "Erro"
            detalhe = "Número inválido"

        else:

            campo_msg = abrir_chat(driver, telefone)

            if campo_msg:

                try:

                    enviar_mensagem(campo_msg, mensagem)

                    status = "Enviado"
                    detalhe = ""

                except Exception as e:

                    status = "Erro"
                    detalhe = str(e)

            else:

                status = "Erro"
                detalhe = "Não abriu o chat"

        relatorio.append({
            "Contato_Original": numero_original,
            "Contato_Limpo": telefone,
            "Mensagem": mensagem,
            "Status": status,
            "Detalhe": detalhe,
            "DataHora": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        })

        # pausa longa a cada 20 envios
        if i % 20 == 0 and i != 0:

            pausa = random.randint(60, 120)

            print(f"Pausa longa de {pausa}s para evitar bloqueio")

            time.sleep(pausa)

        tempo = random.randint(TEMPO_ESPERA_MIN, TEMPO_ESPERA_MAX)

        print(f"Aguardando {tempo}s...")

        time.sleep(tempo)

    arquivo = salvar_relatorio(relatorio, pasta_envio)

    print("\nRelatório salvo:", arquivo)

    print("Processo finalizado")

if __name__ == "__main__":
    main()
   