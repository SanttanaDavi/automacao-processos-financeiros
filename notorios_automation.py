"""
Notórios Automation - Leitura e registro de alertas de contas de pacientes
em sistema HIS (Hospital Information System) baseado em Selenium.

Antes de rodar, configure as variáveis de ambiente (veja README/lista de
configurações) ou um arquivo .env na raiz do projeto.
"""

from selenium import webdriver
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.by import By
import pandas as pd
import time
import os
import traceback
from datetime import datetime
import pyautogui
from dotenv import load_dotenv

# ===== Configurações (via variáveis de ambiente) =====
# Carrega as variáveis definidas em um arquivo .env na raiz do projeto
# (veja .env.example). Se o .env não existir, as variáveis de ambiente
# já definidas no sistema continuam funcionando normalmente.
load_dotenv()

HIS_URL = os.getenv("HIS_URL", "https://seu-sistema-his.exemplo.com/#/login")
HIS_USER = os.getenv("HIS_USER")
HIS_PASSWORD = os.getenv("HIS_PASSWORD")

# Caminhos configuráveis (relativos ao diretório do projeto por padrão)
planilha_path = os.getenv("PLANILHA_PATH", "./data/contas.xlsx")
erros_dir = os.getenv("ERROS_DIR", "./erros")

if not HIS_USER or not HIS_PASSWORD:
    raise EnvironmentError(
        "Defina as variáveis de ambiente HIS_USER e HIS_PASSWORD antes de "
        "executar o script."
    )

os.makedirs(erros_dir, exist_ok=True)
options = webdriver.ChromeOptions()

navegador = webdriver.Chrome(options=options)
navegador.get(HIS_URL)
navegador.maximize_window()
navegador.execute_script("document.body.style.zoom='0.75'")

actions = ActionChains(navegador)
wait = WebDriverWait(navegador, 15)

# ===== Login =====
campo_usuario = wait.until(EC.element_to_be_clickable((By.ID, "loginUsername")))
campo_usuario.send_keys(HIS_USER)

campo_senha = wait.until(EC.element_to_be_clickable((By.ID, "loginPassword")))
campo_senha.send_keys(HIS_PASSWORD + Keys.ENTER)

print("🔐 Login realizado com sucesso.")
time.sleep(3)

# ===== Carregar planilha de contas a processar =====
# Espera uma planilha .xlsx com, no mínimo, a coluna NR_INTERNO_CONTA
# (identificador interno da conta/atendimento no sistema HIS).
df = pd.read_excel(
    planilha_path,
    dtype={"NR_INTERNO_CONTA": "Int64"}
)
print(f"📄 Planilha carregada: {len(df)} registros encontrados.")

# Garante que a coluna ALERTA existe e aceita texto (object), não float64
if 'ALERTA' not in df.columns:
    df['ALERTA'] = pd.Series([pd.NA] * len(df), dtype="object")
else:
    df['ALERTA'] = df['ALERTA'].astype("object")

# Coluna de status por conta, para saber o que já foi processado mesmo
# quando não há alerta a registrar
if 'STATUS' not in df.columns:
    df['STATUS'] = pd.Series([pd.NA] * len(df), dtype="object")
else:
    df['STATUS'] = df['STATUS'].astype("object")

if 'ERRO' not in df.columns:
    df['ERRO'] = pd.Series([pd.NA] * len(df), dtype="object")
else:
    df['ERRO'] = df['ERRO'].astype("object")


def fecha_popup_pacote(navegador, timeout=3):
    """Verifica se o popup 'Existem pacotes a serem gerados para este
    atendimento. Deseja gerar o pacote?' apareceu e, se sim, clica em
    Cancelar. Esse popup só aparece para alguns títulos, então a busca
    usa um timeout curto para não atrasar as contas onde ele não surge."""
    try:
        botao_cancelar = WebDriverWait(navegador, timeout).until(
            EC.element_to_be_clickable(
                (By.XPATH,
                 "//div[contains(@class,'modal') or contains(@class,'ngdialog')]"
                 "[.//*[contains(text(),'Deseja gerar o pacote')]]"
                 "//button[normalize-space()='Cancelar']")
            )
        )
        botao_cancelar.click()
        print("📦 Popup 'gerar pacote' detectado. Cancelar clicado.")
        return True
    except Exception:
        return False


def adiciona_alerta(df, idx, texto_novo):
    """Concatena um novo alerta ao que já existir na célula, sem sobrescrever."""
    alerta_atual = df.loc[idx, 'ALERTA']
    if pd.notna(alerta_atual) and str(alerta_atual).strip():
        df.loc[idx, 'ALERTA'] = f"{alerta_atual} | {texto_novo}"
    else:
        df.loc[idx, 'ALERTA'] = texto_novo


def salva_planilha(df):
    """Salva a planilha no disco, isolando erros de gravação do resto do fluxo
    (ex: arquivo aberto no Excel) para não derrubar o script inteiro."""
    try:
        df.to_excel(planilha_path, index=False)
        return True
    except Exception as e_save:
        print(f"⚠️ Erro ao gravar a planilha: {type(e_save).__name__}: {e_save}")
        return False


# ===== Loop pelas contas =====
for i, row in df.iterrows():
    conta = int(row["NR_INTERNO_CONTA"])

    try:
        # 1. Buscar conta do paciente
        atendimento = wait.until(EC.element_to_be_clickable((By.NAME, "NR_INTERNO_CONTA")))
        atendimento.clear()
        atendimento.send_keys(str(conta) + Keys.ENTER)
        print(f"🔵 Conta {conta} carregada!")

        time.sleep(5)

        # 1b. Verifica se o popup de "gerar pacote" apareceu logo ao carregar a conta
        fecha_popup_pacote(navegador)

        # 2. Realizar hover para exibir botão de edição
        elemento_para_hover = wait.until(
            EC.presence_of_element_located((By.XPATH, "//a[contains(@class, 'inline-edit-link')]"))
        )
        actions.move_to_element(elemento_para_hover).perform()
        print("🟡 Hover realizado no elemento.")

        time.sleep(1)

        # 3. Clica no botão de edição inline
        inline_edit_link = wait.until(
            EC.element_to_be_clickable((By.XPATH, "//a[contains(@class, 'inline-edit-link')]"))
        )
        inline_edit_link.click()
        print("🟢 Botão clicado com sucesso.")

        time.sleep(1)

        # 4. Pressiona ENTER após o clique
        actions.send_keys(Keys.ENTER).perform()
        print("↩️ ENTER enviado após o clique.")

        time.sleep(3)

        # 4b. Verifica se o popup de "gerar pacote" apareceu nesse ponto
        fecha_popup_pacote(navegador)

        # 5. Verifica e fecha alerta grande
        try:
            alerta_grande = WebDriverWait(navegador, 5).until(
                EC.presence_of_element_located(
                    (By.XPATH, "//button[contains(@class, 'handlebar-button--right') and span[text()='Fechar']]")
                )
            )
            if alerta_grande.is_displayed():
                print("⚠️ Alerta grande detectado. Tentando clicar para fechar.")
                alerta_grande.click()
                print("✅ Alerta grande fechado com clique.")
                time.sleep(2)
        except Exception as e:
            print(f"✅ Alerta grande NÃO detectado ou já fechado. ({type(e).__name__}: {e})")

        # 6. Verifica e fecha alerta de aviso (cobre tanto o popup "O paciente é
        #    classificado como" quanto o "alerta pequeno" — na prática são o MESMO
        #    popup: o conteúdo (Observação, Benefícios etc.) fica dentro de um
        #    <textarea name="DS_AVISO">, então SEMPRE lemos com get_attribute('value'),
        #    nunca com .text (que não captura valor de textarea/input).
        #
        #    IMPORTANTE: o popup é SEMPRE fechado (clique no OK / ESC) antes de
        #    qualquer tentativa de gravar no dataframe/planilha. Assim, um erro ao
        #    registrar o alerta nunca deixa o popup travado na tela.
        alerta_encontrado = False
        try:
            aviso_element = WebDriverWait(navegador, 5).until(
                EC.presence_of_element_located((By.NAME, "DS_AVISO"))
            )
            texto_alerta = (aviso_element.get_attribute('value') or "").strip()

            if texto_alerta:
                alerta_encontrado = True
                print(f"🟢 Alerta detectado:\n{texto_alerta}")

                # Fecha o popup PRIMEIRO
                try:
                    botao_ok = aviso_element.find_element(
                        By.XPATH,
                        "./ancestor::div[contains(@class,'ngdialog') or contains(@class,'modal')][1]"
                        "//button[normalize-space()='OK']"
                    )
                except Exception:
                    botao_ok = navegador.find_element(By.XPATH, "//button[normalize-space()='OK']")

                try:
                    botao_ok.click()
                    print("✅ Alerta fechado com clique no OK.")
                except Exception as e_click:
                    print(f"⚪ Não consegui clicar no OK ({type(e_click).__name__}: {e_click}), enviando ESC.")
                    actions.send_keys(Keys.ESCAPE).perform()

                # Só DEPOIS de fechar o popup, registra no dataframe
                adiciona_alerta(df, row.name, texto_alerta)
                df.loc[row.name, 'STATUS'] = 'OK - com alerta'

                time.sleep(1)
            else:
                print("⚪ Campo de aviso encontrado, mas vazio.")
                df.loc[row.name, 'STATUS'] = 'OK - sem alerta'

        except Exception as e:
            print(f"⚪ Nenhum alerta detectado. ({type(e).__name__}: {e})")
            df.loc[row.name, 'STATUS'] = 'OK - sem alerta'

        # 7. Salva a planilha SEMPRE, independente de ter encontrado alerta ou não.
        #    Uma rodada sem nenhum alerta detectado também precisa persistir o
        #    STATUS de cada conta processada.
        if salva_planilha(df):
            print("💾 Planilha atualizada.")

        # 8. Espera antes do filtro
        print("⏳ Aguardando antes do filtro...")
        time.sleep(5)

        # 9. Clica com pyautogui para garantir foco
        pyautogui.click(600, 600)
        print("🖱️ Clique realizado com pyautogui para garantir foco.")

        # 10. Executa o filtro
        print("🚀 Executando filtro (Ctrl + Alt + F)...")
        actions.key_down(Keys.CONTROL).key_down(Keys.ALT).send_keys('f') \
            .key_up(Keys.ALT).key_up(Keys.CONTROL).perform()
        print("✅ Filtro acionado.")

        time.sleep(3)

    except Exception as e_conta:
        # Uma falha nesta conta NÃO derruba o script inteiro. Registra o erro,
        # tira um screenshot para investigação posterior e segue para a próxima conta.
        erro_msg = f"{type(e_conta).__name__}: {e_conta}"
        print(f"❌ Erro processando a conta {conta}: {erro_msg}")
        traceback.print_exc()

        df.loc[row.name, 'STATUS'] = 'ERRO'
        df.loc[row.name, 'ERRO'] = erro_msg
        salva_planilha(df)

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        screenshot_path = os.path.join(erros_dir, f"erro_conta_{conta}_{timestamp}.png")
        try:
            navegador.save_screenshot(screenshot_path)
            print(f"📸 Screenshot do erro salvo em: {screenshot_path}")
        except Exception as e_shot:
            print(f"⚠️ Não consegui salvar o screenshot: {type(e_shot).__name__}: {e_shot}")

        # Tenta recuperar a navegação antes de seguir para a próxima conta,
        # caso a página tenha ficado num estado inesperado (modal preso, etc.)
        try:
            navegador.get(HIS_URL)
            time.sleep(3)
        except Exception as e_recover:
            print(f"⚠️ Não consegui recuperar a navegação: {type(e_recover).__name__}: {e_recover}")

        continue

print("✅ Processamento de todas as contas concluído.")
navegador.quit()
