# Automação de Leitura e Registro de Alertas de Contas (HIS)

Automação em Python + Selenium para acessar contas de pacientes em um sistema HIS (Hospital Information System), identificar alertas e avisos cadastrados em cada conta e registrá-los de forma estruturada em uma planilha.

## Objetivo

Sistemas HIS podem concentrar avisos e alertas importantes em pop-ups que aparecem ao abrir cada conta individualmente.

A conferência manual, conta por conta, é repetitiva, demorada e sujeita a erros, especialmente em rotinas com grandes volumes de contas.

Este projeto automatiza esse processo. A partir de uma planilha de entrada, o script acessa cada conta, verifica a existência de alertas, extrai as informações encontradas e registra os resultados de forma estruturada.

## Problema que resolve

- Reduz a necessidade de conferência manual de contas.
- Automatiza a identificação de alertas exibidos em pop-ups.
- Permite processar grandes volumes de contas.
- Mantém o histórico do processamento em uma planilha.
- Registra erros individualmente sem interromper todo o processamento.
- Gera screenshots para auxiliar na identificação de falhas.

## Funcionamento geral

1. O script realiza login no sistema HIS utilizando credenciais armazenadas em variáveis de ambiente.
2. Carrega uma planilha `.xlsx` contendo as contas que serão processadas.
3. Para cada conta:
   - Busca a conta pelo identificador interno.
   - Trata pop-ups intermediários.
   - Acessa o modo de edição da conta.
   - Verifica a existência de alertas.
   - Extrai o texto dos alertas encontrados.
   - Fecha os pop-ups.
   - Registra o resultado na planilha.
4. Em caso de erro, registra a ocorrência e salva uma captura de tela.
5. O processamento continua para as demais contas.
6. A planilha é salva durante o processamento para preservar o progresso.

## Tecnologias utilizadas

- **Python 3**
- **Selenium WebDriver** — automação e interação com a interface web.
- **Pandas** — leitura e manipulação de dados.
- **PyAutoGUI** — interação complementar com a interface.
- **OpenPyXL** — leitura e gravação de arquivos Excel.
- **Python-dotenv** — carregamento das variáveis de ambiente.

## Principais recursos

- Login automatizado sem credenciais diretamente no código.
- Detecção de diferentes tipos de pop-up.
- Extração automática de textos de alertas.
- Registro dos resultados em planilha.
- Concatenação de múltiplos alertas encontrados.
- Processamento individual das contas.
- Tratamento de exceções.
- Registro de erros.
- Captura automática de screenshots em caso de falha.
- Salvamento periódico da planilha durante a execução.

## Tratamento de erros

Cada conta é processada individualmente dentro de uma estrutura de tratamento de exceções.

Caso ocorra uma falha, o sistema:

- registra o status da conta;
- registra a mensagem do erro;
- salva uma captura de tela;
- tenta recuperar o estado da aplicação;
- continua o processamento das próximas contas.

Os screenshots são armazenados no diretório definido pela variável `ERROS_DIR`.

## Processamento de planilhas

### Entrada

A planilha deve conter, no mínimo, a coluna:

```text
NR_INTERNO_CONTA
