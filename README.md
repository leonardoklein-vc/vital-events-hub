# Gestão Inteligente de Declarações de Óbito (Sistema D.O.)

![Google Apps Script](https://img.shields.io/badge/Google_Apps_Script-4285F4?style=for-the-badge&logo=google&logoColor=white)
![JavaScript](https://img.shields.io/badge/JavaScript-F7DF1E?style=for-the-badge&logo=javascript&logoColor=black)
![Bootstrap 5](https://img.shields.io/badge/Bootstrap_5-7952B3?style=for-the-badge&logo=bootstrap&logoColor=white)
![Process Automation](https://img.shields.io/badge/Process-Automation-10a37f?style=for-the-badge)

Uma Single Page Application (SPA) construída nativamente sobre o Google Sheets com o Google Apps Script (GAS). Este micro-sistema transformou um processo hospitalar de horas, puramente manual e observacional, em um fluxo automatizado de poucos cliques.

---

## 🚨 O Problema: A Observação Manual

O controle da distribuição e uso de Declarações de Óbito (D.O.) no hospital era feito em uma planilha crua e extensa. A gestão sofria com:
* **Falta de Métricas Rápidas:** Para saber quantas D.O.s cada setor tinha (ou quantas estavam livres/usadas), era necessário rolar a planilha e contar visualmente ou aplicar filtros demorados.
* **Processo de Envio Caótico:** O envio das informações para a Secretaria Municipal de Saúde (SMS) exigia copiar linhas da planilha, colar em um arquivo Word, formatar na mão, salvar em PDF, abrir o Gmail, anexar e enviar.
* **Risco de Escassez:** A reposição de documentos dependia da percepção humana, sem alertas sistêmicos.
<img width="1256" height="743" alt="planilha_blur" src="https://github.com/user-attachments/assets/ad16bc90-766f-4fad-bdb5-fb28a1260c40" />

---

## 💡 A Solução: Micro-Código, Macro-Impacto

Em vez de construir um sistema monolítico externo, a interface foi injetada diretamente na ferramenta que a equipe já utilizava, através de um painel lateral dinâmico (`HtmlService`).

### ✨ Funcionalidades (Features)

#### 1. Dashboard em Tempo Real e Alertas de Estoque
Fim da "contagem no olho". Um painel reativo calcula as D.O.s no estoque central, nos setores (livres e usadas) e as guias anuladas.
* Se a soma do estoque central com as guias livres nos setores cair abaixo do **Estoque Mínimo (20)**, um alerta visual em vermelho pisca na tela, exigindo a solicitação de reposição.
<img width="258" height="662" alt="dashboard_numeros_blur" src="https://github.com/user-attachments/assets/01891b01-feb1-4dd3-8874-a72020a70f50" />


#### 2. Assistente de Envio SMS (Wizard de 3 Passos)
O trabalho de horas virou minutos. O sistema varre a planilha em busca de D.O.s usadas e não enviadas, e guia o usuário em três etapas:
1. Filtra e seleciona as D.O.s válidas.
2. Identifica e anexa as D.O.s anuladas (rasuradas).
3. **Gera um Relatório PDF com formatação corporativa automaticamente** e dispara o e-mail via `GmailApp` com os anexos, dando baixa nas planilhas e registrando o lote no histórico.

<img width="267" height="645" alt="sms_lista_numeros_blur" src="https://github.com/user-attachments/assets/aea29c99-8250-4137-95a4-14a685ac5251" />


#### 3. Gestão de Fluxo e Anulações
* **Empréstimos entre Setores:** Registro rastreável de quando uma unidade cede uma folha para outra.
* **Anulação de Guias (Soft-delete):** Um campo de busca que localiza a D.O. e marca o registro como `ANULADA` com fonte vermelha e negrito no banco de dados, bloqueando-a para uso indevido, mas mantendo a rastreabilidade.

---

## ⚙️ Destaques da Arquitetura
* **Backend Assíncrono:** Utilização intensiva de `google.script.run.withSuccessHandler` para garantir que a interface gráfica (UI) não congele enquanto o servidor lê ou escreve milhares de linhas no Sheets.
* **Componentização Front-end:** Construído com Vanilla JS e Bootstrap 5, o sistema lida com abas (`nav-tabs`), loaders (`spinners`), e notificações Toast não-bloqueantes.
* **Logging:** Todos os lotes enviados para a SMS são registrados em uma aba oculta (`DB_LOTES_DO_SYSTEM_HIDDEN`), garantindo governança sobre quem enviou o que e quando.
