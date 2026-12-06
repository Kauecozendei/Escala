# 📅 Escala 5x2 — Gerenciador de Escalas de Trabalho

Aplicativo web simples, leve e 100% offline que segue exatamente o modelo da planilha **`Escala.xlsx`** — sem precisar instalar nada, sem servidor externo e salvando tudo automaticamente no seu computador (`localStorage`).

---

## 🚀 Como rodar o aplicativo (passo a passo)

### Jeito mais simples (1 clique):
1. Abra a pasta do projeto no computador.
2. Dê um duplo clique no arquivo **`index.html`**.
3. O aplicativo abrirá direto no navegador já carregado com os meses **Dezembro/2026** e **Janeiro/2027**, os **18 funcionários**, os **3 modelos de turno** (`08h`, `10h`, `07h`) e os feriados oficiais embutidos (Natal/2026 e calendário de 2027 de São Sebastião - SP).

### Opcional (via servidor local):
Se quiser abrir por um endereço `http://localhost`, basta ter o Node.js instalado e rodar um único comando na pasta do projeto:

```powershell
npx --yes serve .
```

---

## ✨ Funcionalidades principais

- **Visual idêntico à planilha (`Escala.xlsx`):**
  - Título `ESCALA DE TRABALHO 5x2 — MÊS/ANO`, abas por mês, blocos por semana (`1ª semana`, `2ª semana`...) sempre exibindo a semana inteira de segunda a domingo (inclusive em viradas de mês, como **28/dez a 03/jan**, com bloqueio automático de edição para dias que pertencem ao outro mês; em Dezembro/2026 a **3ª semana** exibe **14/dez a 20/dez**, com segunda e terça liberadas).
  - Colunas: `Funcionário | Semana | Segunda | Terça | Quarta | Quinta | Sexta | Sábado | Domingo | Total informado`.
  - Cores diferentes por modelo de turno, `FOLGA` em cinza (domingos pré-configurados como `FOLGA`) e `FERIADO` em destaque dourado.
- **Edição rápida estilo planilha:**
  - **Clique em qualquer célula** para escolher um modelo de turno, `FOLGA`, `FERIADO (para toda a equipe)` ou limpar.
  - **Arraste a alça azul** no canto da célula selecionada para repetir valores horizontal ou verticalmente.
  - **Atalhos de teclado:** `Ctrl+C` (copiar célula), `Ctrl+V` (colar), `Delete` (limpar) e `Ctrl+Z` (desfazer).
- **Preencher a semana e Novo Mês:**
  - Botão **📋 Preencher a semana** (por bloco semanal ou por funcionário) para repetir a semana anterior respeitando folgas e feriados.
  - Botão **+ Novo Mês** para gerar novos meses automaticamente com calendário real (incluindo anos bissextos), pré-configurando domingos como `FOLGA` e aplicando feriados cadastrados.
- **Cálculo de horas reais e alertas visuais:**
  - Soma automaticamente os dois períodos (manhã e tarde) por semana e compara com o **Total informado** editável, destacando diferenças (ex.: `Real: 40 h (-2h)` ou semanas com feriado `Real: 32 h`).
  - Painel **🛡️ Conformidade** com alertas para regras 5x2 (EC 141/2026), repouso dominical, excesso de dias consecutivos, intervalo e feriados trabalhados.
- **Área Administrativa protegida por senha (`/admin`):**
  - Acesse clicando no botão **🔐 Admin** na barra superior da tela inicial, ou diretamente via **`index.html#/admin`** (`?admin=1` ou **`/admin`** / `admin/index.html` usando servidor local).
  - **Senha inicial:** `admin123` (pode ser alterada no próprio painel em **🔑 Alterar senha**).
  - Reúne em um só painel as abas **Equipe**, **Turnos**, **Feriados** e **Regras legais**, mantendo a rota principal limpa para visualização, edição diária e exportação.
- **Importar e Exportar:**
  - **Importar `.xlsx`** e **Exportar `.xlsx`** no mesmo formato da planilha `Escala.xlsx`.
  - **PDF** e **Imprimir** já configurados em modo paisagem.
  - **Salvamento automático** no navegador e opção de **Backup (.json)**.
- **Conformidade Legal (EC 141/2026, Decreto 13.173/2026, STF e CLT):**
  - Tela **⚖️ Regras legais** com tabela editável por data de vigência (até 15/12/2026: 44h/1 RSR; 16/12/2026 a 15/12/2027: 42h/2 RSR; a partir de 16/12/2027: 40h/2 RSR), setor da empresa, tolerância provisória do STF (8h24), feriado como RSR, regime compensatório e exportação/importação da tabela de regras em `.json`.
  - Regimes por funcionário (`Normal 5x2`, `12x36`, `Revezamento 6h`), jornada contratual semanal (contratos `<= 40h` sem redução proporcional) e rodízio dominical quinzenal.
  - **🛡️ Painel de Conformidade** com semáforo semanal (verde/amarelo/vermelho) e **Relatório de conformidade do mês** em **PDF** e **Excel (.xlsx)**.
- **Feriados (Nacionais, Estaduais e Municipais):**
  - Catálogo embutido 100% offline para **São Sebastião - SP (IBGE 3550704)** com os 14 feriados de 2027 + Natal de 25/12/2026 (excluindo pontos facultativos e datas comemorativas).
  - Cadastro de cidades (UF + IBGE), filtros por ano e tipo, edição/exclusão manual, resumo de feriados do mês, importação/exportação CSV e JSON e atualização opcional pela **Feriados API** (com chave informada pelo usuário e prévia antes de gravar).

---

## 🌐 Como publicar / enviar para outra pessoa usar

- **Por link (recomendado, funciona no PC e no celular):** suba a pasta `Escala` em qualquer hospedagem estática gratuita (como **Netlify Drop**, **Cloudflare Pages**, **Vercel** ou **GitHub Pages**) e envie a URL gerada.
- **Offline (`.zip`):** compacte a pasta `Escala` inteira e envie para a pessoa extrair no computador antes de abrir `index.html`.
- **Importante:** como tudo é salvo no `localStorage` do navegador, se você já tiver montado uma escala no seu computador, use **💾 Backup → Baixar backup (.json)** e envie o arquivo junto para ela importar no navegador dela.

---

## 📁 Estrutura dos arquivos

```text
Escala/
├── index.html             # Rota principal (escala semanal + roteamento #/admin)
├── admin/
│   └── index.html         # Rota dedicada /admin para servidores HTTP
├── css/
│   └── styles.css         # Estilos da planilha, painel /admin, responsividade e impressão
├── js/
│   ├── holidays.js        # Feriados (São Sebastião-SP), cidades, CSV/JSON e API
│   ├── constants.js       # Dados iniciais exatos da Escala.xlsx e regras padrão
│   ├── storage.js         # Salvamento automático (localStorage), hash da senha admin e backup JSON
│   ├── scheduler.js       # Calendário real, regras 5x2, horas reais e alertas
│   ├── legal.js           # Motor de conformidade legal por vigência e CLT
│   ├── xlsx.js            # Leitor e escritor nativo de Excel (.xlsx) offline
│   ├── exporter.js        # Exportação da escala e relatórios em Excel e PDF
│   ├── admin.js           # Controlador do painel /admin (login, equipe, turnos, feriados e regras)
│   └── app.js             # Roteamento público/admin, edição em grade, copiar/colar e arrastar
├── tests/
│   └── scheduler.test.js  # Testes automatizados (Node.js)
└── README.md              # Este guia
```

---

## 🧪 Rodar testes automatizados

```powershell
node --test tests/scheduler.test.js
```
