# 📅 Escala 5x2 — Gerenciador de Escalas de Trabalho

Aplicativo web simples, leve e 100% offline para montar, importar e exportar escalas de trabalho em formato **`.xlsx`** — sem precisar instalar nada, sem servidor externo e salvando tudo automaticamente no navegador (`localStorage`).

---

## 🚀 Como rodar o aplicativo (passo a passo)

### Jeito mais simples (1 clique):
1. Abra a pasta do projeto no computador.
2. Dê um duplo clique no arquivo **`index.html`**.
3. O aplicativo abrirá limpo no navegador. A equipe e a escala entram pela importação da sua própria planilha **`.xlsx`** no navegador (botão **📥 Importar .xlsx**) ou pelo cadastro em **👥 Equipe**.

### Opcional (via servidor local):
Se quiser abrir por um endereço `http://localhost`, basta ter o Node.js instalado e rodar um único comando na pasta do projeto:

```powershell
npx --yes serve .
```

---

## ✨ Funcionalidades principais

- **Planilha semanal 5x2 (`.xlsx`):**
  - Título `ESCALA DE TRABALHO 5x2 — MÊS/ANO`, abas por mês, blocos por semana (`1ª semana`, `2ª semana`...) sempre exibindo a semana inteira de segunda a domingo (inclusive em viradas de mês, com bloqueio automático de edição para dias que pertencem ao outro mês).
  - Colunas: `Funcionário | Semana | Segunda | Terça | Quarta | Quinta | Sexta | Sábado | Domingo | Total informado`.
  - Cores diferentes por modelo de turno, `FOLGA` em cinza (domingos pré-configurados como `FOLGA`) e `FERIADO` em destaque dourado.
- **Edição rápida estilo planilha:**
  - **Clique em qualquer célula** para escolher um modelo de turno, `FOLGA`, `FERIADO (para toda a equipe)` ou limpar.
  - **Arraste a alça azul** no canto da célula selecionada para repetir valores horizontal ou verticalmente.
  - **Atalhos de teclado:** `Ctrl+C` (copiar célula), `Ctrl+V` (colar), `Delete` (limpar) e `Ctrl+Z` (desfazer).
- **Equipe, Turnos, Feriados e Regras Legais na barra superior:**
  - **👥 Equipe:** cadastre, edite e exclua funcionários, turno padrão, 2ª folga semanal (ou `— Não definido —`), regime e carga horária. Na importação `.xlsx`, o aplicativo deduz automaticamente o turno e a folga mais frequentes de cada pessoa.
  - **🕒 Turnos:** crie, edite e exclua modelos de turno com dois períodos (manhã e tarde) e cor na tabela.
  - **🎉 Feriados:** catálogo embutido offline para **São Sebastião - SP (IBGE 3550704)** com os feriados nacionais, estadual (`09/07`) e municipais (`20/01`, `16/03`, `27/05`) de 2026/2027 e geração automática por regra para outros anos (datas fixas + Sexta-feira Santa e Corpus Christi pela Páscoa). Inclui cadastro de cidades, filtros, importação/exportação CSV e JSON e atualização opcional pela Feriados API.
  - **⚖️ Regras legais:** tabela editável por data de vigência (até 15/12/2026: 44h/1 RSR; 16/12/2026 a 15/12/2027: 42h/2 RSR; a partir de 16/12/2027: 40h/2 RSR), setor da empresa, tolerância provisória do STF (8h24), regime compensatório e exportação/importação da tabela em `.json`. Feriado não substitui o repouso semanal (RSR).
- **Preencher a semana e Novo Mês:**
  - Botão **📋 Preencher a semana** (por bloco semanal ou por funcionário) para repetir a semana anterior respeitando folgas e feriados.
  - Botão **+ Novo Mês** para gerar novos meses automaticamente com calendário real (incluindo anos bissextos), pré-configurando domingos como `FOLGA` e aplicando todos os feriados cadastrados (nacionais, estaduais e municipais).
- **Cálculo de horas reais e Conformidade:**
  - Soma automaticamente os dois períodos por semana dentro do período preenchido e compara com o **Total informado** editável.
  - **🛡️ Painel de Conformidade** com semáforo semanal, alertas detalhados e exportação de relatório em **PDF** e **Excel (.xlsx)**.
- **Importar e Exportar:**
  - **📥 Importar `.xlsx`** e **📊 Exportar `.xlsx`** (`escala-5x2.xlsx`).
  - **📄 PDF** e **🖨️ Imprimir** configurados em modo paisagem.
  - **💾 Backup (.json)** e opção de zerar dados no navegador.

---

## 📁 Estrutura dos arquivos

```text
Escala/
├── index.html             # Interface principal do aplicativo
├── css/
│   └── styles.css         # Estilos da planilha, modais, responsividade e impressão
├── js/
│   ├── holidays.js        # Feriados (São Sebastião-SP + geração por regra), cidades, CSV/JSON e API
│   ├── constants.js       # Estrutura inicial limpa e regras legais padrão
│   ├── storage.js         # Salvamento automático (localStorage) e backup JSON
│   ├── scheduler.js       # Calendário real, regras 5x2, horas reais e alertas
│   ├── legal.js           # Motor de conformidade legal por vigência e CLT
│   ├── xlsx.js            # Leitor e escritor nativo de Excel (.xlsx) offline
│   ├── exporter.js        # Exportação da escala e relatórios em Excel e PDF
│   └── app.js             # Edição em grade, copiar/colar, arrastar e modais
├── tests/
│   └── scheduler.test.js  # Testes automatizados (Node.js)
├── .gitignore             # Ignora arquivos .xlsx e backups .json
└── README.md              # Este guia
```

---

## 🧪 Rodar testes automatizados

```powershell
node --test tests/scheduler.test.js
```

Para bloquear nomes reais nos arquivos versionados sem publicá-los no repositório, crie opcionalmente o arquivo local `tests/nomes-proibidos.local.txt` (ignorado pelo Git) com um nome por linha.
Se o arquivo não existir, a suíte ignora essa checagem extra e executa normalmente.
