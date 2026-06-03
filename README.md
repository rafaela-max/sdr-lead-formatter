# SDR Lead Formatter

Skill para o Claude Code que transforma qualquer exportação de leads em uma planilha Excel formatada, priorizada e pronta para prospecção — com guia "Leia-me" embutido para o SDR.

---

## O que faz

Recebe uma planilha bruta de leads (qualquer ferramenta) e entrega um `.xlsx` com:

- Colunas organizadas por grupos coloridos (Contato Direto, Canais Digitais, Empresa, Dados Legais)
- **Score de Contato** calculado por linha com base nos canais disponíveis
- Leads ordenados do maior para o menor score
- Faixas de prioridade visuais (Alta / Média / Baixa)
- Aba **📋 Leia-me** com a lógica, os critérios e dicas práticas de abordagem

---

## Quando usar

Acione esta skill sempre que precisar organizar uma lista para prospecção. Também responde a:

> _"planilha pra SDR"_, _"organizar leads"_, _"priorizar contatos"_, _"formatar exportação"_, _"preparar lista de prospecção"_

---

## Como usar

### 1. Instale a skill no Claude Code

Baixe o arquivo `SKILL.md` e importe na sua instância do Claude Code.

### 2. Forneça os inputs

| Input | Obrigatório | Descrição |
|-------|:-----------:|-----------|
| Arquivo de leads | ✅ | `.xlsx` ou `.csv` de Apollo, Qualifiquei, Lusha, LinkedIn Sales Nav., RD Station, HubSpot ou planilha manual |
| Nome do cliente/campanha | ✅ | Usado para nomear o arquivo e personalizar o Leia-me |
| Nome(s) do ponto de contato | ✅ | Quem o SDR aciona em caso de dúvidas (ex: "Rute e Rafaela") |
| Nome do SDR | ➖ | Opcional — se não informado, usa "o SDR" |

Se algum input obrigatório estiver faltando, a skill pergunta antes de continuar.

### 3. Receba o arquivo

A skill entrega um `.xlsx` nomeado no padrão `[cliente]_leads_[campanha].xlsx` e um resumo no chat:

- Total de leads na planilha
- Distribuição por prioridade (Alta / Média / Baixa)
- Campos com dados mais escassos
- Score máximo possível com os campos disponíveis

---

## Estrutura do Excel gerado

### Aba de dados — grupos e cores

| Grupo | O que contém | Cor |
|-------|-------------|-----|
| **Contato Direto** | Nome do decisor, cargo, WhatsApp, e-mails, telefones | Verde |
| **Canais Digitais** | LinkedIn, Instagram, site, Twitter | Azul |
| **Empresa** | Nome, segmento, cidade, endereço | Amarelo |
| **Dados Legais** | CNPJ, razão social, CNAE, simples nacional | Cinza |
| **Score Contato** | Pontuação calculada por linha | Verde escuro |

### Score de Contato

| Critério | Pontos |
|----------|:------:|
| E-mail pessoal ou da Receita Federal | +3 |
| WhatsApp | +3 |
| Nome do decisor/sócio | +2 |
| E-mail institucional | +2 |
| LinkedIn | +2 |
| Telefone adicional | +1 |
| Instagram | +1 |

**Faixas de prioridade:**
- 🟢 **Alta** — ≥ 60% do score máximo
- 🟡 **Média** — 30 a 59%
- 🔴 **Baixa** — < 30%

Os limiares são calculados dinamicamente com base nos campos presentes na planilha.

### Aba Leia-me

Gerada automaticamente com: lógica de organização, critérios de score, faixas de prioridade, dicas práticas de abordagem e contato do responsável pela lista.

---

## Ferramentas de origem suportadas

Apollo · Qualifiquei · Lusha · LinkedIn Sales Navigator · RD Station · HubSpot · planilhas manuais · qualquer `.xlsx` ou `.csv`

---

## Desenvolvido por

[AN1 Martech](https://an1.com.br) · Rafaela Bonapace
