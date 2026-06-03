---
name: sdr-lead-formatter
description: >
  Transforma qualquer exportação de leads em uma planilha Excel formatada e priorizada para SDR,
  com guia "Leia-me" explicando a lógica e os critérios de score. Use esta skill sempre que o
  usuário enviar uma planilha de leads bruta e pedir para organizar, formatar, priorizar ou preparar
  para prospecção. Também acione quando o usuário mencionar "planilha pra SDR", "organizar leads",
  "priorizar contatos", "formatar exportação", "preparar lista de prospecção" ou qualquer variação.
  A skill detecta automaticamente as colunas disponíveis, mapeia para os grupos corretos e entrega
  o arquivo pronto para uso imediato.
---
# SDR Lead Formatter
Transforma exportações brutas de leads em planilhas prontas para prospecção, com colunas priorizadas,
score de qualidade de contato e guia de uso para o SDR.
---
## Inputs esperados
O usuário deve fornecer:
1. **Arquivo de leads** — qualquer .xlsx ou .csv exportado de ferramentas como Qualifiquei, Apollo,
   Lusha, LinkedIn Sales Navigator, RD Station, HubSpot, ou planilhas manuais
2. **Nome do cliente/campanha** — para nomear o arquivo e personalizar o Leia-me
3. **Nome(s) do ponto de contato** — quem o SDR deve acionar em caso de dúvidas (ex: "Rute e Rafaela")
4. **Nome do SDR** — para personalizar o guia (opcional; se não informado, use "o SDR")
Se algum desses dados não estiver na mensagem, pergunte antes de prosseguir.
---
## Passo 1 — Ler e mapear a planilha
```python
import pandas as pd
df = pd.read_excel('arquivo.xlsx')  # ou read_csv
print(df.columns.tolist())
print(df.shape)
print(df.head(3))
```
Depois de ler, identifique quais colunas disponíveis se encaixam nos grupos abaixo.
**Não exija colunas específicas** — adapte o mapeamento ao que estiver disponível.
### Grupos de colunas (ordem de prioridade SDR)
| Grupo | O que buscar nas colunas | Cor |
|---|---|---|
| **Contato Direto** | nome do decisor/sócio, cargo, qualificação, WhatsApp, e-mails, telefones | Verde `C6EFCE` |
| **Canais Digitais** | LinkedIn, Instagram, site, Twitter | Azul `DDEBF7` |
| **Empresa** | nome da empresa, segmento, cidade, bairro, endereço | Amarelo `FFF2CC` |
| **Dados Legais** | CNPJ, razão social, CNAE, matriz/filial, simples nacional | Cinza `F2F2F2` |
| **Score Contato** | coluna calculada — veja Passo 2 | Verde escuro `E2EFDA` |
**Regra de mapeamento**: se uma coluna puder pertencer a mais de um grupo, priorize o de maior
importância (ex: e-mail vai para Contato Direto, não para Dados Legais).
---
## Passo 2 — Calcular o Score de Contato
Crie uma coluna `Score Contato` somando os pontos de cada canal disponível **por linha**:
| Critério | Pontos | Motivo |
|---|---|---|
| E-mail pessoal ou da Receita Federal | +3 | Canal mais confiável, chega no decisor |
| WhatsApp | +3 | Maior taxa de resposta e abertura |
| Nome do decisor/sócio | +2 | Permite personalizar a abordagem |
| E-mail institucional (site) | +2 | Canal válido, pode ser recepção |
| LinkedIn | +2 | Canal de prospecção ativa |
| Telefone adicional (além do principal) | +1 | Mais opções de tentativa |
| Instagram | +1 | Canal complementar, leitura de perfil |
**Pontuação máxima varia** conforme os campos disponíveis na planilha — documente isso no Leia-me.
Faixas de prioridade:
- **Alta** (≥ 60% do score máximo): verde `C6EFCE`, texto `375623`
- **Média** (30–59%): amarelo `FFEB9C`, texto `7D6608`
- **Baixa** (< 30%): vermelho `FFC7CE`, texto `9C0006`
Calcule os limiares dinamicamente com base nos campos presentes.
Ordene a planilha do maior score para o menor antes de exportar.
---
## Passo 3 — Montar o Excel
### Aba 1: Leads (dados)
```python
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
# Paleta
DARK_BLUE  = "1B3A5C"
LIGHT_GRAY = "F7F7F7"
WHITE      = "FFFFFF"
thin = Side(style='thin', color='CCCCCC')
border = Border(left=thin, right=thin, top=thin, bottom=thin)
```
Estrutura da aba de dados:
- **Linha 1**: rótulos de grupo (mescladas por grupo, fundo `DARK_BLUE`, texto branco, negrito 9pt)
- **Linha 2**: cabeçalhos das colunas (fundo `DARK_BLUE`, texto branco, negrito 10pt, centralizado)
- **Linhas 3+**: dados (fundo da cor do grupo, Arial 9pt, borda fina)
- **Coluna Score**: formatação condicional por faixa (verde/amarelo/vermelho)
- **Freeze panes**: `C3` — congela nome do contato enquanto rola horizontalmente
- **Altura das linhas**: 32px cabeçalho de grupo, 20px cabeçalho de coluna, 18px dados
- **Larguras**: ajuste ao conteúdo de cada coluna (mínimo 14, máximo 45)
### Aba 2: 📋 Leia-me
Crie **antes** da aba de dados (índice 0) com as seguintes seções:
```
Título + subtítulo (cliente/campanha, preparado para [nome do SDR])
1. Lógica de Organização das Colunas
   → tabela com: Grupo | O que contém | Cor
2. Critério de Score de Contato
   → frase explicando o range (0 a X pontos)
   → tabela com: Critério | Motivo | Pontos
3. Faixas de Prioridade
   → Alta / Média / Baixa com cor de fundo correspondente e orientação de abordagem
4. Dicas Práticas para a Prospecção
   → 4–6 dicas concretas adaptadas aos canais disponíveis na planilha
Rodapé: "Dúvidas? Fale com [nomes dos pontos de contato]."
```
Paleta do Leia-me: mesma da aba de dados. Grupos com a cor correspondente.
Larguras sugeridas: col A = 3 (margem), col B = 24, col C = 45, col D = 18, col E = 3 (margem).
Freeze panes: nenhum (é um guia de leitura).
---
## Passo 4 — Nomear e exportar
Nome do arquivo: `[cliente]_leads_[campanha].xlsx`
- Sem espaços, sem acentos, underscores como separador
- Exemplo: `ivan_endo_leads_clinicas_sp.xlsx`
Salve em `/mnt/user-data/outputs/` e use `present_files` para entregar ao usuário.
---
## Passo 5 — Resumo para o usuário
Após entregar o arquivo, informe:
- Total de leads na planilha
- Quantos são alta, média e baixa prioridade
- Quais campos tinham dados mais escassos (para o usuário saber onde a lista é mais fraca)
- Score máximo possível com os campos disponíveis
---
## Regras gerais
- **Adapte, não quebre**: se um campo esperado não existir, ignore-o silenciosamente e ajuste o score
- **Sem colunas vazias**: não inclua colunas onde 100% dos valores são nulos
- **Duplicatas**: se houver múltiplos sócios por empresa (linhas repetidas), mantenha todas — o SDR decide quem abordar
- **Encoding**: normalize strings antes de usar como nome de arquivo (remova acentos, substitua espaços)
- **Erros de fórmula**: não use fórmulas Excel — calcule tudo em Python e escreva valores estáticos
