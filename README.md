# 📊 Dashboard Unificado — Pós-Graduação CS

> Dashboard executivo interativo para análise semanal de 4 pós-graduações.  
> Acesso via GitHub Pages: **[Ver Dashboard →](https://cunharezende85-boop.github.io/relatorio-semanal-pos/dashboard_unificado.html)**

---

## 🎯 O que é este projeto

Sistema de monitoramento semanal de Customer Success para 4 cursos de pós-graduação:

| Curso | Cor | Sigla |
|---|---|---|
| Engenharia de Dados | 🔶 Laranja | `ed` |
| Arquitetura Azure | 🔷 Azul | `az` |
| IA Aplicada a Negócios | 🟣 Lilás | `ia` |
| MBA IA Aplicada ao Direito | 🟡 Amarelo | `mba` |

### Indicadores monitorados por curso
- ✅ **Matrículas Ativas** / ⏳ **Pré-Confirmadas** / 🔴 **Cancelamentos**
- 📚 **Desempenho Acadêmico** por disciplina (nota + consumo + não realizados)
- ⭐ **CSAT** por disciplina com análise de confiabilidade amostral
- 🧑‍🎓 **Acesso dos alunos** (0-7d / 8-14d / 15-30d / +30d / Nunca)
- 💡 **Insights estratégicos** com diagnóstico e recomendações acionáveis

---

## 📁 Estrutura do Repositório

```
relatorio-semanal-pos/
│
├── dashboard_unificado.html     ← Dashboard principal (atualizado toda semana)
│
├── dados/
│   └── semanas/                 ← Planilhas .xlsx ficam APENAS local (não sobem ao GitHub)
│       └── .gitkeep
│
├── scripts/
│   ├── gerar_dashboard.py       ← Lê as planilhas e gera o dashboard atualizado
│   └── publicar.sh              ← Faz commit + push para o GitHub automaticamente
│
├── docs/
│   └── GUIA_ATUALIZACAO.md      ← Passo a passo para atualizar toda semana
│
├── .gitignore                   ← Arquivos que NÃO sobem ao GitHub
└── README.md                    ← Este arquivo
```

---

## 🚀 Como usar toda semana (Fluxo Completo)

### Pré-requisitos (apenas na primeira vez)
```bash
pip install openpyxl
```

### Fluxo semanal — 3 passos

#### 1. Copiar as planilhas da semana
Coloque os arquivos `.xlsx` de cada curso na pasta:
```
C:\Users\insti\Desktop\Relatórios Semanais\
    ├── Engenharia de Dados\Semana_DD-MM.xlsx
    ├── Arquitetura Azure\Semana_DD-MM.xlsx
    ├── IA Aplicada a Negócios\Semana_DD-MM.xlsx
    └── MBA IA Aplicada ao Direito\Semana_DD-MM.xlsx
```

#### 2. Gerar o dashboard atualizado
```bash
python scripts/gerar_dashboard.py --semana 15-06
```
O script vai ler as planilhas, extrair os dados reais e regenerar o `dashboard_unificado.html`.

#### 3. Publicar no GitHub Pages
```bash
bash scripts/publicar.sh "Relatório semana 15/06"
```
Aguarde ~2 minutos e o link estará atualizado automaticamente.

---

## 🔄 Como atualizar quando há mudanças no dashboard

Quando o layout ou os insights precisam de ajuste (ex: nova disciplina, mudança de estrutura):

```bash
# 1. Edite o arquivo diretamente
# 2. Faça commit com descrição clara
git add dashboard_unificado.html
git commit -m "feat: adiciona disciplina X ao curso Azure — semana 15/06"
git push
```

### Convenção de commits
| Prefixo | Quando usar |
|---|---|
| `feat:` | Nova funcionalidade ou seção no dashboard |
| `data:` | Atualização semanal de dados |
| `fix:` | Correção de dado incorreto ou bug visual |
| `style:` | Mudança visual sem alterar dados |
| `docs:` | Atualização do README ou documentação |

---

## 📎 Link do Dashboard

O dashboard é publicado automaticamente via **GitHub Pages**:

```
https://seu-usuario.github.io/relatorio-semanal-pos/dashboard_unificado.html
```

> **Substitua `seu-usuario`** pelo seu nome de usuário do GitHub após criar o repositório.

---

## 👥 Acesso para o time

Para compartilhar com a diretoria e o time de CS:
1. Envie o link do GitHub Pages por e-mail ou WhatsApp
2. O dashboard abre direto no navegador — sem precisar instalar nada
3. É responsivo e funciona em celular também

---

## 📋 Histórico de Semanas

| Semana | Data do Relatório | Responsável | Observações |
|---|---|---|---|
| 25/05 | 2026-05-25 | Otacílio | Semana base |
| 01/06 | 2026-06-01 | Otacílio | Entrada nova disciplina Azure |
| 08/06 | 2026-06-08 | Otacílio | Versão com KPIs de cancelamento |

> Adicione uma linha nesta tabela toda semana ao publicar.

---

## 🛠️ Suporte

Dúvidas sobre o dashboard ou o processo de atualização:  
**Responsável CS:** Otacílio Cunha — cunharezende85@gmail.com
