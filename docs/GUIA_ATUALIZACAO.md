# 📋 Guia de Atualização Semanal — Dashboard CS Pós-Graduações

> Este guia explica como atualizar o dashboard toda semana e publicar no GitHub Pages.
> Tempo estimado: **menos de 5 minutos por semana**.

---

## 🗂️ Pré-requisitos (apenas na primeira vez)

### 1. Instalar dependência Python
Abra o Terminal (Prompt de Comando ou PowerShell) e execute:
```bash
pip install openpyxl
```

### 2. Configurar o repositório GitHub
Execute os comandos abaixo na pasta do projeto:

```bash
# Acessar a pasta do projeto
cd "C:\Users\insti\Documents\Claude\Projects\Relatório semanal - unificado"

# Inicializar o repositório local
git init

# Adicionar o repositório remoto (substitua SEU-USUARIO pelo seu usuário GitHub)
git remote add origin https://github.com/SEU-USUARIO/relatorio-semanal-pos.git

# Fazer o primeiro commit e enviar tudo
git add .
git commit -m "feat: dashboard unificado inicial — 3 semanas (25/05, 01/06, 08/06)"
git push -u origin main
```

### 3. Ativar GitHub Pages
1. Acesse o repositório no GitHub: `https://github.com/SEU-USUARIO/relatorio-semanal-pos`
2. Clique em **Settings** (Configurações)
3. No menu lateral, clique em **Pages**
4. Em *Source*, selecione **Deploy from a branch**
5. Selecione **Branch: main** e **Folder: / (root)**
6. Clique em **Save**
7. Aguarde ~2 minutos e acesse: `https://SEU-USUARIO.github.io/relatorio-semanal-pos/dashboard_unificado.html`

---

## 🔄 Fluxo Semanal (toda semana)

### Passo 1 — Colocar a planilha da semana na pasta correta

Cada planilha deve seguir o padrão de nome `Semana_DD-MM.xlsx` e ficar na pasta do respectivo curso:

```
C:\Users\insti\Desktop\Relatórios Semanais\
    ├── Engenharia de Dados\Semana_15-06.xlsx   ← nova semana
    ├── Arquitetura Azure\Semana_15-06.xlsx
    ├── IA Aplicada a Negócios\Semana_15-06.xlsx
    └── MBA IA Aplicada ao Direito\Semana_15-06.xlsx
```

> ⚠️ O nome deve ser exatamente `Semana_DD-MM.xlsx` (com underscore, dois dígitos para dia e mês).

---

### Passo 2 — Gerar o dashboard atualizado

Abra o Terminal na pasta do projeto e execute:

```bash
cd "C:\Users\insti\Documents\Claude\Projects\Relatório semanal - unificado"
python scripts/gerar_dashboard.py
```

O script vai:
- Ler TODAS as planilhas disponíveis em `C:\Users\insti\Desktop\Relatórios Semanais`
- Extrair automaticamente: Status de Matrícula, Desempenho Acadêmico e CSAT
- Gerar o `dashboard_unificado.html` atualizado
- Exibir um resumo dos dados processados

**Saída esperada:**
```
📂 Fonte: C:\Users\insti\Desktop\Relatórios Semanais
📄 Saída: dashboard_unificado.html

🔍 Lendo planilhas...
  📂 ed / 15-06 → lendo...
  📂 az / 15-06 → lendo...
  📂 ia / 15-06 → lendo...
  📂 mba / 15-06 → lendo...

✅ Semanas coletadas: 01-06, 08-06, 15-06
🔨 Gerando dashboard...

✅ Dashboard gerado com sucesso!
   📄 Arquivo: dashboard_unificado.html (75 KB)
```

> 💡 Se quiser incluir apenas a semana nova, use: `python scripts/gerar_dashboard.py --semana 15-06`

---

### Passo 3 — Publicar no GitHub Pages

```bash
bash scripts/publicar.sh "Relatório semana 15/06"
```

O script vai:
- Fazer `git add` no dashboard atualizado
- Criar o commit com a mensagem informada
- Fazer `git push` para o GitHub
- Exibir o link direto do GitHub Pages

**Saída esperada:**
```
================================================
  📊 Dashboard CS — Publicando no GitHub Pages
================================================

📁 Adicionando arquivos ao Git...
💾 Fazendo commit: Relatório semana 15/06
🚀 Enviando para o GitHub...

✅ Dashboard publicado com sucesso!

   🔗 Acesse em:
   https://SEU-USUARIO.github.io/relatorio-semanal-pos/dashboard_unificado.html

   ⏱️  Aguarde ~2 minutos para o GitHub Pages atualizar.
```

---

## 🔗 Compartilhando com a Diretoria e Time de CS

Após a publicação, basta enviar o link:
```
https://SEU-USUARIO.github.io/relatorio-semanal-pos/dashboard_unificado.html
```

O dashboard:
- ✅ Abre direto no navegador, sem necessidade de download
- ✅ Funciona em qualquer computador ou celular
- ✅ Atualiza automaticamente a cada publicação
- ✅ Não expõe os dados brutos dos alunos (planilhas ficam apenas local)

---

## 📝 Registrar no Histórico de Semanas

Ao publicar, adicione uma linha na tabela do `README.md`:

```markdown
| 15/06 | 2026-06-15 | Otacílio | Breve observação da semana |
```

---

## 🛠️ Solução de Problemas

### ❌ "openpyxl não instalado"
```bash
pip install openpyxl
# ou, se estiver usando Python 3 explícito:
pip3 install openpyxl
```

### ❌ "Pasta não encontrada"
Verifique se as planilhas estão em `C:\Users\insti\Desktop\Relatórios Semanais\{NomeDoCurso}\Semana_DD-MM.xlsx`.

### ❌ "Nenhuma semana encontrada"
O arquivo deve se chamar exatamente `Semana_DD-MM.xlsx` (ex: `Semana_15-06.xlsx`). Verifique letras maiúsculas e o underscore.

### ❌ Erro ao fazer push
1. Verifique se está logado no GitHub: `git config user.email`
2. Se estiver usando HTTPS, pode pedir token de acesso pessoal (PAT)
3. Acesse `github.com > Settings > Developer settings > Personal access tokens`

### ❌ GitHub Pages não atualizou
- Aguarde até 5 minutos após o push
- Verifique em `Settings > Pages` se está ativado corretamente
- Limpe o cache do navegador (Ctrl+Shift+R)

---

## 📅 Resumo da Rotina Semanal

| Ação | Comando | Tempo |
|---|---|---|
| 1. Mover planilhas | Manual (Copiar/Colar) | ~1 min |
| 2. Gerar dashboard | `python scripts/gerar_dashboard.py` | ~30s |
| 3. Publicar | `bash scripts/publicar.sh "Relatório semana XX/XX"` | ~30s |
| 4. Compartilhar link | Copiar e enviar | ~1 min |

**Total: menos de 5 minutos ✅**

---

> Dúvidas ou ajustes: Otacílio Cunha — cunharezende85@gmail.com
