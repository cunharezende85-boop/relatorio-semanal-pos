#!/bin/bash
# =============================================================
# publicar.sh — Publica o dashboard atualizado no GitHub Pages
# Uso: bash scripts/publicar.sh "Relatório semana 15/06"
# =============================================================

set -e

MENSAGEM=${1:-"data: atualização semanal do dashboard"}

echo ""
echo "=================================================="
echo "  📊 Dashboard CS — Publicando no GitHub Pages"
echo "=================================================="
echo ""

# Verificar se está em um repositório Git
if ! git rev-parse --is-inside-work-tree > /dev/null 2>&1; then
  echo "❌ ERRO: Esta pasta não é um repositório Git."
  echo "   Execute primeiro: git init && git remote add origin <URL>"
  exit 1
fi

# Verificar se o dashboard existe
if [ ! -f "dashboard_unificado.html" ]; then
  echo "❌ ERRO: dashboard_unificado.html não encontrado."
  echo "   Gere o dashboard antes de publicar."
  exit 1
fi

echo "📁 Adicionando arquivos ao Git..."
git add dashboard_unificado.html
git add README.md 2>/dev/null || true
git add docs/ 2>/dev/null || true

# Verificar se há mudanças para commitar
if git diff --cached --quiet; then
  echo "⚠️  Nenhuma alteração detectada. O dashboard já está atualizado."
  exit 0
fi

echo "💾 Fazendo commit: $MENSAGEM"
git commit -m "$MENSAGEM"

echo "🚀 Enviando para o GitHub..."
git push origin main 2>/dev/null || git push origin master 2>/dev/null || {
  echo "❌ ERRO ao fazer push. Verifique sua conexão e permissões."
  exit 1
}

echo ""
echo "✅ Dashboard publicado com sucesso!"
echo ""
echo "   🔗 Acesse em:"
REMOTE=$(git remote get-url origin 2>/dev/null || echo "")
if [ -n "$REMOTE" ]; then
  USER=$(echo "$REMOTE" | sed -E 's|.*github\.com[:/]([^/]+)/.*|\1|')
  REPO=$(echo "$REMOTE" | sed -E 's|.*github\.com[:/][^/]+/(.+)(\.git)?$|\1|' | sed 's/\.git$//')
  echo "   https://${USER}.github.io/${REPO}/dashboard_unificado.html"
fi
echo ""
echo "   ⏱️  Aguarde ~2 minutos para o GitHub Pages atualizar."
echo ""
