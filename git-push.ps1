# Script para commit e push no GitHub
# Uso: .\git-push.ps1 "mensagem do commit"

param(
    [Parameter(Mandatory=$true)]
    [string]$mensagem
)

Write-Host "`n🔍 Verificando status do Git..." -ForegroundColor Cyan
git status

Write-Host "`n📝 Adicionando arquivos..." -ForegroundColor Cyan
git add .

Write-Host "`n💾 Fazendo commit..." -ForegroundColor Yellow
git commit -m $mensagem

Write-Host "`n🚀 Enviando para o GitHub..." -ForegroundColor Green
git push origin main

if ($LASTEXITCODE -eq 0) {
    Write-Host "`n✅ Commit e push realizados com sucesso!" -ForegroundColor Green
} else {
    Write-Host "`n❌ Erro ao enviar para o GitHub." -ForegroundColor Red
    Write-Host "💡 Dica: Verifique se você configurou o remote:" -ForegroundColor Yellow
    Write-Host "   git remote add origin https://github.com/seu-usuario/conversor_md_word.git" -ForegroundColor White
}

Write-Host ""
