# Script para configurar o repositório GitHub
# Uso: .\git-setup.ps1 seu-usuario

param(
    [Parameter(Mandatory=$true)]
    [string]$usuario
)

$repoName = "conversor_md_word"
$repoUrl = "https://github.com/$usuario/$repoName.git"

Write-Host "`n🔧 Configurando repositório remoto..." -ForegroundColor Cyan
Write-Host "📦 Repositório: $repoUrl" -ForegroundColor White

# Verificar se já existe um remote
$existingRemote = git remote get-url origin 2>$null

if ($existingRemote) {
    Write-Host "`n⚠️  Remote 'origin' já existe: $existingRemote" -ForegroundColor Yellow
    $resposta = Read-Host "Deseja substituir? (S/N)"
    
    if ($resposta -eq "S" -or $resposta -eq "s") {
        Write-Host "🔄 Removendo remote antigo..." -ForegroundColor Cyan
        git remote remove origin
        
        Write-Host "➕ Adicionando novo remote..." -ForegroundColor Cyan
        git remote add origin $repoUrl
        
        Write-Host "✅ Remote atualizado com sucesso!" -ForegroundColor Green
    } else {
        Write-Host "❌ Operação cancelada." -ForegroundColor Red
        exit
    }
} else {
    Write-Host "➕ Adicionando remote..." -ForegroundColor Cyan
    git remote add origin $repoUrl
    Write-Host "✅ Remote adicionado com sucesso!" -ForegroundColor Green
}

Write-Host "`n🌿 Configurando branch principal..." -ForegroundColor Cyan
git branch -M main

Write-Host "`n📋 Verificando configuração..." -ForegroundColor Cyan
git remote -v

Write-Host "`n🚀 Pronto! Agora você pode usar:" -ForegroundColor Green
Write-Host "   .\git-push.ps1 `"mensagem do commit`"" -ForegroundColor White
Write-Host "`nou para o primeiro push:" -ForegroundColor Yellow
Write-Host "   git push -u origin main" -ForegroundColor White
Write-Host ""
