# 🚀 Scripts Git - Guia Rápido

Scripts PowerShell para facilitar o uso do Git neste projeto.

---

## 📝 Scripts Disponíveis

### 1. `git-setup.ps1` - Configuração Inicial

Configura o repositório remoto do GitHub pela primeira vez.

**Uso:**
```powershell
.\git-setup.ps1 seu-usuario-github
```

**Exemplo:**
```powershell
.\git-setup.ps1 joaosilva
```

Isso configurará o remote como: `https://github.com/joaosilva/conversor_md_word.git`

---

### 2. `git-push.ps1` - Commit e Push Rápido

Adiciona todos os arquivos, faz commit e push para o GitHub em um único comando.

**Uso:**
```powershell
.\git-push.ps1 "mensagem do commit"
```

**Exemplos:**
```powershell
.\git-push.ps1 "Adiciona suporte a fórmulas LaTeX"
.\git-push.ps1 "Fix: Corrige bug na conversão de tabelas"
.\git-push.ps1 "Docs: Atualiza README com novos exemplos"
```

---

## 🔧 Passo a Passo Completo

### Primeira vez (Configuração Inicial)

1. **Crie o repositório no GitHub**
   - Acesse: https://github.com/new
   - Nome: `conversor_md_word`
   - **NÃO** marque "Initialize with README"
   - Clique em "Create repository"

2. **Configure o remote local**
   ```powershell
   .\git-setup.ps1 seu-usuario
   ```

3. **Faça o primeiro push**
   ```powershell
   git push -u origin main
   ```

### Uso diário

Depois da configuração inicial, para fazer commits:

```powershell
# Método 1: Usando o script (recomendado)
.\git-push.ps1 "Descrição das mudanças"

# Método 2: Git tradicional
git add .
git commit -m "Descrição das mudanças"
git push
```

---

## 💡 Dicas

### Mensagens de Commit

Use prefixos para organizar:

- `feat:` - Nova funcionalidade
- `fix:` - Correção de bug
- `docs:` - Alteração na documentação
- `style:` - Formatação, sem mudança de código
- `refactor:` - Refatoração de código
- `test:` - Adição/modificação de testes
- `chore:` - Tarefas de manutenção

**Exemplos:**
```powershell
.\git-push.ps1 "feat: Adiciona suporte a imagens embutidas"
.\git-push.ps1 "fix: Corrige conversão de caracteres especiais"
.\git-push.ps1 "docs: Atualiza guia de instalação"
```

### Ver histórico de commits

```powershell
git log --oneline
```

### Ver diferenças antes de commitar

```powershell
git diff
```

### Ver status dos arquivos

```powershell
git status
```

---

## ⚠️ Solução de Problemas

### Erro: "execution of scripts is disabled"

Execute como administrador:
```powershell
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```

### Erro: "fatal: 'origin' does not appear to be a git repository"

Execute novamente o setup:
```powershell
.\git-setup.ps1 seu-usuario
```

### Erro ao fazer push pela primeira vez

Use:
```powershell
git push -u origin main
```

---

## 📚 Comandos Git Úteis

```powershell
# Desfazer último commit (mantém alterações)
git reset --soft HEAD~1

# Desfazer alterações em um arquivo
git checkout -- arquivo.py

# Ver branches
git branch -a

# Atualizar repositório local
git pull origin main

# Clonar o repositório em outra máquina
git clone https://github.com/seu-usuario/conversor_md_word.git
```

---

**💡 Precisa de ajuda?** Consulte a [documentação oficial do Git](https://git-scm.com/doc)
