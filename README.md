# 📝 MD ⇄ DOCX Converter

![Python](https://img.shields.io/badge/Python-3.12+-blue)
![License](https://img.shields.io/badge/License-MIT-green)

Conversor bidirecional de arquivos **Markdown** ⇄ **Word** com interface gráfica intuitiva.

## ✨ Destaques

- 🔄 **Conversão Bidirecional**: MD → DOCX e DOCX → MD
- 📊 **Tabelas**: Preservação completa de estrutura e formatação
- 🎨 **Formatação Rica**: Negrito, itálico, tachado, sublinhado, highlight, super/subscrito
- 🔗 **Hyperlinks**: Links, autolinks e emails preservados
- 📐 **Fórmulas LaTeX**: Equações nativas do Word ($E=mc^2$, $$\sum...$$)
- 💬 **Citações e Código**: Blockquotes e blocos de código com syntax highlighting
- 🖼️ **Imagens**: Placeholders para referências de imagens
- 🚀 **Interface Moderna**: GUI Tkinter com processamento assíncrono
- 📁 **Multi-arquivos**: Selecione e converta vários arquivos de uma vez

- 🚀 **Interface Moderna**: GUI Tkinter com processamento assíncrono
- � **Multi-arquivos**: Selecione e converta vários arquivos de uma vez

---

## 🚀 Início Rápido

### Pré-requisitos

- Python 3.12+ ([Download](https://www.python.org/downloads/))
- pip (incluído com Python)

### Instalação

```bash
# Clone o repositório
git clone https://github.com/seu-usuario/conversor_md_word.git
cd conversor_md_word

# Crie e ative o ambiente virtual
python -m venv .venv

# Windows PowerShell
.\.venv\Scripts\Activate.ps1

# Linux/Mac
source .venv/bin/activate

# Instale as dependências
pip install -r requirements.txt

# Execute a aplicação
python app.py
```

---

## 💡 Como Usar

1. **Execute** `python app.py`
2. **Escolha a operação**: MD → DOCX ou DOCX → MD
3. **Selecione arquivos**: Múltipla seleção com Ctrl/Cmd
4. **Escolha o destino**: Personalize local e nome (opcional)
5. **Pronto!** Acompanhe o progresso na área de status

---

## � Funcionalidades Completas

### Formatação Inline
- **Negrito**: `**texto**` → **texto**
- **Itálico**: `*texto*` → *texto*
- **Tachado**: `~~texto~~` → ~~texto~~
- **Sublinhado**: `<u>texto</u>` → <u>texto</u>
- **Highlight**: `==texto==` → ==texto==
- **Super/Subscrito**: `x^2^` → x², `H~2~O` → H₂O
- **Código Inline**: `` `código` `` → `código`

### Estrutura
- **Títulos**: `# H1` até `###### H6`
- **Listas**: Numeradas e não numeradas
- **Tabelas**: Completas com cabeçalhos e formatação de células
- **Citações**: `> texto` → Blockquote
- **Blocos de Código**: ` ```linguagem ` com syntax highlighting

### Elementos Avançados
- **Links**: `[texto](url)`, `<https://url>`, `<email@domain.com>`
- **Imagens**: `![alt](url)` → Placeholder textual
- **Fórmulas LaTeX**: 
  - Inline: `$E = mc^2$` → Equação nativa do Word
  - Display: `$$\sum_{i=1}^{n}$$` → Equação centralizada
- **Caracteres Especiais**: `\*`, `\_`, etc.

> 📖 **Documentação completa**: Veja [FUNCIONALIDADES_IMPLEMENTADAS.md](FUNCIONALIDADES_IMPLEMENTADAS.md) para detalhes e limitações

---

## 🛠️ Tecnologias

| Biblioteca | Uso |
|------------|-----|
| **Tkinter** | Interface gráfica nativa |
| **python-docx** | Manipulação de arquivos Word |
| **markdown2** | Parser Markdown |
| **latex2mathml** | Conversão de fórmulas matemáticas |
| **lxml** | Processamento XML/XSLT |

---

## 📁 Estrutura

```
conversor_md_word/
├── app.py                              # Interface gráfica
├── converter.py                        # Motor de conversão
├── requirements.txt                    # Dependências
├── FUNCIONALIDADES_IMPLEMENTADAS.md    # Documentação completa
└── .gitignore                          # Arquivos ignorados
```

---

## 🤝 Contribuindo

Contribuições são bem-vindas! Para contribuir:

1. Fork o projeto
2. Crie uma branch: `git checkout -b feature/nova-funcionalidade`
3. Commit suas mudanças: `git commit -m 'Adiciona nova funcionalidade'`
4. Push para a branch: `git push origin feature/nova-funcionalidade`
5. Abra um Pull Request

---

## � Licença

Este projeto está sob a licença MIT. Veja o arquivo `LICENSE` para mais detalhes.

---

## 🐛 Problemas Conhecidos

- Imagens não são embutidas no DOCX (apenas placeholders)
- Extração LaTeX do Word gera texto simplificado (não LaTeX perfeito)
- Links por referência `[texto][ref]` não são resolvidos

---

## 📧 Suporte

Encontrou um bug ou tem uma sugestão? [Abra uma issue](https://github.com/seu-usuario/conversor_md_word/issues)

---

<div align="center">
  Feito com ❤️ em Python
</div>
- ✅ Listas com bullet points
- ✅ Listas numeradas
- ✅ Formatação de texto (negrito/itálico)
- ✅ Estrutura de parágrafos
- ✅ Citações e blocos especiais
- ✅ **Tabelas** (convertidas para formato Markdown)

---

## 📝 Exemplos

### Exemplo de conversão MD → DOCX

**Entrada (arquivo.md):**
```markdown
# Título Principal

Este é um parágrafo com **negrito** e *itálico*.

## Subtítulo

* Item 1
* Item 2
* Item 3

1. Primeiro
2. Segundo
3. Terceiro

| Coluna 1 | Coluna 2 |
|----------|----------|
| Dado A   | Dado B   |
```

**Resultado:** Arquivo `arquivo.docx` com formatação preservada (incluindo tabela!)

### Exemplo de conversão DOCX → MD

**Entrada:** arquivo.docx com títulos, listas e tabelas  
**Resultado:** arquivo.md com sintaxe Markdown correta (incluindo tabelas!)

### Exemplo de Tabelas

<div align="center">
  Feito com ❤️ em Python
</div>

