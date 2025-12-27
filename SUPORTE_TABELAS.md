# 📊 Suporte a Tabelas - Documentação

## ✨ Nova Funcionalidade Implementada

O **MD ⇄ DOCX Converter** agora suporta **conversão completa de tabelas**!

---

## 🎯 O que foi implementado

### ✅ Conversão MD → DOCX
- Detecta tabelas em formato Markdown
- Ignora automaticamente linhas separadoras (`|---|---|`)
- Cria tabelas no Word com estilo "Light Grid Accent 1"
- Primeira linha formatada como **cabeçalho** (negrito)
- Preserva células vazias
- Suporta formatação básica (negrito/itálico) dentro das células

### ✅ Conversão DOCX → MD
- Detecta todas as tabelas no documento Word
- Preserva a ordem (tabelas e parágrafos intercalados)
- Gera formato Markdown correto com separadores
- Primeira linha automaticamente como cabeçalho
- Mantém células vazias
- Extrai texto de células com múltiplos parágrafos

---

## 📋 Formato de Tabela Suportado

### Markdown
```markdown
| Coluna 1 | Coluna 2 | Coluna 3 |
|----------|----------|----------|
| Dado A   | Dado B   | Dado C   |
| Dado D   | Dado E   | Dado F   |
```

### Características:
- ✅ Primeira linha = cabeçalho
- ✅ Segunda linha = separador (ignorada na conversão)
- ✅ Linhas seguintes = dados
- ✅ Células vazias permitidas: `| | |`
- ✅ Formatação inline: `| **Negrito** | *Itálico* |`

---

## 🔄 Exemplos de Conversão

### Exemplo 1: Tabela Simples

**Markdown (entrada):**
```markdown
| Nome | Idade | Cidade |
|------|-------|--------|
| João | 25    | São Paulo |
| Maria | 30   | Rio de Janeiro |
```

**Word (resultado):**
```
┌────────┬────────┬────────────────┐
│ Nome   │ Idade  │ Cidade         │ (Cabeçalho em negrito)
├────────┼────────┼────────────────┤
│ João   │ 25     │ São Paulo      │
│ Maria  │ 30     │ Rio de Janeiro │
└────────┴────────┴────────────────┘
```

**Markdown (conversão reversa):**
```markdown
| Nome | Idade | Cidade |
|---|---|---|
| João | 25 | São Paulo |
| Maria | 30 | Rio de Janeiro |
```

---

### Exemplo 2: Tabela com Células Vazias

**Markdown:**
```markdown
| Produto | Preço | Estoque |
|---------|-------|---------|
| Mouse   | R$ 50 |         |
| Teclado |       | 10      |
```

**Resultado:** Células vazias são preservadas em ambas as direções!

---

### Exemplo 3: Tabela com Formatação

**Markdown:**
```markdown
| Status | Descrição | Prioridade |
|--------|-----------|------------|
| ✅     | **Concluído** | *Baixa* |
| ⚠️     | **Pendente** | *Alta* |
```

**Word:** Formatação negrito/itálico é preservada nas células.

---

## 🛠️ Detalhes Técnicos

### Métodos Adicionados

#### `_add_table_to_doc(doc, table_lines)`
- **Função:** Converte linhas Markdown de tabela para tabela Word
- **Processo:**
  1. Remove linhas separadoras
  2. Extrai células de cada linha
  3. Cria tabela no Word
  4. Aplica estilo "Light Grid Accent 1"
  5. Formata primeira linha como cabeçalho

#### `_table_to_markdown(table)`
- **Função:** Converte tabela Word para linhas Markdown
- **Processo:**
  1. Itera por todas as linhas da tabela
  2. Extrai texto de cada célula
  3. Monta formato `| col1 | col2 |`
  4. Adiciona separador após primeira linha

#### `_paragraph_to_markdown(paragraph)`
- **Função:** Converte parágrafo Word para linha Markdown
- **Mantém:** Headings, listas, formatação, etc.

### Modificações no Fluxo

**MD → DOCX:**
```python
# Detecta linha com pipes
if '|' in line and line.strip().startswith('|'):
    # Coleta todas as linhas da tabela
    # Chama _add_table_to_doc()
```

**DOCX → MD:**
```python
# Itera por elementos do documento (tabelas E parágrafos)
for element in doc.element.body:
    if element.tag.endswith('tbl'):  # É tabela
        # Chama _table_to_markdown()
    elif element.tag.endswith('p'):  # É parágrafo
        # Chama _paragraph_to_markdown()
```

---

## ✅ Testes Realizados

### Teste 1: MD → DOCX
- ✅ Tabela simples
- ✅ Tabela com células vazias
- ✅ Tabela com formatação
- ✅ Múltiplas tabelas no mesmo documento
- ✅ Texto antes e depois de tabelas

### Teste 2: DOCX → MD
- ✅ Tabelas são detectadas corretamente
- ✅ Ordem preservada (texto + tabela + texto)
- ✅ Formato Markdown correto gerado
- ✅ Separador adicionado automaticamente

### Teste 3: Ciclo Completo (MD → DOCX → MD)
- ✅ Estrutura de tabela preservada
- ✅ Conteúdo das células mantido
- ✅ Células vazias funcionam corretamente

---

## 📊 Limitações Conhecidas

### Formatação Complexa
- ❌ Mesclagem de células não suportada
- ❌ Bordas customizadas não preservadas
- ❌ Cores de fundo não convertidas
- ❌ Alinhamento customizado (centro/direita) não mantido

### Conteúdo das Células
- ⚠️ Formatação inline básica (negrito/itálico) funciona
- ⚠️ Links e imagens dentro de células podem não funcionar
- ⚠️ Listas dentro de células não suportadas

### Tabelas Complexas
- ⚠️ Tabelas aninhadas não suportadas
- ⚠️ Tabelas muito grandes podem ter problemas de layout

---

## 🎯 Casos de Uso

### 1. Documentação Técnica
```markdown
| Comando | Descrição | Exemplo |
|---------|-----------|---------|
| git add | Adiciona arquivo | `git add .` |
| git commit | Salva mudanças | `git commit -m "msg"` |
```

### 2. Relatórios
```markdown
| Mês | Vendas | Crescimento |
|-----|--------|-------------|
| Jan | 1000   | 10%         |
| Fev | 1100   | 10%         |
```

### 3. Listas Comparativas
```markdown
| Recurso | Plano A | Plano B |
|---------|---------|---------|
| Usuários | 10 | Ilimitado |
| Espaço | 100GB | 1TB |
```

---

## 🚀 Como Usar

### Via Interface Gráfica
1. Abra o conversor: `python app.py`
2. Selecione o arquivo com tabelas
3. Escolha a conversão desejada
4. As tabelas serão convertidas automaticamente!

### Via Código Python
```python
from converter import FileConverter

converter = FileConverter()

# MD → DOCX
converter.md_to_docx('documento_com_tabela.md', 'resultado.docx')

# DOCX → MD
converter.docx_to_md('documento.docx', 'resultado.md')
```

---

## 📝 Arquivo de Teste

Um arquivo de teste completo (`teste_tabelas.md`) foi incluído com:
- ✅ Tabela simples
- ✅ Tabela com células vazias
- ✅ Tabela com formatação
- ✅ Múltiplas tabelas
- ✅ Texto intercalado

**Execute o teste:**
```bash
python -c "from converter import FileConverter; c = FileConverter(); print(c.md_to_docx('teste_tabelas.md'))"
```

---

## 🎉 Benefícios

✅ **Documentação Completa:** Agora você pode converter documentos técnicos completos  
✅ **Relatórios:** Tabelas de dados são preservadas  
✅ **Listas Comparativas:** Perfeito para specs e comparações  
✅ **Bidirecional:** Funciona em ambas as direções  
✅ **Automático:** Detecção e conversão automática  

---

## 🔄 Roadmap Futuro

Possíveis melhorias:
- [ ] Suporte a mesclagem de células
- [ ] Preservar alinhamento de colunas
- [ ] Suporte a cores de fundo
- [ ] Bordas customizadas
- [ ] Tabelas com cabeçalhos verticais
- [ ] Exportar para CSV como opção

---

**As tabelas agora são totalmente suportadas! 📊✨**
