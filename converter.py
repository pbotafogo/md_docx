"""
Módulo de conversão de arquivos MD ⇄ DOCX
Responsável por todas as operações de conversão entre formatos
"""

import re
from pathlib import Path
from typing import Optional

import markdown2
from docx import Document
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT, WD_COLOR_INDEX
from docx.shared import Inches, Pt, RGBColor
from docx.oxml.shared import OxmlElement
from docx.oxml.ns import qn
from latex2mathml.converter import convert as latex2mathml
from lxml import etree


class FileConverter:
    """Classe responsável pelas conversões de arquivos"""

    def __init__(self):
        """Inicializa o conversor"""
        self.supported_md_extensions = ['.md', '.markdown']
        self.supported_docx_extensions = ['.docx']

    def md_to_docx(self, md_file_path: str, output_path: str = None) -> tuple[bool, str]:
        """
        Converte arquivo Markdown para Word

        Args:
            md_file_path: Caminho do arquivo .md
            output_path: Caminho de saída (opcional). Se None, salva na mesma pasta

        Returns:
            Tupla (sucesso: bool, mensagem: str)
        """
        try:
            md_path = Path(md_file_path)

            # Validar se o arquivo existe
            if not md_path.exists():
                return False, f"Arquivo não encontrado: {md_file_path}"

            # Validar extensão
            if md_path.suffix.lower() not in self.supported_md_extensions:
                return False, f"Formato não suportado: {md_path.suffix}"

            # Ler conteúdo do arquivo Markdown
            with open(md_path, 'r', encoding='utf-8') as f:
                md_content = f.read()

            # Criar documento Word
            doc = Document()

            # Processar o conteúdo markdown linha por linha
            lines = md_content.split('\n')
            i = 0

            while i < len(lines):
                line = lines[i].rstrip()

                # Ignorar linhas vazias (mas adicionar espaçamento)
                if not line:
                    i += 1
                    continue

                # Processar Headers (# até ######)
                if line.startswith('#'):
                    level = len(line) - len(line.lstrip('#'))
                    text = line.lstrip('#').strip()
                    text = self._clean_markdown_formatting(text)

                    heading = doc.add_heading(text, level=min(level, 9))
                    i += 1
                    continue

                # Processar listas não ordenadas (* ou -)
                if line.lstrip().startswith(('* ', '- ', '+ ')):
                    list_items = []
                    while i < len(lines) and lines[i].lstrip().startswith(('* ', '- ', '+ ')):
                        item_text = lines[i].lstrip()[2:].strip()
                        item_text = self._clean_markdown_formatting(item_text)
                        list_items.append(item_text)
                        i += 1

                    for item in list_items:
                        doc.add_paragraph(item, style='List Bullet')
                    continue

                # Processar listas numeradas (1. 2. etc)
                if re.match(r'^\s*\d+\.\s', line):
                    list_items = []
                    while i < len(lines) and re.match(r'^\s*\d+\.\s', lines[i]):
                        item_text = re.sub(
                            r'^\s*\d+\.\s', '', lines[i]).strip()
                        item_text = self._clean_markdown_formatting(item_text)
                        list_items.append(item_text)
                        i += 1

                    for item in list_items:
                        doc.add_paragraph(item, style='List Number')
                    continue

                # Processar blocos de código (```)
                if line.strip().startswith('```'):
                    # Extrair linguagem (se houver)
                    lang_match = re.match(r'^```(\w+)?', line.strip())
                    language = lang_match.group(1) if lang_match and lang_match.group(1) else None
                    
                    code_lines = []
                    i += 1
                    while i < len(lines) and not lines[i].strip().startswith('```'):
                        code_lines.append(lines[i])
                        i += 1
                    i += 1  # Pular o ``` de fechamento

                    code_block = '\n'.join(code_lines)
                    
                    # Adicionar parágrafo de código com formatação monoespaçada
                    p = doc.add_paragraph()
                    run = p.add_run(code_block)
                    run.font.name = 'Consolas'
                    run.font.size = Pt(9)
                    try:
                        # Aplicar sombreamento cinza claro
                        shading_elm = OxmlElement('w:shd')
                        shading_elm.set(qn('w:fill'), 'F0F0F0')
                        p._element.get_or_add_pPr().append(shading_elm)
                    except Exception:
                        pass
                    
                    # Se houver linguagem, adicionar como comentário
                    if language:
                        p.insert_paragraph_before(f"[{language}]")
                    
                    continue

                # Processar citações/blockquotes (>)
                if line.strip().startswith('>'):
                    quote_lines = []
                    while i < len(lines) and lines[i].strip().startswith('>'):
                        # Remover > e espaços
                        quote_text = lines[i].strip()[1:].strip()
                        if quote_text:  # Ignorar linhas vazias de citação
                            quote_lines.append(quote_text)
                        i += 1
                    
                    # Adicionar citação ao documento
                    for quote_line in quote_lines:
                        p = doc.add_paragraph(quote_line, style='Intense Quote')
                    continue

                # Processar tabelas (| col1 | col2 |)
                if '|' in line and line.strip().startswith('|'):
                    table_lines = []
                    # Coletar todas as linhas da tabela
                    while i < len(lines) and '|' in lines[i]:
                        table_lines.append(lines[i])
                        i += 1
                    
                    # Processar a tabela
                    if len(table_lines) > 0:
                        self._add_table_to_doc(doc, table_lines)
                    continue

                # Processar imagens ![alt](url)
                img_match = re.match(r'!\[([^\]]*)\]\(([^)]+)\)', line.strip())
                if img_match:
                    alt_text = img_match.group(1)
                    img_url = img_match.group(2)
                    
                    # Adicionar placeholder para imagem
                    p = doc.add_paragraph()
                    run = p.add_run(f"[Imagem: {alt_text if alt_text else img_url}]")
                    run.italic = True
                    run.font.color.rgb = RGBColor(128, 128, 128)
                    i += 1
                    continue

                # Processar fórmulas em bloco ($$...$$)
                if line.strip().startswith('$$'):
                    latex_lines = []
                    i += 1
                    while i < len(lines) and not lines[i].strip().startswith('$$'):
                        latex_lines.append(lines[i])
                        i += 1
                    i += 1  # Pular o $$ de fechamento
                    
                    latex_code = '\n'.join(latex_lines).strip()
                    if latex_code:
                        p = doc.add_paragraph()
                        self._insert_equation(p, latex_code, is_display=True)
                    continue

                # Processar parágrafos normais (pode conter links inline e fórmulas inline)
                text = self._clean_markdown_formatting(line)
                paragraph = doc.add_paragraph()
                self._add_formatted_text_with_math(paragraph, line)
                i += 1

            # Salvar documento
            if output_path is None:
                output_path = md_path.with_suffix('.docx')
            else:
                output_path = Path(output_path)

            doc.save(str(output_path))

            return True, f"✓ {md_path.name} → {output_path.name}"

        except Exception as e:
            return False, f"✗ Erro ao converter {md_file_path}: {str(e)}"

    def docx_to_md(self, docx_file_path: str, output_path: str = None) -> tuple[bool, str]:
        """
        Converte arquivo Word para Markdown

        Args:
            docx_file_path: Caminho do arquivo .docx
            output_path: Caminho de saída (opcional). Se None, salva na mesma pasta

        Returns:
            Tupla (sucesso: bool, mensagem: str)
        """
        try:
            docx_path = Path(docx_file_path)

            # Validar se o arquivo existe
            if not docx_path.exists():
                return False, f"Arquivo não encontrado: {docx_file_path}"

            # Validar extensão
            if docx_path.suffix.lower() not in self.supported_docx_extensions:
                return False, f"Formato não suportado: {docx_path.suffix}"

            # Abrir documento Word
            doc = Document(docx_path)

            # Lista para armazenar linhas markdown
            md_lines = []

            # Processar tabelas e parágrafos em ordem
            for element in doc.element.body:
                # Verificar se é uma tabela
                if element.tag.endswith('tbl'):
                    # Encontrar o objeto Table correspondente
                    for table in doc.tables:
                        if table._element == element:
                            md_table = self._table_to_markdown(table)
                            md_lines.extend(md_table)
                            md_lines.append('')  # Linha vazia após tabela
                            break
                # Verificar se é um parágrafo
                elif element.tag.endswith('p'):
                    # Encontrar o objeto Paragraph correspondente
                    for paragraph in doc.paragraphs:
                        if paragraph._element == element:
                            md_line = self._paragraph_to_markdown(paragraph)
                            if md_line is not None:
                                md_lines.append(md_line)
                            break

            # Salvar arquivo Markdown
            if output_path is None:
                output_path = docx_path.with_suffix('.md')
            else:
                output_path = Path(output_path)

            with open(output_path, 'w', encoding='utf-8') as f:
                f.write('\n'.join(md_lines))

            return True, f"✓ {docx_path.name} → {output_path.name}"

        except Exception as e:
            return False, f"✗ Erro ao converter {docx_file_path}: {str(e)}"

    def _add_table_to_doc(self, doc, table_lines: list):
        """
        Adiciona uma tabela ao documento Word a partir de linhas Markdown

        Args:
            doc: Documento Word
            table_lines: Lista de linhas da tabela em formato Markdown
        """
        # Filtrar linhas vazias e processar
        processed_lines = []
        for line in table_lines:
            stripped = line.strip()
            # Ignorar linha separadora (|---|---| ou |---------|)
            # Padrão: apenas hífens, pipes, espaços e dois-pontos
            if stripped and not re.match(r'^\|[\s\-:|]+\|$', stripped):
                # Verificar se não é uma linha com apenas hífens entre pipes
                clean = stripped.strip('|').strip()
                cells = [c.strip() for c in clean.split('|')]
                # Se todas as células são apenas hífens/espaços, ignorar
                if not all(re.match(r'^[\s\-:]+$', cell) for cell in cells):
                    processed_lines.append(stripped)

        if len(processed_lines) < 1:
            return

        # Extrair células de cada linha
        rows_data = []
        for line in processed_lines:
            # Remover | do início e fim
            clean_line = line.strip('|').strip()
            # Dividir por |
            cells = [cell.strip() for cell in clean_line.split('|')]
            rows_data.append(cells)

        if not rows_data:
            return

        # Determinar número de colunas
        num_cols = max(len(row) for row in rows_data)
        num_rows = len(rows_data)

        # Criar tabela no Word
        table = doc.add_table(rows=num_rows, cols=num_cols)
        table.style = 'Light Grid Accent 1'

        # Preencher tabela
        for row_idx, row_data in enumerate(rows_data):
            for col_idx, cell_text in enumerate(row_data):
                cell = table.rows[row_idx].cells[col_idx]
                # Adicionar texto formatado
                if cell_text:
                    self._add_formatted_text(cell.paragraphs[0], cell_text)

                # Primeira linha como cabeçalho (negrito)
                if row_idx == 0:
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            run.bold = True

    def _has_display_equation_only(self, paragraph) -> bool:
        """
        Verifica se o parágrafo contém apenas uma equação display (oMathPara)
        
        Args:
            paragraph: Parágrafo do documento Word
            
        Returns:
            True se o parágrafo contém apenas oMathPara
        """
        try:
            # Contar elementos (exceto propriedades)
            non_prop_elements = [
                child for child in paragraph._element 
                if not child.tag.endswith('Pr')
            ]
            
            # Se há apenas 1 elemento e é oMathPara, retornar True
            if len(non_prop_elements) == 1:
                if non_prop_elements[0].tag.endswith('oMathPara'):
                    return True
            
            return False
            
        except Exception:
            return False
    
    def _extract_display_equation_text(self, paragraph) -> str:
        """
        Extrai texto de equação display de um parágrafo
        
        Args:
            paragraph: Parágrafo do documento Word
            
        Returns:
            Texto da equação (LaTeX simplificado)
        """
        try:
            for child in paragraph._element:
                if child.tag.endswith('oMathPara'):
                    return self._omml_element_to_text(child)
            return '[equation]'
        except Exception:
            return '[equation]'

    def _extract_equation_from_paragraph(self, paragraph) -> tuple:
        """
        Extrai equações OMML de um parágrafo Word e converte para LaTeX
        
        Args:
            paragraph: Parágrafo do documento Word
            
        Returns:
            Tupla (has_equation, latex_text, is_display)
            - has_equation: True se o parágrafo contém equação
            - latex_text: Texto LaTeX extraído (ou placeholder)
            - is_display: True se é equação centralizada (display mode)
        """
        try:
            # Verificar se há elementos de equação no parágrafo
            for child in paragraph._element:
                # Equação display (centralizada): m:oMathPara
                if child.tag.endswith('oMathPara'):
                    # Extrair texto da equação (simplificado)
                    equation_text = self._omml_element_to_text(child)
                    return (True, equation_text, True)
                
                # Equação inline: m:oMath
                elif child.tag.endswith('oMath'):
                    equation_text = self._omml_element_to_text(child)
                    return (True, equation_text, False)
            
            return (False, '', False)
            
        except Exception:
            return (False, '', False)
    
    def _omml_element_to_text(self, omml_element) -> str:
        """
        Converte elemento OMML para texto LaTeX simplificado
        
        Args:
            omml_element: Elemento XML OMML
            
        Returns:
            String com texto LaTeX (ou placeholder se conversão falhar)
        """
        try:
            # Para conversão completa OMML→LaTeX seria necessário parser complexo
            # Por enquanto, extrair texto básico e criar placeholder
            text_parts = []
            
            def extract_text_recursive(element):
                # Extrair texto de elementos 't' (text)
                if element.tag.endswith('}t'):
                    if element.text:
                        text_parts.append(element.text)
                # Recursão para filhos
                for child in element:
                    extract_text_recursive(child)
            
            extract_text_recursive(omml_element)
            equation_text = ''.join(text_parts).strip()
            
            # Se conseguiu extrair texto, retornar
            if equation_text:
                return equation_text
            else:
                return '[equation]'
                
        except Exception:
            return '[equation]'

    def _paragraph_to_markdown(self, paragraph) -> str:
        """
        Converte um parágrafo Word para Markdown

        Args:
            paragraph: Parágrafo do documento Word

        Returns:
            Linha markdown ou None se vazio
        """
        # Verificar se o parágrafo contém APENAS equações display
        has_display_equation = self._has_display_equation_only(paragraph)
        if has_display_equation:
            equation_text = self._extract_display_equation_text(paragraph)
            return f"$$\n{equation_text}\n$$"
        
        # Ignorar parágrafos vazios
        if not paragraph.text.strip():
            return ''

        # Processar headings
        if paragraph.style.name.startswith('Heading'):
            try:
                level = int(paragraph.style.name.split()[-1])
                return f"{'#' * level} {paragraph.text}"
            except Exception:
                return f"# {paragraph.text}"

        # Processar listas
        elif 'List Bullet' in paragraph.style.name:
            return f"* {paragraph.text}"

        elif 'List Number' in paragraph.style.name:
            return f"1. {paragraph.text}"

        # Processar citações/código
        elif 'Quote' in paragraph.style.name:
            # Verificar se é código (fonte monoespaçada) ou citação
            is_code = False
            for run in paragraph.runs:
                try:
                    if run.font.name and run.font.name.lower() in ('consolas', 'courier new', 'monaco'):
                        is_code = True
                        break
                except Exception:
                    pass
            
            if is_code:
                # Retornar como bloco de código
                return f"```\n{paragraph.text}\n```"
            else:
                # Retornar como citação
                return f"> {paragraph.text}"

        # Processar parágrafos normais com formatação
        else:
            formatted_text = self._extract_formatted_text_with_links(paragraph)
            return formatted_text

    def _table_to_markdown(self, table) -> list:
        """
        Converte uma tabela Word para formato Markdown

        Args:
            table: Tabela do documento Word

        Returns:
            Lista de linhas markdown representando a tabela
        """
        md_table = []

        for row_idx, row in enumerate(table.rows):
            row_cells = []
            for cell in row.cells:
                # Extrair texto da célula (pode ter múltiplos parágrafos)
                cell_text = ' '.join(
                    p.text.strip() for p in cell.paragraphs
                ).strip()
                row_cells.append(cell_text)

            # Montar linha da tabela
            md_table.append('| ' + ' | '.join(row_cells) + ' |')

            # Adicionar linha separadora após o cabeçalho
            if row_idx == 0:
                separator = '|' + '|'.join(
                    ['---' for _ in row_cells]
                ) + '|'
                md_table.append(separator)

        return md_table

    def _clean_markdown_formatting(self, text: str) -> str:
        """
        Remove marcações markdown básicas para texto simples

        Args:
            text: Texto com markdown

        Returns:
            Texto limpo
        """
        # Remover negrito e itálico simples para limpeza básica
        text = re.sub(r'\*\*(.+?)\*\*', r'\1', text)  # **negrito**
        text = re.sub(r'\*(.+?)\*', r'\1', text)      # *itálico*
        text = re.sub(r'__(.+?)__', r'\1', text)      # __negrito__
        text = re.sub(r'_(.+?)_', r'\1', text)        # _itálico_

        return text

    def _mathml_to_omml(self, mathml_str: str) -> str:
        """
        Converte MathML para OMML (Office Math Markup Language)
        
        Args:
            mathml_str: String MathML
            
        Returns:
            String OMML (formato XML do Word)
        """
        # XSLT para converter MathML em OMML
        # Este é o XSLT oficial da Microsoft para converter MathML -> OMML
        xslt_str = '''<?xml version="1.0"?>
<xsl:stylesheet version="1.0" 
    xmlns:xsl="http://www.w3.org/1999/XSL/Transform"
    xmlns:mml="http://www.w3.org/1998/Math/MathML"
    xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
    
    <xsl:output method="xml" indent="yes"/>
    
    <xsl:template match="mml:math">
        <m:oMath>
            <xsl:apply-templates/>
        </m:oMath>
    </xsl:template>
    
    <xsl:template match="mml:mi | mml:mn | mml:mo | mml:mtext">
        <m:r>
            <m:t><xsl:value-of select="."/></m:t>
        </m:r>
    </xsl:template>
    
    <xsl:template match="mml:msup">
        <m:sSup>
            <m:e><xsl:apply-templates select="*[1]"/></m:e>
            <m:sup><xsl:apply-templates select="*[2]"/></m:sup>
        </m:sSup>
    </xsl:template>
    
    <xsl:template match="mml:msub">
        <m:sSub>
            <m:e><xsl:apply-templates select="*[1]"/></m:e>
            <m:sub><xsl:apply-templates select="*[2]"/></m:sub>
        </m:sSub>
    </xsl:template>
    
    <xsl:template match="mml:mfrac">
        <m:f>
            <m:num><xsl:apply-templates select="*[1]"/></m:num>
            <m:den><xsl:apply-templates select="*[2]"/></m:den>
        </m:f>
    </xsl:template>
    
    <xsl:template match="mml:msqrt">
        <m:rad>
            <m:deg/>
            <m:e><xsl:apply-templates/></m:e>
        </m:rad>
    </xsl:template>
    
    <xsl:template match="mml:mrow">
        <xsl:apply-templates/>
    </xsl:template>
    
    <xsl:template match="text()">
        <xsl:value-of select="."/>
    </xsl:template>
</xsl:stylesheet>'''
        
        try:
            # Parse MathML
            mathml_tree = etree.fromstring(mathml_str.encode('utf-8'))
            
            # Parse XSLT
            xslt_tree = etree.fromstring(xslt_str.encode('utf-8'))
            transform = etree.XSLT(xslt_tree)
            
            # Aplicar transformação
            omml_tree = transform(mathml_tree)
            
            # Retornar como string
            return etree.tostring(omml_tree, encoding='unicode')
        except Exception as e:
            # Fallback: retornar MathML original
            return mathml_str
    
    def _insert_equation(self, paragraph, latex_code: str, is_display: bool = False):
        """
        Insere uma equação matemática no parágrafo
        
        Args:
            paragraph: Parágrafo do documento
            latex_code: Código LaTeX da equação
            is_display: True para equação em bloco ($$), False para inline ($)
        """
        try:
            # Converter LaTeX para MathML
            mathml = latex2mathml(latex_code)
            
            # Converter MathML para OMML
            omml = self._mathml_to_omml(mathml)
            
            # Parse OMML
            omml_tree = etree.fromstring(omml.encode('utf-8'))
            
            # Criar estrutura oMathPara (para display) ou adicionar oMath (para inline)
            if is_display:
                # Equação em bloco (centralizada)
                omath_para = OxmlElement('m:oMathPara')
                
                # Propriedades de alinhamento
                omath_para_pr = OxmlElement('m:oMathParaPr')
                jc = OxmlElement('m:jc')
                jc.set(qn('m:val'), 'center')
                omath_para_pr.append(jc)
                omath_para.append(omath_para_pr)
                
                # Adicionar oMath completo
                omath_para.append(omml_tree)
                
                paragraph._element.append(omath_para)
            else:
                # Equação inline - adicionar oMath diretamente
                paragraph._element.append(omml_tree)
                    
        except Exception as e:
            # Fallback: adicionar como texto
            run = paragraph.add_run(f"${latex_code}$" if not is_display else f"$${latex_code}$$")
            run.italic = True

    def _add_formatted_text_with_math(self, paragraph, text: str):
        """
        Adiciona texto ao parágrafo processando fórmulas LaTeX inline, links e formatações
        
        Args:
            paragraph: Parágrafo do documento
            text: Texto com marcações markdown (pode conter $...$, links, etc.)
        """
        # Primeiro, processar fórmulas inline $...$
        # Padrão para encontrar $..$ (mas não $$)
        math_pattern = re.compile(r'(?<!\$)\$(?!\$)(.+?)\$(?!\$)')
        
        last_end = 0
        for match in math_pattern.finditer(text):
            # Texto antes da fórmula
            if match.start() > last_end:
                self._add_formatted_text_with_links(paragraph, text[last_end:match.start()])
            
            # Inserir equação inline
            latex_code = match.group(1)
            self._insert_equation(paragraph, latex_code, is_display=False)
            
            last_end = match.end()
        
        # Texto restante (sem fórmulas)
        if last_end < len(text):
            self._add_formatted_text_with_links(paragraph, text[last_end:])

    def _add_formatted_text_with_links(self, paragraph, text: str):
        """
        Adiciona texto ao parágrafo processando links e formatações

        Args:
            paragraph: Parágrafo do documento
            text: Texto com marcações markdown (pode conter links)
        """
        # Padrão para encontrar links [texto](url) ou <url>
        link_pattern = re.compile(
            r'\[([^\]]+)\]\(([^)]+?)(?:\s+"([^"]+)")?\)|<(https?://[^>]+)>|<([^@>]+@[^>]+)>'
        )
        
        last_end = 0
        for match in link_pattern.finditer(text):
            # Texto antes do link
            if match.start() > last_end:
                self._add_formatted_text(paragraph, text[last_end:match.start()])
            
            # Determinar tipo de link
            if match.group(1):  # [texto](url)
                link_text = match.group(1)
                link_url = match.group(2)
                link_title = match.group(3)  # pode ser None
            elif match.group(4):  # <https://url>
                link_text = match.group(4)
                link_url = match.group(4)
                link_title = None
            elif match.group(5):  # <email@domain.com>
                link_text = match.group(5)
                link_url = f"mailto:{match.group(5)}"
                link_title = None
            else:
                continue
            
            # Adicionar hyperlink ao parágrafo
            self._add_hyperlink(paragraph, link_url, link_text, link_title)
            
            last_end = match.end()
        
        # Texto restante
        if last_end < len(text):
            self._add_formatted_text(paragraph, text[last_end:])
    
    def _add_hyperlink(self, paragraph, url, text, title=None):
        """
        Adiciona um hyperlink ao parágrafo

        Args:
            paragraph: Parágrafo do documento
            url: URL do link
            text: Texto exibido
            title: Título opcional (tooltip)
        """
        # Criar elemento de hyperlink
        part = paragraph.part
        r_id = part.relate_to(
            url,
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
            is_external=True
        )
        
        # Criar elemento XML do hyperlink
        hyperlink = OxmlElement('w:hyperlink')
        hyperlink.set(qn('r:id'), r_id)
        
        if title:
            hyperlink.set(qn('w:tooltip'), title)
        
        # Criar novo run para o texto do link
        new_run = OxmlElement('w:r')
        rPr = OxmlElement('w:rPr')
        
        # Estilo de link (azul, sublinhado)
        rStyle = OxmlElement('w:rStyle')
        rStyle.set(qn('w:val'), 'Hyperlink')
        rPr.append(rStyle)
        new_run.append(rPr)
        
        # Adicionar elemento de texto
        new_text = OxmlElement('w:t')
        new_text.text = text
        new_run.append(new_text)
        
        hyperlink.append(new_run)
        
        paragraph._p.append(hyperlink)

    def _add_formatted_text(self, paragraph, text: str):
        """
        Adiciona texto formatado ao parágrafo preservando negrito e itálico

        Args:
            paragraph: Parágrafo do documento
            text: Texto com marcações markdown
        """
        # Padrão para encontrar várias marcações: código, tachado, realce,
        # negrito/itálico, sub/sobrescrito, underline e tecla (<kbd>)
        pattern = re.compile(
            r'(`.+?`|~~.+?~~|==.+?==|\*\*\*.+?\*\*\*|\*\*.+?\*\*|__.+?__|_.+?_|\*.+?\*|'
            r'\^.+?\^|~.+?~|<u>.+?</u>|<kbd>.+?</kbd>)'
        )

        last_end = 0
        for match in pattern.finditer(text):
            # Texto antes da formatação
            if match.start() > last_end:
                paragraph.add_run(text[last_end:match.start()])

            token = match.group(0)

            # Código inline `code`
            if token.startswith('`') and token.endswith('`'):
                content = token.strip('`')
                run = paragraph.add_run(content)
                try:
                    run.font.name = 'Consolas'
                except Exception:
                    pass

            # Tachado ~~text~~
            elif token.startswith('~~') and token.endswith('~~'):
                content = token[2:-2]
                run = paragraph.add_run(content)
                try:
                    run.font.strike = True
                except Exception:
                    run.strike = True

            # Realce ==text==
            elif token.startswith('==') and token.endswith('=='):
                content = token[2:-2]
                run = paragraph.add_run(content)
                try:
                    run.font.highlight_color = WD_COLOR_INDEX.YELLOW
                except Exception:
                    # fallback: nada
                    pass

            # Negrito + Itálico ***text***
            elif token.startswith('***') and token.endswith('***'):
                content = token[3:-3]
                run = paragraph.add_run(content)
                run.bold = True
                run.italic = True

            # Negrito **text** or __text__
            elif (token.startswith('**') and token.endswith('**')) or (token.startswith('__') and token.endswith('__')):
                content = token[2:-2]
                run = paragraph.add_run(content)
                run.bold = True

            # Itálico *text* or _text_
            elif (token.startswith('*') and token.endswith('*')) or (token.startswith('_') and token.endswith('_')):
                content = token[1:-1]
                run = paragraph.add_run(content)
                run.italic = True

            # Sobrescrito ^text^
            elif token.startswith('^') and token.endswith('^'):
                content = token[1:-1]
                run = paragraph.add_run(content)
                try:
                    run.font.superscript = True
                except Exception:
                    pass

            # Subscrito ~text~
            elif token.startswith('~') and token.endswith('~'):
                content = token[1:-1]
                run = paragraph.add_run(content)
                try:
                    run.font.subscript = True
                except Exception:
                    pass

            # Underline via <u>text</u>
            elif token.startswith('<u>') and token.endswith('</u>'):
                content = token[3:-4]
                run = paragraph.add_run(content)
                try:
                    run.font.underline = True
                except Exception:
                    run.underline = True

            # Tecla <kbd>..</kbd> - manter como texto ou estilo de código
            elif token.startswith('<kbd>') and token.endswith('</kbd>'):
                content = token[5:-6]
                run = paragraph.add_run(content)
                try:
                    run.font.name = 'Consolas'
                except Exception:
                    pass

            else:
                # Fallback: insere token "cru"
                paragraph.add_run(token)

            last_end = match.end()

        # Texto restante
        if last_end < len(text):
            paragraph.add_run(text[last_end:])

    def _extract_formatted_text_with_links(self, paragraph) -> str:
        """
        Extrai texto do parágrafo preservando formatação e hyperlinks

        Args:
            paragraph: Parágrafo do documento Word

        Returns:
            Texto formatado em markdown com links
        """
        result = []
        processed_runs = set()  # Para evitar processar runs duplicados
        
        # Processar cada elemento do parágrafo (runs e hyperlinks)
        for child in paragraph._element:
            # Verificar se é equação inline (m:oMath)
            if child.tag.endswith('oMath'):
                equation_text = self._omml_element_to_text(child)
                result.append(f"${equation_text}$")
                continue
            
            # Verificar se é hyperlink
            if child.tag.endswith('hyperlink'):
                try:
                    # Extrair ID do relacionamento
                    r_id = child.get(qn('r:id'))
                    if r_id:
                        # Obter URL do relacionamento
                        url = paragraph.part.rels[r_id].target_ref
                        
                        # Extrair texto do link dos elementos w:t dentro do hyperlink
                        link_text = ''
                        for elem in child.iter():
                            if elem.tag.endswith('t') and elem.text:
                                link_text += elem.text
                        
                        # Marcar runs dentro do hyperlink como processados
                        for run_elem in child.iter():
                            if run_elem.tag.endswith('r'):
                                processed_runs.add(id(run_elem))
                        
                        # Formatar como markdown
                        if link_text:
                            result.append(f"[{link_text}]({url})")
                    else:
                        # Fallback: apenas texto
                        link_text = ''
                        for elem in child.iter():
                            if elem.tag.endswith('t') and elem.text:
                                link_text += elem.text
                        if link_text:
                            result.append(link_text)
                except Exception as e:
                    # Em caso de erro, apenas adicionar o texto
                    link_text = ''
                    for elem in child.iter():
                        if elem.tag.endswith('t') and elem.text:
                            link_text += elem.text
                    if link_text:
                        result.append(link_text)
            
            # Run normal (não é link)
            elif child.tag.endswith('r'):
                # Verificar se já foi processado (parte de um hyperlink)
                if id(child) in processed_runs:
                    continue
                
                # Processar run normalmente
                for run in paragraph.runs:
                    if run._element == child:
                        text = run.text
                        
                        if not text:  # Ignorar runs vazios
                            continue
                        
                        # Aplicar formatações
                        try:
                            font_name = run.font.name
                        except Exception:
                            font_name = None
                        
                        try:
                            is_strike = bool(run.font.strike)
                        except Exception:
                            is_strike = False
                        
                        try:
                            is_underline = bool(run.font.underline)
                        except Exception:
                            is_underline = False
                        
                        try:
                            is_highlight = run.font.highlight_color is not None
                        except Exception:
                            is_highlight = False
                        
                        try:
                            is_sup = bool(run.font.superscript)
                        except Exception:
                            is_sup = False
                        
                        try:
                            is_sub = bool(run.font.subscript)
                        except Exception:
                            is_sub = False
                        
                        # Aplicar formatação
                        if is_strike:
                            text = f"~~{text}~~"
                        if is_highlight:
                            text = f"=={text}=="
                        if is_underline:
                            text = f"<u>{text}</u>"
                        if is_sup:
                            text = f"^{text}^"
                        if is_sub:
                            text = f"~{text}~"
                        
                        # Código inline
                        if font_name and font_name.lower() in (
                            'consolas', 'courier new', 'monaco'
                        ):
                            text = f"`{text}`"
                        
                        # Negrito/itálico
                        try:
                            if run.bold and run.italic:
                                text = f"***{text}***"
                            elif run.bold:
                                text = f"**{text}**"
                            elif run.italic:
                                text = f"*{text}*"
                        except Exception:
                            pass
                        
                        result.append(text)
                        break
        
        return ''.join(result)

    def _extract_formatted_text(self, paragraph) -> str:
        """
        Extrai texto do parágrafo preservando formatação em markdown

        Args:
            paragraph: Parágrafo do documento Word

        Returns:
            Texto formatado em markdown
        """
        result = []

        for run in paragraph.runs:
            text = run.text

            # Detectar código pelo nome da fonte (heurística)
            try:
                font_name = run.font.name
            except Exception:
                font_name = None

            # Priorizar combinações
            try:
                is_strike = bool(run.font.strike)
            except Exception:
                is_strike = getattr(run, 'strike', False)

            try:
                is_underline = bool(run.font.underline)
            except Exception:
                is_underline = getattr(run, 'underline', False)

            # Highlight
            try:
                is_highlight = run.font.highlight_color is not None
            except Exception:
                is_highlight = False

            try:
                is_sup = bool(run.font.superscript)
            except Exception:
                is_sup = False

            try:
                is_sub = bool(run.font.subscript)
            except Exception:
                is_sub = False

            # Aplicar formatação de saída Markdown
            if is_strike:
                text = f"~~{text}~~"
            if is_highlight:
                text = f"=={text}=="
            if is_underline:
                text = f"<u>{text}</u>"
            if is_sup:
                text = f"^{text}^"
            if is_sub:
                text = f"~{text}~"

            # Código inline heurística (fonte monoespaçada)
            if font_name and font_name.lower() in ('consolas', 'courier new', 'monaco'):
                text = f"`{text}`"

            # Negrito/itálico
            try:
                if run.bold and run.italic:
                    text = f"***{text}***"
                elif run.bold:
                    text = f"**{text}**"
                elif run.italic:
                    text = f"*{text}*"
            except Exception:
                pass

            result.append(text)

        return ''.join(result)


def convert_multiple_files(
    file_paths: list[str],
    conversion_type: str,
    output_paths: list[str] = None
) -> list[tuple[bool, str]]:
    """
    Converte múltiplos arquivos

    Args:
        file_paths: Lista de caminhos de arquivos
        conversion_type: 'md_to_docx' ou 'docx_to_md'
        output_paths: Lista de caminhos de saída (opcional)

    Returns:
        Lista de tuplas (sucesso, mensagem) para cada arquivo
    """
    converter = FileConverter()
    results = []

    for idx, file_path in enumerate(file_paths):
        output = None if output_paths is None else output_paths[idx]

        if conversion_type == 'md_to_docx':
            result = converter.md_to_docx(file_path, output)
        elif conversion_type == 'docx_to_md':
            result = converter.docx_to_md(file_path, output)
        else:
            result = (False, f"Tipo de conversão inválido: {conversion_type}")

        results.append(result)

    return results
