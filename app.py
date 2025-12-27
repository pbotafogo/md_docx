"""
MD ⇄ DOCX Converter - Interface Gráfica
Aplicação desktop para conversão de arquivos Markdown e Word
"""

import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

from converter import convert_multiple_files


class ConverterApp:
    """Classe principal da aplicação"""

    def __init__(self, root):
        """
        Inicializa a interface gráfica

        Args:
            root: Janela principal do Tkinter
        """
        self.root = root
        self.root.title("MD ⇄ DOCX Converter")
        self.root.geometry("700x500")
        self.root.resizable(True, True)

        # Configurar estilo
        self.setup_styles()

        # Criar interface
        self.create_widgets()

        # Centralizar janela na tela
        self.center_window()

    def setup_styles(self):
        """Configura estilos da interface"""
        style = ttk.Style()
        style.theme_use('clam')

        # Estilo para botões principais
        style.configure(
            'Primary.TButton',
            font=('Segoe UI', 11, 'bold'),
            padding=10
        )

        # Estilo para frame de título
        style.configure(
            'Title.TFrame',
            background='#2c3e50'
        )

        # Estilo para label de título
        style.configure(
            'Title.TLabel',
            background='#2c3e50',
            foreground='white',
            font=('Segoe UI', 18, 'bold')
        )

    def create_widgets(self):
        """Cria todos os widgets da interface"""

        # Frame de título
        title_frame = ttk.Frame(self.root, style='Title.TFrame', padding=20)
        title_frame.pack(fill='x')

        title_label = ttk.Label(
            title_frame,
            text="MD ⇄ DOCX Converter",
            style='Title.TLabel'
        )
        title_label.pack()

        # Frame principal
        main_frame = ttk.Frame(self.root, padding=20)
        main_frame.pack(fill='both', expand=True)

        # Label de instruções
        instructions = ttk.Label(
            main_frame,
            text="Selecione a operação desejada:",
            font=('Segoe UI', 11)
        )
        instructions.pack(pady=(0, 15))

        # Frame de botões
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(pady=10)

        # Botão MD → DOCX
        self.btn_md_to_docx = ttk.Button(
            button_frame,
            text="📄 Converter MD → DOCX",
            style='Primary.TButton',
            command=self.convert_md_to_docx,
            width=25
        )
        self.btn_md_to_docx.grid(row=0, column=0, padx=10, pady=5)

        # Botão DOCX → MD
        self.btn_docx_to_md = ttk.Button(
            button_frame,
            text="📝 Converter DOCX → MD",
            style='Primary.TButton',
            command=self.convert_docx_to_md,
            width=25
        )
        self.btn_docx_to_md.grid(row=1, column=0, padx=10, pady=5)

        # Separador
        separator = ttk.Separator(main_frame, orient='horizontal')
        separator.pack(fill='x', pady=20)

        # Label para área de status
        status_label = ttk.Label(
            main_frame,
            text="Status das Conversões:",
            font=('Segoe UI', 10, 'bold')
        )
        status_label.pack(anchor='w', pady=(0, 5))

        # Área de texto para status (com scroll)
        self.status_text = scrolledtext.ScrolledText(
            main_frame,
            height=12,
            width=70,
            font=('Consolas', 9),
            bg='#f8f9fa',
            fg='#212529',
            relief='solid',
            borderwidth=1
        )
        self.status_text.pack(fill='both', expand=True, pady=(0, 10))

        # Botão limpar status
        self.btn_clear = ttk.Button(
            main_frame,
            text="Limpar Status",
            command=self.clear_status
        )
        self.btn_clear.pack(pady=5)

        # Mensagem inicial
        self.add_status("✨ Pronto para converter arquivos!\n")
        self.add_status(
            "📌 Dica: Você pode selecionar múltiplos arquivos de uma vez.\n")

    def center_window(self):
        """Centraliza a janela na tela"""
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')

    def add_status(self, message: str):
        """
        Adiciona mensagem à área de status

        Args:
            message: Mensagem a ser exibida
        """
        self.status_text.insert(tk.END, message + '\n')
        self.status_text.see(tk.END)
        self.root.update_idletasks()

    def clear_status(self):
        """Limpa a área de status"""
        self.status_text.delete(1.0, tk.END)
        self.add_status("✨ Status limpo! Pronto para novas conversões.\n")

    def select_files(self, file_types: tuple) -> list:
        """
        Abre diálogo para seleção de arquivos

        Args:
            file_types: Tipos de arquivo aceitos

        Returns:
            Lista de caminhos dos arquivos selecionados
        """
        files = filedialog.askopenfilenames(
            title="Selecione os arquivos",
            filetypes=file_types
        )
        return list(files)

    def select_output_location(self, default_name: str, file_extension: str) -> str:
        """
        Abre diálogo para escolher local e nome de salvamento

        Args:
            default_name: Nome padrão sugerido
            file_extension: Extensão do arquivo (.docx ou .md)

        Returns:
            Caminho completo escolhido ou None se cancelado
        """
        file_types = []
        if file_extension == '.docx':
            file_types = [("Word files", "*.docx"), ("All files", "*.*")]
        elif file_extension == '.md':
            file_types = [
                ("Markdown files", "*.md"),
                ("Markdown files", "*.markdown"),
                ("All files", "*.*")
            ]

        output_path = filedialog.asksaveasfilename(
            title="Salvar arquivo como",
            defaultextension=file_extension,
            initialfile=default_name,
            filetypes=file_types
        )
        return output_path if output_path else None

    def disable_buttons(self):
        """Desabilita botões durante a conversão"""
        self.btn_md_to_docx.config(state='disabled')
        self.btn_docx_to_md.config(state='disabled')

    def enable_buttons(self):
        """Habilita botões após a conversão"""
        self.btn_md_to_docx.config(state='normal')
        self.btn_docx_to_md.config(state='normal')

    def convert_md_to_docx(self):
        """Inicia conversão de MD para DOCX"""
        # Selecionar arquivos
        files = self.select_files([
            ("Markdown files", "*.md"),
            ("Markdown files", "*.markdown"),
            ("All files", "*.*")
        ])

        if not files:
            return

        # Perguntar sobre o destino
        use_custom_location = messagebox.askyesno(
            "Local de Salvamento",
            f"Deseja escolher o local e nome para cada arquivo?\n\n"
            f"• SIM: Você escolherá o destino de cada arquivo\n"
            f"• NÃO: Salvará na mesma pasta com extensão .docx",
            icon='question'
        )

        # Coletar destinos se necessário
        output_paths = None
        if use_custom_location:
            output_paths = []
            from pathlib import Path

            for file_path in files:
                file_name = Path(file_path).stem
                output = self.select_output_location(
                    f"{file_name}.docx",
                    '.docx'
                )

                if output is None:
                    # Usuário cancelou
                    messagebox.showinfo(
                        "Conversão Cancelada",
                        "Conversão cancelada pelo usuário."
                    )
                    return

                output_paths.append(output)

        # Adicionar separador visual
        self.add_status("\n" + "="*70)
        self.add_status(
            f"🚀 Iniciando conversão MD → DOCX de {len(files)} arquivo(s)...")
        self.add_status("="*70)

        # Executar conversão em thread separada
        thread = threading.Thread(
            target=self.perform_conversion,
            args=(files, 'md_to_docx', output_paths)
        )
        thread.daemon = True
        thread.start()

    def convert_docx_to_md(self):
        """Inicia conversão de DOCX para MD"""
        # Selecionar arquivos
        files = self.select_files([
            ("Word files", "*.docx"),
            ("All files", "*.*")
        ])

        if not files:
            return

        # Perguntar sobre o destino
        use_custom_location = messagebox.askyesno(
            "Local de Salvamento",
            "Deseja escolher o local e nome para cada arquivo?\n\n"
            "• SIM: Você escolherá o destino de cada arquivo\n"
            "• NÃO: Salvará na mesma pasta com extensão .md",
            icon='question'
        )

        # Coletar destinos se necessário
        output_paths = None
        if use_custom_location:
            output_paths = []
            from pathlib import Path

            for file_path in files:
                file_name = Path(file_path).stem
                output = self.select_output_location(
                    f"{file_name}.md",
                    '.md'
                )

                if output is None:
                    # Usuário cancelou
                    messagebox.showinfo(
                        "Conversão Cancelada",
                        "Conversão cancelada pelo usuário."
                    )
                    return

                output_paths.append(output)

        # Adicionar separador visual
        self.add_status("\n" + "="*70)
        self.add_status(
            f"🚀 Iniciando conversão DOCX → MD de {len(files)} arquivo(s)...")
        self.add_status("="*70)

        # Executar conversão em thread separada
        thread = threading.Thread(
            target=self.perform_conversion,
            args=(files, 'docx_to_md', output_paths)
        )
        thread.daemon = True
        thread.start()

    def perform_conversion(
        self,
        files: list,
        conversion_type: str,
        output_paths: list = None
    ):
        """
        Executa a conversão dos arquivos

        Args:
            files: Lista de arquivos a converter
            conversion_type: Tipo de conversão ('md_to_docx' ou 'docx_to_md')
            output_paths: Lista de caminhos de destino (opcional)
        """
        self.disable_buttons()

        try:
            # Realizar conversões
            results = convert_multiple_files(
                files,
                conversion_type,
                output_paths
            )

            # Processar resultados
            success_count = 0
            error_count = 0

            for success, message in results:
                self.add_status(message)
                if success:
                    success_count += 1
                else:
                    error_count += 1

            # Resumo
            self.add_status("\n" + "-"*70)
            self.add_status(f"✅ Conversões concluídas: {success_count}")
            if error_count > 0:
                self.add_status(f"❌ Conversões com erro: {error_count}")
            self.add_status("-"*70 + "\n")

            # Exibir mensagem de conclusão
            if error_count == 0:
                messagebox.showinfo(
                    "Conversão Concluída",
                    f"✅ {success_count} arquivo(s) convertido(s) com sucesso!"
                )
            else:
                messagebox.showwarning(
                    "Conversão Concluída com Avisos",
                    f"✅ {success_count} arquivo(s) convertido(s)\n"
                    f"❌ {error_count} arquivo(s) com erro\n\n"
                    f"Verifique o status para mais detalhes."
                )

        except Exception as e:
            self.add_status(f"\n❌ Erro crítico: {str(e)}\n")
            messagebox.showerror(
                "Erro",
                f"Ocorreu um erro durante a conversão:\n{str(e)}"
            )

        finally:
            self.enable_buttons()


def main():
    """Função principal - inicia a aplicação"""
    root = tk.Tk()
    app = ConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
