import os
import shutil
import tkinter as tk
import unicodedata
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

try:
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ModuleNotFoundError:
    root_erro = tk.Tk()
    root_erro.withdraw()
    messagebox.showerror(
        "Dependência ausente",
        "A biblioteca 'openpyxl' não está instalada no interpretador selecionado.\n\n"
        "No terminal do projeto, execute:\n"
        "pip install -r requirements.txt\n\n"
        "Se estiver usando o PyCharm, confirme também se o interpretador ativo é o da pasta .venv.",
    )
    raise SystemExit(1)


COLUNAS_MANTER = [
    "codigo",
    "class.",
    "cnpj/cpf",
    "razao social",
    "grupo",
    "class2",
    "divisao",
    "tributacao",
    "tags",
]

STATUS_DESLIGAMENTO = {
    "desligada",
    "desligadas",
    "desligado",
    "desligados",
}

ARQUIVOS_LOGO = (
    "logo_empresa.png",
    "logo_empresa.jpg",
    "logo_empresa.jpeg",
    "logo.png",
)


class FormatadorExcelApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Formatador de Base - Franco Contabilidade")
        self.root.geometry("1080x680")
        self.root.minsize(920, 620)
        self.root.configure(bg="#EEF3F8")

        self.arquivo = None
        self.logo = None

        self.configurar_estilos()
        self.montar_interface()

    def configurar_estilos(self):
        style = ttk.Style()
        style.theme_use("clam")

        style.configure(
            "Card.TFrame",
            background="#FFFFFF",
            relief="flat",
        )
        style.configure(
            "Header.TFrame",
            background="#0F172A",
        )
        style.configure(
            "Title.TLabel",
            background="#0F172A",
            foreground="#FFFFFF",
            font=("Segoe UI Semibold", 24),
        )
        style.configure(
            "Subtitle.TLabel",
            background="#0F172A",
            foreground="#C8D4E3",
            font=("Segoe UI", 11),
        )
        style.configure(
            "SectionTitle.TLabel",
            background="#FFFFFF",
            foreground="#0F172A",
            font=("Segoe UI Semibold", 18),
        )
        style.configure(
            "Body.TLabel",
            background="#FFFFFF",
            foreground="#475569",
            font=("Segoe UI", 11),
        )
        style.configure(
            "Info.TLabel",
            background="#F8FAFC",
            foreground="#0F172A",
            font=("Segoe UI Semibold", 10),
            padding=(14, 10),
        )
        style.configure(
            "Primary.TButton",
            background="#0F172A",
            foreground="#FFFFFF",
            borderwidth=0,
            focusthickness=0,
            font=("Segoe UI Semibold", 11),
            padding=(18, 12),
        )
        style.map(
            "Primary.TButton",
            background=[("active", "#1E293B")],
            foreground=[("active", "#FFFFFF")],
        )
        style.configure(
            "Accent.TButton",
            background="#0EA5E9",
            foreground="#082F49",
            borderwidth=0,
            focusthickness=0,
            font=("Segoe UI Semibold", 11),
            padding=(18, 12),
        )
        style.map(
            "Accent.TButton",
            background=[("active", "#38BDF8")],
            foreground=[("active", "#082F49")],
        )
        style.configure(
            "Status.TLabel",
            background="#FFFFFF",
            foreground="#0F172A",
            font=("Segoe UI", 10),
        )

    def montar_interface(self):
        header = ttk.Frame(self.root, style="Header.TFrame", height=150)
        header.pack(fill="x")
        header.pack_propagate(False)

        header_canvas = tk.Canvas(
            header,
            bg="#0F172A",
            highlightthickness=0,
            bd=0,
            height=150,
        )
        header_canvas.pack(fill="both", expand=True)
        header_canvas.create_oval(-80, -60, 220, 220, fill="#13213D", outline="")
        header_canvas.create_oval(800, -40, 1180, 260, fill="#111C32", outline="")

        header_content = ttk.Frame(header_canvas, style="Header.TFrame")
        header_canvas.create_window(0, 0, anchor="nw", window=header_content, width=1080, height=150)

        texto_header = ttk.Frame(header_content, style="Header.TFrame")
        texto_header.place(x=42, y=34)

        ttk.Label(
            texto_header,
            text="Formatador de Base de Dados",
            style="Title.TLabel",
        ).pack(anchor="w")
        ttk.Label(
            texto_header,
            text="Importe a planilha, limpe a base e gere a aba formatada pronta para uso.",
            style="Subtitle.TLabel",
        ).pack(anchor="w", pady=(8, 0))

        self.logo_container = tk.Frame(
            header_content,
            bg="#172554",
            padx=18,
            pady=14,
        )
        self.logo_container.place(relx=1.0, x=-42, y=28, anchor="ne")
        self.carregar_logo()

        content = tk.Frame(self.root, bg="#EEF3F8")
        content.pack(fill="both", expand=True, padx=36, pady=30)

        card = ttk.Frame(content, style="Card.TFrame", padding=28)
        card.pack(fill="both", expand=True)

        ttk.Label(
            card,
            text="Fluxo automático da base",
            style="SectionTitle.TLabel",
        ).pack(anchor="w")

        ttk.Label(
            card,
            text=(
                "O arquivo original é copiado, a primeira aba vira Base, uma segunda aba é criada como "
                "Base Formatada e nela aplicamos as exclusões de linhas e colunas."
            ),
            style="Body.TLabel",
            wraplength=920,
            justify="left",
        ).pack(anchor="w", pady=(10, 22))

        info_box = tk.Frame(card, bg="#F8FAFC", highlightbackground="#D7E2EE", highlightthickness=1)
        info_box.pack(fill="x", pady=(0, 24))

        info_textos = [
            "1. Exclui a primeira linha da aba formatada.",
            "2. Remove todos os registros com Status = desligada.",
            "3. Mantém apenas as colunas: código, Class., CNPJ/CPF, Razão Social, Grupo, Class2, Divisão, Tributação e Tags.",
            "4. Aplica filtro, congela cabeçalho e ajusta a largura das colunas.",
        ]

        for texto in info_textos:
            ttk.Label(
                info_box,
                text=texto,
                style="Info.TLabel",
            ).pack(anchor="w", fill="x")

        arquivo_box = tk.Frame(card, bg="#FFFFFF")
        arquivo_box.pack(fill="x", pady=(0, 18))

        ttk.Label(
            arquivo_box,
            text="Arquivo selecionado",
            style="Body.TLabel",
        ).pack(anchor="w")

        self.lbl_arquivo = ttk.Label(
            arquivo_box,
            text="Nenhum arquivo selecionado",
            style="Body.TLabel",
            wraplength=920,
            justify="left",
        )
        self.lbl_arquivo.pack(anchor="w", pady=(8, 0))

        botoes = tk.Frame(card, bg="#FFFFFF")
        botoes.pack(anchor="w", pady=(8, 24))

        ttk.Button(
            botoes,
            text="Selecionar Excel",
            style="Primary.TButton",
            command=self.selecionar_arquivo,
        ).grid(row=0, column=0, padx=(0, 12))

        ttk.Button(
            botoes,
            text="Formatar Base",
            style="Accent.TButton",
            command=self.processar,
        ).grid(row=0, column=1)

        status_frame = tk.Frame(card, bg="#EFF6FF", padx=16, pady=14)
        status_frame.pack(fill="x")

        ttk.Label(
            status_frame,
            text="Status do processamento",
            style="Body.TLabel",
        ).pack(anchor="w")

        self.status = ttk.Label(
            status_frame,
            text="Aguardando seleção do arquivo...",
            style="Status.TLabel",
            wraplength=920,
            justify="left",
        )
        self.status.pack(anchor="w", pady=(8, 0))

    def carregar_logo(self):
        for nome_arquivo in ARQUIVOS_LOGO:
            caminho = Path(__file__).with_name(nome_arquivo)
            if caminho.exists():
                try:
                    self.logo = tk.PhotoImage(file=str(caminho))
                    tk.Label(
                        self.logo_container,
                        image=self.logo,
                        bg="#172554",
                        bd=0,
                    ).pack()
                    return
                except tk.TclError:
                    break

        tk.Label(
            self.logo_container,
            text="FRANCO\nCONTABILIDADE",
            bg="#172554",
            fg="#FFFFFF",
            justify="right",
            font=("Segoe UI Semibold", 11),
        ).pack(anchor="e")

    def selecionar_arquivo(self):
        arquivo = filedialog.askopenfilename(
            title="Selecione o arquivo Excel",
            filetypes=[("Arquivos Excel", "*.xlsx")],
        )

        if arquivo:
            self.arquivo = arquivo
            self.lbl_arquivo.config(text=arquivo)
            self.atualizar_status("Arquivo selecionado. Clique em 'Formatar Base' para iniciar.")

    def atualizar_status(self, mensagem):
        self.status.config(text=mensagem)
        self.root.update_idletasks()

    def normalizar(self, texto):
        if texto is None:
            return ""

        texto_limpo = unicodedata.normalize("NFKD", str(texto))
        texto_sem_acento = "".join(char for char in texto_limpo if not unicodedata.combining(char))
        return " ".join(texto_sem_acento.strip().lower().split())

    def encontrar_coluna_por_nome(self, worksheet, nome_coluna):
        nome_normalizado = self.normalizar(nome_coluna)

        for col in range(1, worksheet.max_column + 1):
            valor = self.normalizar(worksheet.cell(row=1, column=col).value)
            if valor == nome_normalizado:
                return col

        return None

    def remover_linhas_desligadas(self, worksheet):
        coluna_status = self.encontrar_coluna_por_nome(worksheet, "Status")
        if coluna_status is None:
            return 0

        linhas_removidas = 0
        for linha in range(worksheet.max_row, 1, -1):
            valor_status = self.normalizar(worksheet.cell(row=linha, column=coluna_status).value)
            if valor_status in STATUS_DESLIGAMENTO:
                worksheet.delete_rows(linha)
                linhas_removidas += 1

        return linhas_removidas

    def excluir_colunas_desnecessarias(self, worksheet):
        colunas_para_excluir = []

        for col in range(1, worksheet.max_column + 1):
            nome_coluna = self.normalizar(worksheet.cell(row=1, column=col).value)
            if nome_coluna not in COLUNAS_MANTER:
                colunas_para_excluir.append(col)

        for col in reversed(colunas_para_excluir):
            worksheet.delete_cols(col)

    def aplicar_formatacao_visual(self, worksheet):
        ultima_coluna = worksheet.max_column
        ultima_linha = worksheet.max_row

        if ultima_coluna > 0 and ultima_linha > 0:
            worksheet.auto_filter.ref = f"A1:{get_column_letter(ultima_coluna)}{ultima_linha}"

        worksheet.freeze_panes = "A2"

        fill_cabecalho = PatternFill(
            fill_type="solid",
            start_color="0F172A",
            end_color="0F172A",
        )

        for cell in worksheet[1]:
            cell.font = Font(color="FFFFFF", bold=True)
            cell.fill = fill_cabecalho
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for col in range(1, worksheet.max_column + 1):
            letra = get_column_letter(col)
            maior = 12

            for cell in worksheet[letra]:
                if cell.value is not None:
                    maior = max(maior, len(str(cell.value)) + 2)

            worksheet.column_dimensions[letra].width = min(maior, 45)

        worksheet.row_dimensions[1].height = 24

    def processar(self):
        if not self.arquivo:
            messagebox.showwarning("Atenção", "Selecione um arquivo Excel primeiro.")
            return

        try:
            pasta = os.path.dirname(self.arquivo)
            nome = os.path.splitext(os.path.basename(self.arquivo))[0]
            saida = os.path.join(pasta, f"{nome}_FORMATADO.xlsx")

            self.atualizar_status("Criando cópia do arquivo original...")
            shutil.copy2(self.arquivo, saida)

            wb = load_workbook(saida)
            ws_base = wb.worksheets[0]
            ws_base.title = "Base"

            if "Base Formatada" in wb.sheetnames:
                del wb["Base Formatada"]

            ws_formatada = wb.copy_worksheet(ws_base)
            ws_formatada.title = "Base Formatada"
            wb._sheets.remove(ws_formatada)
            wb._sheets.insert(1, ws_formatada)

            self.atualizar_status("Duplicando a planilha Base para Base Formatada...")

            self.atualizar_status("Excluindo a primeira linha da Base Formatada...")
            ws_formatada.delete_rows(1)

            self.atualizar_status("Removendo registros com status desligada...")
            linhas_removidas = self.remover_linhas_desligadas(ws_formatada)

            self.atualizar_status("Mantendo somente as colunas solicitadas...")
            self.excluir_colunas_desnecessarias(ws_formatada)

            self.atualizar_status("Aplicando filtro e formatação visual...")
            self.aplicar_formatacao_visual(ws_formatada)

            wb.save(saida)

            self.atualizar_status(
                f"Concluído com sucesso. {linhas_removidas} linha(s) desligada(s) removida(s)."
            )
            messagebox.showinfo(
                "Concluído",
                "Base formatada com sucesso!\n\n"
                f"Arquivo salvo em:\n{saida}"
            )

            os.startfile(saida)

        except Exception as erro:
            self.atualizar_status("Ocorreu um erro durante o processamento.")
            messagebox.showerror("Erro", f"Ocorreu um erro:\n\n{erro}")


if __name__ == "__main__":
    root = tk.Tk()
    app = FormatadorExcelApp(root)
    root.mainloop()
