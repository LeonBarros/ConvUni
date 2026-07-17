import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
from PIL import Image as PILImage  # para conversões de imagem e imagens -> PDF
from docx import Document  # para TXT/DOC -> DOCX
import yt_dlp  # downloader do YouTube

# Importação condicional do PyMuPDF (fitz) para evitar travamentos caso não esteja instalado
try:
    import fitz  # PyMuPDF, usado na conversão PDF -> Imagens
    pymupdf_disponivel = True
except ImportError:
    pymupdf_disponivel = False


class ConversorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("ConvUni")
        self.root.geometry("680x620")
        self.root.resizable(False, False)

        self.style = ttk.Style()
        self.style.theme_use("clam")

        # Abas principais
        self.tab_control = ttk.Notebook(self.root)

        self.tab_dados = ttk.Frame(self.tab_control)
        self.tab_midia = ttk.Frame(self.tab_control)
        self.tab_youtube = ttk.Frame(self.tab_control)

        self.tab_control.add(self.tab_dados, text=" Dados (CSV/Excel/JSON) ")
        self.tab_control.add(self.tab_midia, text=" Mídia & Documentos ")
        self.tab_control.add(self.tab_youtube, text=" Baixar YouTube ")
        self.tab_control.pack(expand=1, fill="both")

        self.setup_tab_dados()
        self.setup_tab_midia()
        self.setup_tab_youtube()

    # --- Aba 1: Dados (CSV/Excel/JSON) ---

    def setup_tab_dados(self):
        frame_file = ttk.LabelFrame(self.tab_dados, text=" Arquivo de Origem ", padding=15)
        frame_file.pack(fill="x", padx=15, pady=10)

        self.lbl_path_dados = ttk.Label(frame_file, text="Nenhum arquivo selecionado", width=55, anchor="w")
        self.lbl_path_dados.pack(side="left", padx=5)

        btn_procurar = ttk.Button(frame_file, text="Procurar", command=self.selecionar_arquivo_dados)
        btn_procurar.pack(side="right", padx=5)

        frame_options = ttk.LabelFrame(self.tab_dados, text=" Formato de Saída ", padding=15)
        frame_options.pack(fill="x", padx=15, pady=10)

        ttk.Label(frame_options, text="Converter para:").pack(side="left", padx=5)

        self.combo_saida_dados = ttk.Combobox(frame_options, values=["CSV", "Excel (.xlsx)", "JSON"], state="readonly", width=15)
        self.combo_saida_dados.pack(side="left", padx=5)
        self.combo_saida_dados.set("CSV")

        self.btn_converter_dados = ttk.Button(self.tab_dados, text="CONVERTER", command=self.converter_dados, state="disabled")
        self.btn_converter_dados.pack(pady=20, ipadx=15, ipady=5)

        self.caminho_dados_origem = None

    def selecionar_arquivo_dados(self):
        tipos = [("Arquivos de Dados", "*.csv *.xlsx *.xls *.json"), ("Todos os arquivos", "*.*")]
        caminho = filedialog.askopenfilename(filetypes=tipos)
        if caminho:
            self.caminho_dados_origem = caminho
            nome_arquivo = os.path.basename(caminho)
            self.lbl_path_dados.config(text=nome_arquivo)
            self.btn_converter_dados.config(state="normal")

    def converter_dados(self):
        if not self.caminho_dados_origem:
            return

        ext = os.path.splitext(self.caminho_dados_origem)[1].lower()
        formato_alvo = self.combo_saida_dados.get()

        try:
            if ext == ".csv":
                df = pd.read_csv(self.caminho_dados_origem)
            elif ext in [".xlsx", ".xls"]:
                df = pd.read_excel(self.caminho_dados_origem)
            elif ext == ".json":
                df = pd.read_json(self.caminho_dados_origem)
            else:
                raise ValueError("Formato de origem não suportado pelo Pandas.")

            if df.empty:
                raise ValueError("O arquivo de dados está vazio ou corrompido.")

            ext_saida = ".csv" if formato_alvo == "CSV" else ".xlsx" if formato_alvo == "Excel (.xlsx)" else ".json"
            caminho_salvar = filedialog.asksaveasfilename(
                defaultextension=ext_saida,
                filetypes=[(formato_alvo, f"*{ext_saida}")]
            )
            if not caminho_salvar:
                return

            if formato_alvo == "CSV":
                df.to_csv(caminho_salvar, index=False, encoding="utf-8-sig")
            elif formato_alvo == "Excel (.xlsx)":
                df.to_excel(caminho_salvar, index=False)
            elif formato_alvo == "JSON":
                df.to_json(caminho_salvar, orient="records", indent=4, force_ascii=False)

            messagebox.showinfo("Sucesso", "Conversão de dados realizada com sucesso!")

        except Exception as e:
            messagebox.showerror("Erro de Conversão", f"Ocorreu um erro ao processar o arquivo:\n{str(e)}")

    # --- Aba 2: Mídia & Documentos ---

    def setup_tab_midia(self):
        frame_file = ttk.LabelFrame(self.tab_midia, text=" Arquivos de Origem ", padding=15)
        frame_file.pack(fill="x", padx=15, pady=10)

        self.lbl_path_midia = ttk.Label(frame_file, text="Nenhum arquivo selecionado", width=45, anchor="w")
        self.lbl_path_midia.pack(side="left", padx=5)

        btn_procurar = ttk.Button(frame_file, text="Selecionar", command=self.selecionar_arquivos_midia)
        btn_procurar.pack(side="right", padx=5)

        frame_options = ttk.LabelFrame(self.tab_midia, text=" Escolha a Direção da Conversão ", padding=15)
        frame_options.pack(fill="x", padx=15, pady=10)

        self.var_operacao_midia = tk.StringVar(value="PDF_TO_IMG")

        self.rad_pdf_to_img = ttk.Radiobutton(
            frame_options,
            text="PDF para Imagem (Escolha o formato abaixo:)",
            variable=self.var_operacao_midia,
            value="PDF_TO_IMG",
            command=self.atualizar_interface_midia
        )
        self.rad_pdf_to_img.pack(anchor="w", padx=10, pady=2)

        self.frame_img_fmt = ttk.Frame(frame_options)
        self.frame_img_fmt.pack(anchor="w", padx=35, pady=2)
        ttk.Label(self.frame_img_fmt, text="Formato de Saída:").pack(side="left", padx=2)
        self.combo_img_fmt = ttk.Combobox(self.frame_img_fmt, values=["JPG", "JPEG", "PNG", "WebP"], state="readonly", width=8)
        self.combo_img_fmt.pack(side="left", padx=5)
        self.combo_img_fmt.set("JPG")

        self.rad_img_to_pdf = ttk.Radiobutton(
            frame_options,
            text="Imagens (JPG, PNG, WebP) para um único PDF (Vice-Versa)",
            variable=self.var_operacao_midia,
            value="IMG_TO_PDF",
            command=self.atualizar_interface_midia
        )
        self.rad_img_to_pdf.pack(anchor="w", padx=10, pady=8)

        self.rad_mp4 = ttk.Radiobutton(
            frame_options,
            text="Vídeo MP4 para Áudio (.mp3)",
            variable=self.var_operacao_midia,
            value="MP4_TO_MP3",
            command=self.atualizar_interface_midia
        )
        self.rad_mp4.pack(anchor="w", padx=10, pady=2)

        self.rad_word = ttk.Radiobutton(
            frame_options,
            text="Documento (.txt / .doc) para Word (.docx)",
            variable=self.var_operacao_midia,
            value="WORD_TO_DOCX",
            command=self.atualizar_interface_midia
        )
        self.rad_word.pack(anchor="w", padx=10, pady=2)

        self.btn_converter_midia = ttk.Button(self.tab_midia, text="CONVERTER", command=self.converter_midia, state="disabled")
        self.btn_converter_midia.pack(pady=20, ipadx=15, ipady=5)

        self.caminhos_midia_origem = []

    def atualizar_interface_midia(self):
        if self.var_operacao_midia.get() == "PDF_TO_IMG":
            self.combo_img_fmt.config(state="readonly")
        else:
            self.combo_img_fmt.config(state="disabled")

    def selecionar_arquivos_midia(self):
        operacao = self.var_operacao_midia.get()

        if operacao == "PDF_TO_IMG":
            tipos = [("Documentos PDF", "*.pdf")]
            multiplo = False
        elif operacao == "IMG_TO_PDF":
            tipos = [("Imagens Suportadas", "*.jpg *.jpeg *.png *.webp")]
            multiplo = True
        elif operacao == "MP4_TO_MP3":
            tipos = [("Vídeo MP4", "*.mp4")]
            multiplo = False
        else:
            tipos = [("Arquivos de Texto", "*.txt *.doc")]
            multiplo = False

        caminhos = filedialog.askopenfilenames(filetypes=tipos) if multiplo else filedialog.askopenfilename(filetypes=tipos)

        if caminhos:
            if isinstance(caminhos, str):
                self.caminhos_midia_origem = [caminhos]
                self.lbl_path_midia.config(text=os.path.basename(caminhos))
            else:
                self.caminhos_midia_origem = list(caminhos)
                self.lbl_path_midia.config(text=f"{len(caminhos)} imagem(ns) selecionada(s)")

            self.btn_converter_midia.config(state="normal")

    def converter_midia(self):
        if not self.caminhos_midia_origem:
            messagebox.showwarning("Aviso", "Por favor, selecione os arquivos de origem.")
            return

        operacao = self.var_operacao_midia.get()

        try:
            if operacao == "PDF_TO_IMG":
                if not pymupdf_disponivel:
                    raise ImportError("A biblioteca PyMuPDF (fitz) não está instalada. Execute:\npip install pymupdf")

                caminho_origem = self.caminhos_midia_origem[0]
                if not caminho_origem.lower().endswith(".pdf"):
                    raise ValueError("O arquivo de origem deve ser um PDF.")

                pasta_destino = filedialog.askdirectory(title="Selecione a pasta para salvar as imagens extraídas")
                if not pasta_destino:
                    return

                pdf_doc = fitz.open(caminho_origem)
                nome_base = os.path.splitext(os.path.basename(caminho_origem))[0]
                formato_alvo = self.combo_img_fmt.get().lower()

                for pagina_num in range(len(pdf_doc)):
                    pagina = pdf_doc.load_page(pagina_num)
                    pix = pagina.get_pixmap()

                    caminho_temp_png = os.path.join(pasta_destino, f"{nome_base}_temp_{pagina_num + 1}.png")
                    pix.save(caminho_temp_png)

                    caminho_final = os.path.join(pasta_destino, f"{nome_base}_pag_{pagina_num + 1}.{formato_alvo}")
                    img = PILImage.open(caminho_temp_png)

                    if formato_alvo in ["jpg", "jpeg"] and img.mode in ("RGBA", "LA"):
                        fundo_branco = PILImage.new("RGB", img.size, (255, 255, 255))
                        fundo_branco.paste(img, mask=img.split()[3])
                        fundo_branco.save(caminho_final, formato_alvo.upper(), quality=95)
                    else:
                        img.save(caminho_final, formato_alvo.upper(), quality=95)

                    img.close()
                    os.remove(caminho_temp_png)

                messagebox.showinfo("Sucesso", f"Conversão concluída! {len(pdf_doc)} páginas salvas em {formato_alvo.upper()}.")

            elif operacao == "IMG_TO_PDF":
                caminho_salvar_pdf = filedialog.asksaveasfilename(
                    defaultextension=".pdf",
                    filetypes=[("Documento PDF", "*.pdf")]
                )
                if not caminho_salvar_pdf:
                    return

                lista_imagens_convertidas = []

                for caminho_img in self.caminhos_midia_origem:
                    img = PILImage.open(caminho_img)
                    if img.mode in ("RGBA", "LA", "P"):
                        img = img.convert("RGB")
                    lista_imagens_convertidas.append(img)

                if lista_imagens_convertidas:
                    imagem_principal = lista_imagens_convertidas[0]
                    imagem_principal.save(
                        caminho_salvar_pdf,
                        save_all=True,
                        append_images=lista_imagens_convertidas[1:]
                    )

                    for img in lista_imagens_convertidas:
                        img.close()

                    messagebox.showinfo("Sucesso", "Todas as imagens foram unificadas e convertidas para PDF com sucesso!")

            elif operacao == "MP4_TO_MP3":
                from moviepy import VideoFileClip
                caminho_origem = self.caminhos_midia_origem[0]
                caminho_salvar = filedialog.asksaveasfilename(
                    defaultextension=".mp3",
                    filetypes=[("Áudio MP3", "*.mp3")]
                )
                if not caminho_salvar:
                    return

                video = VideoFileClip(caminho_origem)
                video.audio.write_audiofile(caminho_salvar)
                video.close()
                messagebox.showinfo("Sucesso", "Áudio extraído e convertido para MP3!")

            elif operacao == "WORD_TO_DOCX":
                caminho_origem = self.caminhos_midia_origem[0]
                ext_origem = os.path.splitext(caminho_origem)[1].lower()
                caminho_salvar = filedialog.asksaveasfilename(
                    defaultextension=".docx",
                    filetypes=[("Documento Word", "*.docx")]
                )
                if not caminho_salvar:
                    return

                if ext_origem == ".txt":
                    doc = Document()
                    with open(caminho_origem, "r", encoding="utf-8", errors="ignore") as f:
                        for linha in f:
                            doc.add_paragraph(linha.strip())
                    doc.save(caminho_salvar)
                    messagebox.showinfo("Sucesso", "Arquivo de texto convertido para DOCX com sucesso!")

                elif ext_origem == ".doc":
                    try:
                        import win32com.client
                        word = win32com.client.Dispatch("Word.Application")
                        doc = word.Documents.Open(os.path.abspath(caminho_origem))
                        doc.SaveAs2(os.path.abspath(caminho_salvar), FileFormat=16)
                        doc.Close()
                        word.Quit()
                        messagebox.showinfo("Sucesso", "Conversão nativa de .doc para .docx concluída!")
                    except Exception as e:
                        messagebox.showerror("Erro", f"Necessário Microsoft Word instalado no Windows para conversão nativa de arquivos legados .doc:\n{str(e)}")

        except Exception as e:
            messagebox.showerror("Erro no Processamento", str(e))

    # --- Aba 3: Downloader YouTube ---

    def setup_tab_youtube(self):
        frame_link = ttk.LabelFrame(self.tab_youtube, text=" Link do Vídeo (YouTube) ", padding=12)
        frame_link.pack(fill="x", padx=15, pady=8)

        self.entry_url = ttk.Entry(frame_link, width=60)
        self.entry_url.pack(fill="x", padx=5, pady=5)
        self.entry_url.insert(0, "Cole o link aqui...")
        self.entry_url.bind("<FocusIn>", self.clear_placeholder)

        frame_fmt = ttk.LabelFrame(self.tab_youtube, text=" Tipo de Download ", padding=12)
        frame_fmt.pack(fill="x", padx=15, pady=8)

        self.var_tipo_download = tk.StringVar(value="video")

        rad_video = ttk.Radiobutton(frame_fmt, text="Vídeo Completo (MP4)", variable=self.var_tipo_download, value="video", command=self.toggle_quality_options)
        rad_video.pack(anchor="w", padx=10, pady=2)

        rad_audio = ttk.Radiobutton(frame_fmt, text="Apenas Áudio (Extrair MP3)", variable=self.var_tipo_download, value="audio", command=self.toggle_quality_options)
        rad_audio.pack(anchor="w", padx=10, pady=2)

        self.frame_qualidade = ttk.LabelFrame(self.tab_youtube, text=" Qualidade do Vídeo (Apenas para MP4) ", padding=12)
        self.frame_qualidade.pack(fill="x", padx=15, pady=8)

        self.var_qualidade = tk.StringVar(value="best")

        self.rad_best = ttk.Radiobutton(self.frame_qualidade, text="Melhor Qualidade Disponível (4K / 1080p / 720p)", variable=self.var_qualidade, value="best")
        self.rad_best.pack(anchor="w", padx=10, pady=2)

        self.rad_720p = ttk.Radiobutton(self.frame_qualidade, text="Qualidade Alta / Padrão (720p)", variable=self.var_qualidade, value="720")
        self.rad_720p.pack(anchor="w", padx=10, pady=2)

        self.rad_480p = ttk.Radiobutton(self.frame_qualidade, text="Qualidade Média / Econômica (480p)", variable=self.var_qualidade, value="480")
        self.rad_480p.pack(anchor="w", padx=10, pady=2)

        btn_download = ttk.Button(self.tab_youtube, text="BAIXAR", command=self.download_youtube)
        btn_download.pack(pady=15, ipadx=15, ipady=5)

    def clear_placeholder(self, event):
        if self.entry_url.get() == "Cole o link aqui...":
            self.entry_url.delete(0, tk.END)

    def toggle_quality_options(self):
        if self.var_tipo_download.get() == "audio":
            self.rad_best.config(state="disabled")
            self.rad_720p.config(state="disabled")
            self.rad_480p.config(state="disabled")
        else:
            self.rad_best.config(state="normal")
            self.rad_720p.config(state="normal")
            self.rad_480p.config(state="normal")

    def download_youtube(self):
        url = self.entry_url.get().strip()
        if not url or url == "Cole o link aqui...":
            messagebox.showwarning("Aviso", "Por favor, insira um link válido do YouTube.")
            return

        pasta_destino = filedialog.askdirectory(title="Selecione onde salvar o download")
        if not pasta_destino:
            return

        tipo_download = self.var_tipo_download.get()
        qualidade = self.var_qualidade.get()

        ydl_opts = {
            'outtmpl': os.path.join(pasta_destino, '%(title)s.%(ext)s'),
            'quiet': True,
            'no_warnings': True,
        }

        if tipo_download == "audio":
            ydl_opts.update({'format': 'bestaudio'})
        else:
            if qualidade == "720":
                ydl_opts.update({'format': 'best[height<=720][ext=mp4]/best[height<=720]/best'})
            elif qualidade == "480":
                ydl_opts.update({'format': 'best[height<=480][ext=mp4]/best[height<=480]/best'})
            else:
                ydl_opts.update({'format': 'best[ext=mp4]/best'})

        try:
            self.root.config(cursor="watch")
            self.root.update()

            with yt_dlp.YoutubeDL(ydl_opts) as ydl:
                info = ydl.extract_info(url, download=True)
                arquivo_baixado = ydl.prepare_filename(info)

            if tipo_download == "audio":
                from moviepy import VideoFileClip
                nome_base = os.path.splitext(arquivo_baixado)[0]
                caminho_mp3 = nome_base + ".mp3"

                clip_audio = VideoFileClip(arquivo_baixado)
                clip_audio.audio.write_audiofile(caminho_mp3, logger=None)
                clip_audio.close()

                if os.path.exists(arquivo_baixado) and arquivo_baixado != caminho_mp3:
                    os.remove(arquivo_baixado)

            messagebox.showinfo("Sucesso!", f"Download concluído com sucesso em:\n{pasta_destino}")
            self.entry_url.delete(0, tk.END)
            self.entry_url.insert(0, "Cole o link aqui...")

        except Exception as e:
            messagebox.showerror("Erro de Download", f"Não foi possível processar o download:\n{str(e)}")

        finally:
            self.root.config(cursor="")


if __name__ == "__main__":
    root = tk.Tk()
    app = ConversorApp(root)
    root.mainloop()
