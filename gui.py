import customtkinter as ctk
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import threading
import logging
from typing import Dict, List
import os
from datetime import datetime

from excel_reader import ExcelReader
from pdf_finder import PDFFinder
from email_sender import EmailSender

class EmailSenderGUI:
    def __init__(self):
        # Configurar CustomTkinter
        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")
        
        # Criar janela principal
        self.root = ctk.CTk()
        self.root.title("Sistema de Envio de E-mails")
        self.root.geometry("900x800")
        self.root.resizable(True, True)
        
        # Variáveis
        self.excel_reader = None
        self.pdf_finder = None
        self.email_sender = None
        self.companies = []
        self.groups = {}
        
        # Configurar logging
        self.setup_logging()
        
        # Criar interface
        self.create_widgets()
        
        # Inicializar Excel reader
        self.initialize_excel_reader()
        
    def setup_logging(self):
        """Configura sistema de logging"""
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler('email_sender.log'),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
    
    def create_widgets(self):
        """Cria todos os widgets da interface"""
        # Criar frame principal com scrollbar
        main_container = ctk.CTkFrame(self.root)
        main_container.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Criar canvas para scroll
        canvas = tk.Canvas(main_container, bg='#2b2b2b', highlightthickness=0)
        scrollbar = ttk.Scrollbar(main_container, orient="vertical", command=canvas.yview)
        scrollable_frame = ctk.CTkFrame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        # Frame principal
        main_frame = ctk.CTkFrame(scrollable_frame)
        main_frame.pack(fill="both", expand=True, padx=20, pady=20)
        
        # Título
        title_label = ctk.CTkLabel(
            main_frame, 
            text="📧 Sistema de Envio de E-mails", 
            font=ctk.CTkFont(size=24, weight="bold")
        )
        title_label.pack(pady=20)
        
        # Frame de configuração de e-mail
        email_config_frame = ctk.CTkFrame(main_frame)
        email_config_frame.pack(fill="x", padx=20, pady=10)
        
        # Configurações de e-mail
        email_label = ctk.CTkLabel(email_config_frame, text="Configurações de E-mail", font=ctk.CTkFont(size=16, weight="bold"))
        email_label.pack(pady=10)
        
        # E-mail do remetente
        self.sender_email_var = tk.StringVar()
        sender_frame = ctk.CTkFrame(email_config_frame)
        sender_frame.pack(fill="x", padx=20, pady=5)
        
        ctk.CTkLabel(sender_frame, text="E-mail do remetente:").pack(anchor="w")
        self.sender_email_entry = ctk.CTkEntry(sender_frame, textvariable=self.sender_email_var, width=300, placeholder_text="seu-email@gmail.com")
        self.sender_email_entry.pack(fill="x", pady=5)
        
        # Senha do remetente
        self.password_var = tk.StringVar()
        password_frame = ctk.CTkFrame(email_config_frame)
        password_frame.pack(fill="x", padx=20, pady=5)
        
        ctk.CTkLabel(password_frame, text="Senha/App Password:").pack(anchor="w")
        self.password_entry = ctk.CTkEntry(password_frame, textvariable=self.password_var, show="*", width=300, placeholder_text="Digite sua senha ou App Password")
        self.password_entry.pack(fill="x", pady=5)
        
        # Botão de teste de conexão
        self.test_btn = ctk.CTkButton(
            email_config_frame, 
            text="Testar Conexão", 
            command=self.test_connection,
            fg_color="green"
        )
        self.test_btn.pack(pady=10)
        
        # Frame de configuração de período
        period_frame = ctk.CTkFrame(main_frame)
        period_frame.pack(fill="x", padx=20, pady=10)
        
        period_label = ctk.CTkLabel(period_frame, text="Configuração de Período", font=ctk.CTkFont(size=16, weight="bold"))
        period_label.pack(pady=10)
        
        # Mês e Ano
        month_year_frame = ctk.CTkFrame(period_frame)
        month_year_frame.pack(fill="x", padx=20, pady=5)
        
        # Mês
        month_frame = ctk.CTkFrame(month_year_frame)
        month_frame.pack(side="left", fill="x", expand=True, padx=(0, 10))
        
        ctk.CTkLabel(month_frame, text="Mês:").pack(anchor="w")
        self.month_var = tk.IntVar(value=7)  # Julho por padrão
        self.month_combo = ctk.CTkComboBox(
            month_frame, 
            values=[str(i) for i in range(1, 13)],
            variable=self.month_var,
            command=self.on_month_year_change
        )
        self.month_combo.pack(fill="x", pady=5)
        
        # Ano
        year_frame = ctk.CTkFrame(month_year_frame)
        year_frame.pack(side="right", fill="x", expand=True, padx=(10, 0))
        
        ctk.CTkLabel(year_frame, text="Ano:").pack(anchor="w")
        self.year_var = tk.IntVar(value=2025)  # 2025 por padrão
        self.year_combo = ctk.CTkComboBox(
            year_frame, 
            values=[str(i) for i in range(2020, 2031)],
            variable=self.year_var,
            command=self.on_month_year_change
        )
        self.year_combo.pack(fill="x", pady=5)
        
        # Informações do sheet
        self.sheet_info_label = ctk.CTkLabel(period_frame, text="Selecione mês e ano para verificar o sheet", font=ctk.CTkFont(size=12))
        self.sheet_info_label.pack(pady=5)
        
        # Frame de arquivos
        files_frame = ctk.CTkFrame(main_frame)
        files_frame.pack(fill="x", padx=20, pady=10)
        
        files_label = ctk.CTkLabel(files_frame, text="Configurações de Arquivos", font=ctk.CTkFont(size=16, weight="bold"))
        files_label.pack(pady=10)
        
        # Arquivo Excel
        excel_frame = ctk.CTkFrame(files_frame)
        excel_frame.pack(fill="x", padx=20, pady=5)
        
        ctk.CTkLabel(excel_frame, text="Arquivo Excel:").pack(anchor="w")
        excel_path_frame = ctk.CTkFrame(excel_frame)
        excel_path_frame.pack(fill="x", pady=5)
        
        self.excel_path_var = tk.StringVar(value=os.path.abspath("Relacao_Email_Wpp.xlsx"))
        self.excel_path_entry = ctk.CTkEntry(excel_path_frame, textvariable=self.excel_path_var)
        self.excel_path_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))
        
        ctk.CTkButton(excel_path_frame, text="Procurar", command=self.browse_excel).pack(side="right")
        
        # Diretório de PDFs
        pdf_frame = ctk.CTkFrame(files_frame)
        pdf_frame.pack(fill="x", padx=20, pady=5)
        
        ctk.CTkLabel(pdf_frame, text="Diretório de PDFs:").pack(anchor="w")
        pdf_path_frame = ctk.CTkFrame(pdf_frame)
        pdf_path_frame.pack(fill="x", pady=5)
        
        self.pdf_path_var = tk.StringVar(value=r"C:\Users\Logika\Desktop\Boletos_email")
        self.pdf_path_entry = ctk.CTkEntry(pdf_path_frame, textvariable=self.pdf_path_var)
        self.pdf_path_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))
        
        ctk.CTkButton(pdf_path_frame, text="Procurar", command=self.browse_pdf_dir).pack(side="right")
        
        # Botão de carregar dados
        self.load_btn = ctk.CTkButton(
            files_frame, 
            text="Carregar Dados", 
            command=self.load_data,
            fg_color="blue"
        )
        self.load_btn.pack(pady=10)
        
        # Frame de informações
        info_frame = ctk.CTkFrame(main_frame)
        info_frame.pack(fill="both", expand=True, padx=20, pady=10)
        
        info_label = ctk.CTkLabel(info_frame, text="Informações dos Dados", font=ctk.CTkFont(size=16, weight="bold"))
        info_label.pack(pady=10)
        
        # Text widget para informações
        self.info_text = ctk.CTkTextbox(info_frame, height=200)
        self.info_text.pack(fill="both", expand=True, padx=20, pady=10)
        
        # Frame de controle
        control_frame = ctk.CTkFrame(main_frame)
        control_frame.pack(fill="x", padx=20, pady=10)
        
        # Botão de envio - SEMPRE HABILITADO
        self.send_btn = ctk.CTkButton(
            control_frame, 
            text="🚀 ENVIAR E-MAILS", 
            command=self.send_emails,
            fg_color="red",
            state="normal",
            font=ctk.CTkFont(size=16, weight="bold"),
            height=50
        )
        self.send_btn.pack(pady=20, fill="x")
        
        # Barra de progresso
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ctk.CTkProgressBar(control_frame)
        self.progress_bar.pack(fill="x", padx=20, pady=5)
        self.progress_bar.set(0)
        
        # Label de status
        self.status_label = ctk.CTkLabel(control_frame, text="Pronto para carregar dados")
        self.status_label.pack(pady=5)
        
        # Configurar scroll
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        # Configurar scroll com mouse
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        canvas.bind_all("<MouseWheel>", _on_mousewheel)
    
    def on_month_year_change(self, value=None):
        """Chamado quando mês ou ano são alterados"""
        try:
            month = self.month_var.get()
            year = self.year_var.get()
            
            # Verificar se o Excel reader já foi inicializado
            if hasattr(self, 'excel_reader') and self.excel_reader:
                sheet_info = self.excel_reader.get_sheet_info(month, year)
                
                if sheet_info['available']:
                    self.sheet_info_label.configure(
                        text=f"✅ Sheet {sheet_info['sheet_name']} disponível ({sheet_info['total_rows']} linhas)",
                        text_color="green"
                    )
                else:
                    self.sheet_info_label.configure(
                        text=f"❌ Sheet {sheet_info['sheet_name']} não encontrado",
                        text_color="red"
                    )
            else:
                # Inicializar Excel reader se ainda não foi feito
                excel_path = os.path.abspath("Relacao_Email_Wpp.xlsx")
                if os.path.exists(excel_path):
                    self.excel_reader = ExcelReader(excel_path)
                    self.on_month_year_change()  # Chamar recursivamente
                else:
                    self.sheet_info_label.configure(
                        text=f"📋 Sheet esperado: {month:02d}-{year:02d}",
                        text_color="orange"
                    )
        except Exception as e:
            self.sheet_info_label.configure(
                text=f"Erro ao verificar sheet: {e}",
                text_color="red"
            )
    
    def browse_excel(self):
        """Abre diálogo para selecionar arquivo Excel"""
        filename = filedialog.askopenfilename(
            title="Selecionar arquivo Excel",
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if filename:
            self.excel_path_var.set(filename)
            # Recarregar sheets disponíveis
            self.excel_reader = ExcelReader(filename)
            self.on_month_year_change()
    
    def initialize_excel_reader(self):
        """Inicializa o Excel reader com o arquivo padrão"""
        excel_path = os.path.abspath("Relacao_Email_Wpp.xlsx")
        if os.path.exists(excel_path):
            self.excel_reader = ExcelReader(excel_path)
            self.on_month_year_change()
    
    def browse_pdf_dir(self):
        """Abre diálogo para selecionar diretório de PDFs"""
        directory = filedialog.askdirectory(title="Selecionar diretório de PDFs")
        if directory:
            self.pdf_path_var.set(directory)
    
    def test_connection(self):
        """Testa conexão SMTP"""
        sender_email = self.sender_email_var.get()
        password = self.password_var.get()
        
        if not sender_email or not password:
            messagebox.showerror("Erro", "Preencha e-mail e senha")
            return
        
        self.test_btn.configure(text="Testando...", state="disabled")
        
        def test_thread():
            try:
                email_sender = EmailSender(sender_email, password)
                success = email_sender.test_connection()
                
                self.root.after(0, lambda: self.test_btn.configure(
                    text="Conexão OK" if success else "Falha na Conexão",
                    fg_color="green" if success else "red",
                    state="normal"
                ))
                
                if success:
                    self.root.after(0, lambda: messagebox.showinfo("Sucesso", "Conexão SMTP testada com sucesso!"))
                else:
                    self.root.after(0, lambda: messagebox.showerror("Erro", "Falha na conexão SMTP. Verifique e-mail e senha."))
                    
            except Exception as e:
                self.root.after(0, lambda: self.test_btn.configure(text="Erro", fg_color="red", state="normal"))
                self.root.after(0, lambda: messagebox.showerror("Erro", f"Erro ao testar conexão: {e}"))
        
        threading.Thread(target=test_thread, daemon=True).start()
    
    def load_data(self):
        """Carrega dados do Excel e PDFs"""
        # Usar arquivo Excel do diretório atual
        excel_path = os.path.abspath("Relacao_Email_Wpp.xlsx")
        pdf_path = self.pdf_path_var.get()
        month = self.month_var.get()
        year = self.year_var.get()
        
        if not os.path.exists(excel_path):
            messagebox.showerror("Erro", f"Arquivo Excel não encontrado: {excel_path}")
            return
        
        if not pdf_path:
            messagebox.showerror("Erro", "Preencha caminho dos PDFs")
            return
        
        self.load_btn.configure(text="Carregando...", state="disabled")
        self.status_label.configure(text="Carregando dados...")
        
        def load_thread():
            try:
                # Carregar Excel
                self.excel_reader = ExcelReader(excel_path)
                self.companies, self.groups = self.excel_reader.get_all_companies(month, year)
                
                # Carregar PDFs
                self.pdf_finder = PDFFinder(pdf_path)
                
                # Atualizar interface
                self.root.after(0, self.update_info_display)
                self.root.after(0, lambda: self.load_btn.configure(text="Dados Carregados", fg_color="green", state="normal"))
                self.root.after(0, lambda: self.status_label.configure(text="Dados carregados com sucesso"))
                
            except Exception as e:
                self.root.after(0, lambda: self.load_btn.configure(text="Erro", fg_color="red", state="normal"))
                self.root.after(0, lambda: messagebox.showerror("Erro", f"Erro ao carregar dados: {e}"))
                self.root.after(0, lambda: self.status_label.configure(text="Erro ao carregar dados"))
        
        threading.Thread(target=load_thread, daemon=True).start()
    
    def update_info_display(self):
        """Atualiza display de informações"""
        self.info_text.delete("1.0", tk.END)
        
        month = self.month_var.get()
        year = self.year_var.get()
        
        info_text = f"""📊 DADOS CARREGADOS - {month:02d}/{year}

📋 Empresas encontradas: {len(self.companies)}
📁 Grupos empresariais: {len(self.groups)}
📄 PDFs disponíveis: {len(self.pdf_finder.pdf_files) if self.pdf_finder else 0}

📋 EMPRESAS:
"""
        
        for company in self.companies:
            group_info = f" (Grupo: {company['group_code']})" if company['group_code'] else " (Individual)"
            info_text += f"• {company['name']} - {company['email']}{group_info}\n"
        
        info_text += "\n📁 GRUPOS EMPRESARIAIS:\n"
        
        for group_key, companies in self.groups.items():
            if group_key.startswith("individual_"):
                info_text += f"• Individual: {companies[0]['name']}\n"
            else:
                company_names = [c['name'] for c in companies]
                info_text += f"• Grupo {group_key}: {', '.join(company_names)}\n"
        
        if self.pdf_finder:
            info_text += f"\n📄 PDFs DISPONÍVEIS ({len(self.pdf_finder.pdf_files)}):\n"
            for pdf in self.pdf_finder.pdf_files[:10]:  # Mostra apenas os primeiros 10
                pdf_name = os.path.basename(pdf)
                info_text += f"• {pdf_name}\n"
            
            if len(self.pdf_finder.pdf_files) > 10:
                info_text += f"... e mais {len(self.pdf_finder.pdf_files) - 10} arquivos\n"
        
        self.info_text.insert("1.0", info_text)
    
    def send_emails(self):
        """Envia e-mails"""
        sender_email = self.sender_email_var.get()
        password = self.password_var.get()
        
        if not sender_email or not password:
            messagebox.showerror("Erro", "Preencha e-mail e senha")
            return
        
        if not self.companies or not self.groups:
            messagebox.showerror("Erro", "Carregue os dados primeiro")
            return
        
        # Confirmar envio
        result = messagebox.askyesno(
            "Confirmar Envio", 
            f"Enviar e-mails para {len(self.groups)} destinatários?\n\n"
            "Esta ação não pode ser desfeita."
        )
        
        if not result:
            return
        
        self.send_btn.configure(text="Enviando...", state="disabled")
        self.progress_bar.set(0)
        
        def send_thread():
            try:
                email_sender = EmailSender(sender_email, password)
                total_groups = len(self.groups)
                sent_count = 0
                failed_count = 0
                
                for group_key, companies in self.groups.items():
                    try:
                        # Determinar e-mail do destinatário (usa o primeiro do grupo)
                        recipient_email = companies[0]['email']
                        
                        # Encontrar PDFs para o grupo
                        pdf_attachments = self.pdf_finder.find_pdfs_for_group(companies)
                        
                        # Determinar se é grupo ou individual
                        is_group = not group_key.startswith("individual_") and len(companies) > 1
                        
                        # Enviar e-mail
                        success = email_sender.send_email(
                            recipient_email, 
                            companies, 
                            pdf_attachments, 
                            self.month_var.get(), 
                            self.year_var.get(), 
                            is_group
                        )
                        
                        if success:
                            sent_count += 1
                        else:
                            failed_count += 1
                        
                        # Atualizar progresso
                        progress = (sent_count + failed_count) / total_groups
                        self.root.after(0, lambda p=progress: self.progress_bar.set(p))
                        self.root.after(0, lambda: self.status_label.configure(
                            text=f"Enviados: {sent_count}, Falhas: {failed_count}"
                        ))
                        
                    except Exception as e:
                        failed_count += 1
                        self.logger.error(f"Erro ao enviar para grupo {group_key}: {e}")
                
                # Salvar relatório de empresas sem PDF
                if hasattr(email_sender, 'companies_without_pdf') and email_sender.companies_without_pdf:
                    report_file = email_sender.save_companies_without_pdf(month, year)
                    if report_file:
                        self.root.after(0, lambda: messagebox.showinfo(
                            "Relatório Gerado", 
                            f"Relatório de empresas sem PDF salvo em: {report_file}"
                        ))
                
                # Finalizar
                self.root.after(0, lambda: self.send_btn.configure(text="🚀 ENVIAR E-MAILS", fg_color="red", state="normal"))
                self.root.after(0, lambda: messagebox.showinfo(
                    "Envio Concluído", 
                    f"Envio finalizado!\n\nEnviados: {sent_count}\nFalhas: {failed_count}\n\nEmpresas sem PDF: {len(email_sender.companies_without_pdf) if hasattr(email_sender, 'companies_without_pdf') else 0}"
                ))
                
            except Exception as e:
                error_msg = str(e)
                self.root.after(0, lambda: self.send_btn.configure(text="🚀 ENVIAR E-MAILS", fg_color="red", state="normal"))
                self.root.after(0, lambda: messagebox.showerror("Erro", f"Erro durante envio: {error_msg}"))
        
        threading.Thread(target=send_thread, daemon=True).start()
    
    def run(self):
        """Executa a aplicação"""
        self.root.mainloop()

if __name__ == "__main__":
    app = EmailSenderGUI()
    app.run() 