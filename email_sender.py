import smtplib
import ssl
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from typing import List, Dict
import logging
import os
import pandas as pd
from datetime import datetime

class EmailSender:
    def __init__(self, sender_email: str, password: str):
        self.sender_email = sender_email
        self.password = password
        self.logger = logging.getLogger(__name__)
        
        # Configurações SMTP para Gmail
        self.smtp_server = "smtp.gmail.com"
        self.smtp_port = 587
        
        # Lista de empresas sem PDF
        self.companies_without_pdf = []
    
    def add_company_without_pdf(self, company_name: str, reason: str):
        """Adiciona empresa à lista de empresas sem PDF"""
        self.companies_without_pdf.append({
            'company_name': company_name,
            'reason': reason,
            'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        })
    
    def save_companies_without_pdf(self, month: int, year: int):
        """Salva lista de empresas sem PDF em arquivo Excel"""
        if not self.companies_without_pdf:
            return
        
        try:
            # Criar DataFrame
            df = pd.DataFrame(self.companies_without_pdf)
            
            # Nome do arquivo
            filename = f"empresas_sem_pdf_{month:02d}_{year}.xlsx"
            
            # Salvar Excel
            df.to_excel(filename, index=False)
            self.logger.info(f"Lista de empresas sem PDF salva em: {filename}")
            
            return filename
        except Exception as e:
            self.logger.error(f"Erro ao salvar empresas sem PDF: {e}")
            return None
    
    def create_html_email_content(self, companies: List[Dict], month: int, year: int, is_group: bool = False) -> str:
        """Cria conteúdo HTML do e-mail com mensagem personalizada"""
        
        # Formatar mês de referência
        month_names = [
            "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
            "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"
        ]
        month_name = month_names[month - 1]
        year_short = str(year)[-2:]  # Últimos 2 dígitos do ano
        ref_period = f"{month:02d}/{year_short}"
        
        if is_group:
            company_names = [company['name'] for company in companies]
            company_list = "<br>".join([f"• {name}" for name in company_names])
            
            html_content = f"""
            <!DOCTYPE html>
            <html>
            <head>
                <meta charset="UTF-8">
                <style>
                    body {{
                        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
                        line-height: 1.6;
                        color: #333;
                        max-width: 600px;
                        margin: 0 auto;
                        padding: 20px;
                        background-color: #f9f9f9;
                    }}
                    .container {{
                        background-color: white;
                        padding: 30px;
                        border-radius: 10px;
                        box-shadow: 0 2px 10px rgba(0,0,0,0.1);
                    }}
                    .header {{
                        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
                        color: white;
                        padding: 20px;
                        border-radius: 8px;
                        margin-bottom: 20px;
                        text-align: center;
                    }}
                    .content {{
                        padding: 20px 0;
                    }}
                    .company-list {{
                        background-color: #f8f9fa;
                        padding: 15px;
                        border-radius: 5px;
                        margin: 15px 0;
                        border-left: 4px solid #667eea;
                    }}
                    .signature {{
                        margin-top: 30px;
                        padding-top: 20px;
                        border-top: 1px solid #eee;
                        text-align: left;
                        color: #666;
                        font-size: 14px;
                    }}
                    .footer {{
                        margin-top: 20px;
                        padding-top: 20px;
                        border-top: 1px solid #eee;
                        text-align: center;
                        color: #666;
                        font-size: 12px;
                    }}
                </style>
            </head>
            <body>
                <div class="container">
                    <div class="header">
                        <h1>📋 Boleto de Honorários Contábeis</h1>
                    </div>
                    
                    <div class="content">
                        <p>Bom dia!</p>
                        
                        <p>Segue em anexo boleto de honorários contábeis ref. {ref_period}.</p>
                        
                        <p>Este e-mail se refere as empresas:</p>
                        
                        <div class="company-list">
                            {company_list}
                        </div>
                        
                        <div class="signature">
                            <p>--</p>
                            <p>Por gentileza confirme o recebimento deste e-mail.</p>
                            <p><strong>Grato,</strong><br>
                            <strong>Luiz Fernando</strong><br>
                            <strong>(43) 3035-4343</strong></p>
                        </div>
                    </div>
                    
                    <div class="footer">
                        <p>Este e-mail foi enviado automaticamente pelo sistema de documentação.</p>
                    </div>
                </div>
            </body>
            </html>
            """
        else:
            # E-mail para empresa individual
            company_name = companies[0]['name']
            
            html_content = f"""
            <!DOCTYPE html>
            <html>
            <head>
                <meta charset="UTF-8">
                <style>
                    body {{
                        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
                        line-height: 1.6;
                        color: #333;
                        max-width: 600px;
                        margin: 0 auto;
                        padding: 20px;
                        background-color: #f9f9f9;
                    }}
                    .container {{
                        background-color: white;
                        padding: 30px;
                        border-radius: 10px;
                        box-shadow: 0 2px 10px rgba(0,0,0,0.1);
                    }}
                    .header {{
                        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
                        color: white;
                        padding: 20px;
                        border-radius: 8px;
                        margin-bottom: 20px;
                        text-align: center;
                    }}
                    .content {{
                        padding: 20px 0;
                    }}
                    .company-name {{
                        background-color: #f8f9fa;
                        padding: 15px;
                        border-radius: 5px;
                        margin: 15px 0;
                        border-left: 4px solid #667eea;
                        font-weight: bold;
                    }}
                    .signature {{
                        margin-top: 30px;
                        padding-top: 20px;
                        border-top: 1px solid #eee;
                        text-align: left;
                        color: #666;
                        font-size: 14px;
                    }}
                    .footer {{
                        margin-top: 20px;
                        padding-top: 20px;
                        border-top: 1px solid #eee;
                        text-align: center;
                        color: #666;
                        font-size: 12px;
                    }}
                </style>
            </head>
            <body>
                <div class="container">
                    <div class="header">
                        <h1>📋 Boleto de Honorários Contábeis</h1>
                    </div>
                    
                    <div class="content">
                        <p>Bom dia!</p>
                        
                        <p>Segue em anexo boleto de honorários contábeis ref. {ref_period}.</p>
                        
                        <p>Este e-mail se refere à empresa:</p>
                        
                        <div class="company-name">
                            {company_name}
                        </div>
                        
                        <div class="signature">
                            <p>--</p>
                            <p>Por gentileza confirme o recebimento deste e-mail.</p>
                            <p><strong>Grato,</strong><br>
                            <strong>Luiz Fernando</strong><br>
                            <strong>(43) 3035-4343</strong></p>
                        </div>
                    </div>
                    
                    <div class="footer">
                        <p>Este e-mail foi enviado automaticamente pelo sistema de documentação.</p>
                    </div>
                </div>
            </body>
            </html>
            """
        
        return html_content
    
    def create_email_subject(self, companies: List[Dict], month: int, year: int, is_group: bool = False) -> str:
        """Cria assunto do e-mail"""
        month_names = [
            "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
            "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"
        ]
        month_name = month_names[month - 1]
        year_short = str(year)[-2:]
        ref_period = f"{month:02d}/{year_short}"
        
        if is_group:
            company_names = [company['name'] for company in companies]
            if len(company_names) == 1:
                return f"Boleto Honorários Contábeis - {company_names[0]} - Ref. {ref_period}"
            else:
                return f"Boleto Honorários Contábeis - Ref. {ref_period}"
        else:
            return f"Boleto Honorários Contábeis - {companies[0]['name']} - Ref. {ref_period}"
    
    def send_email(self, recipient_email: str, companies: List[Dict], 
                   pdf_attachments: List[str], month: int, year: int, is_group: bool = False) -> bool:
        """Envia e-mail com anexos"""
        try:
            # Verificar se há PDFs válidos
            if not pdf_attachments:
                # Adicionar empresas à lista de empresas sem PDF
                for company in companies:
                    self.add_company_without_pdf(company['name'], "Nenhum PDF encontrado")
                
                self.logger.warning(f"Nenhum PDF válido encontrado para envio. Empresas: {[c['name'] for c in companies]}")
                return False
            
            # Criar mensagem
            msg = MIMEMultipart()
            msg['From'] = self.sender_email
            msg['To'] = recipient_email
            msg['Subject'] = self.create_email_subject(companies, month, year, is_group)
            
            # Adicionar conteúdo HTML
            html_content = self.create_html_email_content(companies, month, year, is_group)
            msg.attach(MIMEText(html_content, 'html'))
            
            # Adicionar anexos PDF
            for pdf_path in pdf_attachments:
                if os.path.exists(pdf_path):
                    with open(pdf_path, "rb") as attachment:
                        part = MIMEBase('application', 'octet-stream')
                        part.set_payload(attachment.read())
                    
                    encoders.encode_base64(part)
                    part.add_header(
                        'Content-Disposition',
                        f'attachment; filename= {os.path.basename(pdf_path)}'
                    )
                    msg.attach(part)
                    self.logger.info(f"Anexo adicionado: {os.path.basename(pdf_path)}")
                else:
                    self.logger.warning(f"Arquivo não encontrado: {pdf_path}")
            
            # Enviar e-mail
            context = ssl.create_default_context()
            
            with smtplib.SMTP(self.smtp_server, self.smtp_port) as server:
                server.starttls(context=context)
                server.login(self.sender_email, self.password)
                text = msg.as_string()
                server.sendmail(self.sender_email, recipient_email, text)
            
            self.logger.info(f"E-mail enviado com sucesso para: {recipient_email}")
            return True
            
        except Exception as e:
            self.logger.error(f"Erro ao enviar e-mail para {recipient_email}: {e}")
            return False
    
    def test_connection(self) -> bool:
        """Testa conexão com servidor SMTP"""
        try:
            context = ssl.create_default_context()
            with smtplib.SMTP(self.smtp_server, self.smtp_port) as server:
                server.starttls(context=context)
                server.login(self.sender_email, self.password)
            
            self.logger.info("Conexão SMTP testada com sucesso")
            return True
        except Exception as e:
            self.logger.error(f"Erro na conexão SMTP: {e}")
            return False 