import pandas as pd
import win32com.client as win32
from datetime import datetime
import tkinter as tk
from tkinter import messagebox
import time
import logging
import pythoncom
import threading
import os
from dotenv import load_dotenv

# Carrega as variáveis do arquivo .env
load_dotenv()

# --- VARIÁVEIS DE CONFIGURAÇÃO ---
EXCEL_PATH = os.getenv('CAMINHO_BASE_CRM', r'C:\caminho\ficticio\BASE_CRM.xlsm')
MACRO_WHATSAPP_NAME = 'enviarWhatsAppPersonalizado' # Nome da macro VBA é fixo

if not os.path.exists(EXCEL_PATH):
    logging.warning(f"Caminho do Excel não encontrado: {EXCEL_PATH}. Verifique o arquivo .env")

logging.basicConfig(
    level=logging.DEBUG,
    format='%(asctime)s - %(message)s',
    handlers=[
        logging.StreamHandler()
    ]
)

def enviar_emails():
    try:
        # Usa o caminho seguro da variável global
        excel_path = EXCEL_PATH 
        
        # Carregar dados da planilha
        logging.info("Carregando dados da planilha")
        base_df = pd.read_excel(
            excel_path,
            sheet_name='BASE DE DADOS',
            header=2,
            parse_dates=['Data de instalação']
        )
        comunicado_df = pd.read_excel(excel_path, sheet_name='COMUNICADO')

        # Criar dicionário de dias/mensagens
        dias_mensagens = dict(zip(comunicado_df['Dia'], comunicado_df['Mensagem Sugestão']))
        
        # Iniciar aplicação Outlook
        logging.info("Iniciando aplicação Outlook")
        outlook = win32.Dispatch("Outlook.Application")
        namespace = outlook.GetNamespace("MAPI")
        
        # Configurar pastas
        sent_folder = namespace.GetDefaultFolder(5)  # Pasta Itens Enviados
        outbox = namespace.GetDefaultFolder(4)      # Pasta Caixa de Saída
        
        # Variáveis de controle
        enviados = 0
        falhas = 0
        total_tentativas = 0
        erros_detalhados = []
        start_time = datetime.now()
        emails_enviados = []
        
        # Processar cada registro e enviar e-mails com intervalo de 5 segundos
        for index, row in base_df.iterrows():
            excel_row = index + 4
            
            try:
                # Validar dados obrigatórios
                if pd.isna(row['Data de instalação']):
                    raise ValueError(f"Linha {excel_row}: Data de instalação ausente")
                
                if pd.isna(row['Email']):
                    raise ValueError(f"Linha {excel_row}: Email não cadastrado")
                
                # Calcular dias desde a ativação
                data_ativacao = row['Data de instalação'].date()
                dias = (datetime.now().date() - data_ativacao).days
                
                if dias not in dias_mensagens:
                    continue  # Pular se não houver mensagem para este dia

                total_tentativas += 1

                # Obter nome do cliente para substituir no texto
                nome_cliente = row['Nome_WhatsApp'] if 'Nome_WhatsApp' in base_df.columns and pd.notna(row['Nome_WhatsApp']) else 'Cliente'
                
                mensagem = dias_mensagens[dias]
                
                # Substituir marcador [Nome] pelo nome real
                if '[Nome]' in mensagem:
                    mensagem = mensagem.replace('[Nome]', str(nome_cliente))
                
                # Criar e-mail
                mail = outlook.CreateItem(0)
                mail.To = row['Email']
                mail.Subject = 'Comunicado Importante'
                mail.Body = mensagem
                
                # Envio do e-mail
                mail.Send()
                enviados += 1
                emails_enviados.append(row['Email'].lower())
                logging.info(f"Linha {excel_row}: E-mail enviado para {row['Email']}")
                
                # Intervalo entre envios
                time.sleep(5) 
                
            except Exception as e:
                falhas += 1
                logging.error(f"Linha {excel_row}: Erro - {str(e)}")
                time.sleep(1)
        
        # Gerar relatório
        relatorio = [
            f"⚡ Tempo total: {str(datetime.now() - start_time).split('.')[0]}",
            f"📤 Tentativas: {total_tentativas}",
            f"✅ Enviados com sucesso: {enviados}",
            f"❌ Falhas detectadas: {falhas}",
            f"📧 E-mails processados: {len(emails_enviados)}"
        ]
        
        if erros_detalhados:
            relatorio.append("\n🔍 Erros detalhados (primeiros 5):")
            relatorio += erros_detalhados[:5]
        
        messagebox.showinfo(
            "Relatório Final",
            "\n".join(relatorio)
        )
        
    except Exception as e:
        logging.critical(f"Erro crítico: {str(e)}")
        messagebox.showerror("Erro Crítico", f"Falha no processo principal:\n{str(e)}")

def executar_macro_vba():
    try:
        logging.info("Iniciando execução da macro VBA WhatsApp")
        
        # Usa o caminho seguro da variável global
        excel_path = EXCEL_PATH
        macro_name = MACRO_WHATSAPP_NAME # Usa a variável global

        pythoncom.CoInitialize()

        excel_app = win32.DispatchEx("Excel.Application")
        excel_app.Visible = False
        excel_app.DisplayAlerts = False

        logging.info(f"Abrindo arquivo Excel: {excel_path}")
        wb = excel_app.Workbooks.Open(excel_path)

        logging.info(f"Executando macro: {macro_name}")
        excel_app.Application.Run(macro_name)
        logging.info("Macro executada com sucesso")

        wb.Close(SaveChanges=False)
        excel_app.Quit()
        logging.info("Excel fechado após execução da macro")
        
        root.after(0, lambda: messagebox.showinfo("WhatsApp", "Envio via WhatsApp finalizado!"))

    except Exception as e:
        logging.error(f"Erro ao executar macro VBA WhatsApp: {str(e)}")
        root.after(0, lambda: messagebox.showerror("Erro", f"Erro na execução da macro VBA:\n{str(e)}"))
    finally:
        root.after(0, lambda: btn_whatsapp.config(state=tk.NORMAL))
        root.after(0, lambda: progress_label.config(text=""))


def on_btn_whatsapp_click():
    btn_whatsapp.config(state=tk.DISABLED)
    progress_label.config(
        text="Aguarde, enviando mensagens...",
        fg="black",
        font=("Arial", 10, "bold")
    )
    
    # Executar macro VBA em thread separada
    threading.Thread(target=executar_macro_vba).start()

# Configurar interface gráfica
root = tk.Tk()
root.title("Sistema de Comunicação")
root.geometry("320x150") 

btn_frame = tk.Frame(root)
btn_frame.pack(pady=15)

btn_email = tk.Button(
    btn_frame,
    text="ENVIAR EMAILS",
    command=enviar_emails,
    width=18,
    height=2,
    bg="#3498db",
    fg="black"
)
btn_email.pack(side=tk.LEFT, padx=10)

btn_whatsapp = tk.Button(
    btn_frame,
    text="ENVIAR WHATSAPP",
    width=18,
    height=2,
    command=on_btn_whatsapp_click,
    bg="#2ecc71",
    fg="black"
)
btn_whatsapp.pack(side=tk.LEFT)

# Adicionar label para mostrar o status
progress_label = tk.Label(root, text="", fg="blue")
progress_label.pack(pady=10)

root.mainloop()