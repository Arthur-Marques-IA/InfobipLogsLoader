import customtkinter as ctk
from tkinter import filedialog, messagebox
import pandas as pd
from datetime import timedelta
from sqlalchemy import create_engine, event
import threading
import os
import pyodbc # Necessário para listar drivers

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Data Uploader Pro v3.3 - Enterprise")
        self.geometry("850x650")
        self.arquivos_selecionados = []
        
        # UI Setup
        self.grid_columnconfigure(0, weight=1)
        self.label_titulo = ctk.CTkLabel(self, text="Upload de Logs Infobip", font=("Roboto", 24, "bold"))
        self.label_titulo.pack(pady=20)

        self.btn_selecionar = ctk.CTkButton(self, text="1. Selecionar Planilhas", command=self.selecionar_arquivos, height=40)
        self.btn_selecionar.pack(pady=10)

        self.lbl_arquivos = ctk.CTkLabel(self, text="Aguardando seleção...", font=("Roboto", 13, "italic"))
        self.lbl_arquivos.pack(pady=5)

        self.textbox = ctk.CTkTextbox(self, width=750, height=300, font=("Consolas", 12))
        self.textbox.pack(pady=10, padx=20)
        
        self.progress_bar = ctk.CTkProgressBar(self, width=750)
        self.progress_bar.set(0)
        self.progress_bar.pack(pady=10)

        self.btn_iniciar = ctk.CTkButton(self, text="2. Iniciar Processamento", command=self.start_thread, 
                                          state="disabled", fg_color="#2c7d32", hover_color="#1e5622", height=45)
        self.btn_iniciar.pack(pady=20)

    def log_externo(self, erro):
        """Grava erro em arquivo físico para debug em outros PCs"""
        with open("debug_log.txt", "a", encoding="utf-8") as f:
            f.write(f"--- Erro em {pd.Timestamp.now()} ---\n{erro}\n\n")

    def verificar_driver(self):
        """Solução Hipótese 1: Verifica se o Driver ODBC 17 existe no Windows"""
        drivers = [d for d in pyodbc.drivers() if 'ODBC Driver 17' in d]
        if not drivers:
            msg = "ERRO: 'ODBC Driver 17 for SQL Server' não instalado neste PC."
            self.log(msg)
            self.log_externo(msg)
            messagebox.showerror("Erro de Dependência", msg)
            return False
        return True

    def log(self, mensagem):
        self.after(0, lambda: self._update_log(mensagem))

    def _update_log(self, mensagem):
        self.textbox.insert("end", f"> {mensagem}\n")
        self.textbox.see("end")

    def selecionar_arquivos(self):
        arquivos = filedialog.askopenfilenames(title="Selecione", filetypes=[("Excel files", "*.xlsx")])
        if arquivos:
            self.arquivos_selecionados = list(arquivos)
            self.lbl_arquivos.configure(text=f"{len(arquivos)} arquivos selecionados")
            self.btn_iniciar.configure(state="normal")
            self.log(f"Pronto para processar {len(arquivos)} arquivos.")

    def processar_tudo(self):
        # 1. Check de Driver antes de começar
        if not self.verificar_driver():
            return

        server, database, user, pwd = "xxx", "Logs_infobip", "xxx", "xxx"
        params = f"DRIVER={{ODBC Driver 17 for SQL Server}};SERVER={server};DATABASE={database};UID={user};PWD={pwd}"
        conn_str = f"mssql+pyodbc:///?odbc_connect={params}"
        
        try:
            engine = create_engine(conn_str, connect_args={'timeout': 10}) # Timeout para não travar infinitamente
            
            @event.listens_for(engine, "before_cursor_execute")
            def receive_before_cursor_execute(conn, cursor, statement, parameters, context, executemany):
                if executemany:
                    cursor.fast_executemany = True

            # Mapeamentos (Consolidados)
            map_logs_ok = {
                "Account Name": "AccountName", "Traffic Source": "TrafficSource", "Communication Name": "CommunicationName",
                "Communication Scheduled For": "CommunicationScheduledFor", "Communication Start Date": "CommunicationStartDate",
                "Communication Template": "CommunicationTemplate", "From": "From", "To": "To", "Message Id": "MessageId",
                "Send At": "SendAt", "Country Prefix": "CountryPrefix", "Country Name": "CountryName", "Network Name": "NetworkName",
                "Purchase Price": "PurchasePrice", "Status": "Status", "Reason": "Reason", "Action": "Action",
                "Error Group": "ErrorGroup", "Error Name": "ErrorName", "Done At": "DoneAt", "Text": "Text",
                "Messages Count": "MessagesCount", "Service Name": "ServiceName", "User Name": "UserName",
                "Seen At": "SeenAt", "Clicks": "Clicks", "Paired Message Id": "PairedMessageId", "Data Payload": "DataPayload",
                "Campaign Reference": "CampaignReference", "Application ID": "ApplicationID", "Entity ID": "EntityID",
                "Telefone_padronizado": "TelefonePadronizado", "CanalAtendimento": "CanalAtendimento",
                "Tipo Interacao": "TipoInteracao", "Send At Ajustado": "SendAtAjustado", "Data": "Data", "Hora": "Hora",
                "Arquivo_Origem": "Arquivo_Origem"
            }

            map_resumo = {
                "Telefone_padronizado": "TelefonePadronizado", "CanalAtendimento": "CanalAtendimento",
                "Tipo Interacao": "TipoInteracao", "Data Abertura": "DataAbertura", "Mensagens": "Mensagens",
                "Ultima_Mensagem": "UltimaMensagem", "Primeira_Mensagem": "PrimeiraMensagem"
            }

            sucessos, falhas = 0, []
            
            for i, caminho in enumerate(self.arquivos_selecionados):
                nome = os.path.basename(caminho)
                try:
                    self.log(f"Lendo: {nome}")
                    # Solução Hipótese 5: Evita erro se o arquivo estiver aberto no Excel
                    df = pd.read_excel(caminho, sheet_name="Data", engine='openpyxl')

                    # Limpeza e Origem
                    df = df[df["Text"].notna() & (df["Text"].astype(str).str.strip() != "")]
                    df["Arquivo_Origem"] = nome

                    # Tratamento Vetorizado
                    for col in ["Communication Scheduled For", "Communication Start Date", "Send At", "Done At", "Seen At"]:
                        if col in df.columns:
                            df[col] = pd.to_datetime(df[col], errors="coerce", dayfirst=True)

                    df["Telefone_padronizado"] = df.apply(lambda r: self.correcao_telefone(r["From"]) if r["Service Name"] == "WhatsApp Inbound" else self.correcao_telefone(r["To"]), axis=1)
                    df["CanalAtendimento"] = df.apply(lambda r: self.correcao_telefone(r["To"]) if r["Service Name"] == "WhatsApp Inbound" else self.correcao_telefone(r["From"]), axis=1)
                    df["Tipo Interacao"] = df.apply(self.definir_tipo_interacao, axis=1)

                    df["Send At Ajustado"] = df["Send At"] + timedelta(hours=4)
                    df["Data"] = df["Send At Ajustado"].dt.date
                    df["Hora"] = df["Send At Ajustado"].dt.time
                    
                    df_ok = df[df["Error Group"] == "No Errors"].copy()
                    
                    df_group = (df_ok.groupby(["Telefone_padronizado", "CanalAtendimento", "Tipo Interacao", "Data"])
                                .agg(Mensagens=("Send At", "count"), Ultima_Mensagem=("Send At", "max"), Primeira_Mensagem=("Send At", "min"))
                                .reset_index()).rename(columns={"Data": "Data Abertura"})

                    # Mapeamento e Inserção
                    df_ok_sql = df_ok.rename(columns=map_logs_ok)
                    cols_to_keep = [c for c in map_logs_ok.values() if c in df_ok_sql.columns]
                    df_ok_sql = df_ok_sql[cols_to_keep]

                    self.log(f"Subindo {len(df_ok_sql)} registros...")
                    df_ok_sql.to_sql("whatsapp_logs_ok", engine, if_exists="append", index=False, chunksize=1000)
                    
                    sucessos += 1
                    self.log(f"✓ {nome} concluído.")
                
                except Exception as e:
                    err_msg = f"Erro no arquivo {nome}: {str(e)}"
                    self.log(err_msg)
                    self.log_externo(err_msg)
                    falhas.append(nome)

                self.after(0, lambda v=(i+1)/len(self.arquivos_selecionados): self.progress_bar.set(v))

            self.after(0, lambda: self.finalizar(sucessos, falhas))

        except Exception as e:
            err_msg = f"ERRO DE CONEXÃO COM O BANCO: {str(e)}"
            self.log(err_msg)
            self.log_externo(err_msg)
            self.after(0, lambda: self.finalizar(sucessos, falhas))

    def correcao_telefone(self, numero):
        if pd.isna(numero): return None
        num_str = format(numero, 'f').split('.')[0] if isinstance(numero, float) else str(numero)
        return ''.join(filter(str.isdigit, num_str))

    def definir_tipo_interacao(self, row):
        service = str(row.get("Service Name", ""))
        text_content = str(row.get("Text", "")).upper()
        if service == "WhatsApp Inbound": return "Atendimento"
        if "MEDIA_TEMPLATE" in text_content or text_content.startswith("AUDIO - HTTP"): return "Bot"
        return "Disparo" if service == "WhatsApp Outbound" else "Atendimento"

    def start_thread(self):
        self.btn_iniciar.configure(state="disabled")
        self.btn_selecionar.configure(state="disabled")
        threading.Thread(target=self.processar_tudo, daemon=True).start()

    def finalizar(self, sucessos, falhas):
        self.btn_iniciar.configure(state="normal")
        self.btn_selecionar.configure(state="normal")
        messagebox.showinfo("Fim", f"Processados: {sucessos}\nFalhas: {len(falhas)}\nConsulte 'debug_log.txt' se houver erros.")

if __name__ == "__main__":
    app = App()
    app.mainloop()