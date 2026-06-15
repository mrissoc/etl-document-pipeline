# -*- coding: utf-8 -*-
"""
Created on Fri Dec  5 10:20:00 2025

@author: mrisso.ex
"""
from pathlib import Path
import os
import shutil
from ftplib import FTP
from office365.sharepoint.client_context import ClientContext
from office365.runtime.auth.client_credential import ClientCredential
import pandas as pd
import numbers
import datetime as dt
import time
from datetime import datetime
import openpyxl

cwd = Path(os.getcwd()) 

def actualizar_lista_scripts(identificador, status):
    
    ahora = datetime.now()
    
    fecha_str = ahora.strftime("%d/%m/%Y %H:%M:%S")
    # URL del sitio de SharePoint
    site_url = ""
    
    # Datos de la app registrada en Azure
    client_id = ""
    client_secret = ""
    
    # Autenticación
    credentials = ClientCredential(client_id, client_secret)
    ctx = ClientContext(site_url).with_credentials(credentials)
    
    #List name
    list_name = ""
    
    list_obj = ctx.web.lists.get_by_title(list_name)
    
    
    item = list_obj.get_item_by_id(identificador)  # Cambia 5 por el ID real
    ctx.load(item)
    ctx.execute_query()
    
    # Actualizar columnas
    item.set_property("EstadoEjecuci_x00f3_n", status)
    item.set_property("FechayHoradeEjecuci_x00f3_nReal", fecha_str)# Fecha actual
    item.set_property("Hora", fecha_str)# Fecha actual
    item.update()
    ctx.execute_query()

def enviar_correo_fracaso(e):

    import requests
    import base64
    from datetime import datetime, timedelta
    from dateutil.relativedelta import relativedelta
    
    # ==== CONFIGURACIÓN ====
    tenant_id = ""
    client_id = ""
    client_secret = ""
    
    # Buzón desde el cual se enviará el correo
    sender_email = ""
    
    # Obtener la fecha para adjuntar en el cuerpo del correo #
    hoy = datetime.today()
    
    
    # ==== Obtener token (client_credentials) ====
    def get_access_token():
        url = f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
        data = {
            "client_id": client_id,
            "scope": "https://graph.microsoft.com/.default",
            "client_secret": client_secret,
            "grant_type": "client_credentials"
        }
    
        response = requests.post(url, data=data)
        response.raise_for_status()
        return response.json()["access_token"]
    
    
    # ==== Convertir archivo a base64 ====
    def file_to_base64(path):
        with open(path, "rb") as f:
            return base64.b64encode(f.read()).decode("utf-8")
    
    
    # ==== Enviar correo con adjuntos, CC, BCC ====
    def send_email(access_token):
        url = f"https://graph.microsoft.com/v1.0/users/{sender_email}/sendMail"
    
        
    
        email_message = {
            "message": {
                "subject": f"",
                "body": {
                    "contentType": "HTML",
                    "content":   f"""
                <p>Estimados,</p>

                <p>
                Se informa que el Script Ejecución Carga Docs hacia Tableau se ha ejecutado de forma errónea el día {hoy},presentando el siguiente error {e}.
                </p>

                """
                },
                "toRecipients": [
                    {"emailAddress": {"address": ""}},
                    {"emailAddress": {"address": ""}},
                    {"emailAddress": {"address": ""}}
                ],
                "ccRecipients": [
                    {"emailAddress": {"address": ""}}
                ],
                "bccRecipients": [
                    {"emailAddress": {"address": ""}}
                ],
                "attachments": []
            },
            "saveToSentItems": "true"
        }
    
        headers = {
            "Authorization": f"Bearer {access_token}",
            "Content-Type": "application/json"
        }
    
        response = requests.post(url, headers=headers, json=email_message)
        response.raise_for_status()
    
        print("Correo enviado exitosamente")
        
    token = get_access_token()
    send_email(token) 
    
def enviar_correo_exito():

    import requests
    import base64
    from datetime import datetime, timedelta
    from dateutil.relativedelta import relativedelta
    
    # ==== CONFIGURACIÓN ====
    tenant_id = ""
    client_id = ""
    client_secret = ""
    
    # Buzón desde el cual se enviará el correo
    sender_email = ""
    
    # Obtener la fecha para adjuntar en el cuerpo del correo #
    hoy = datetime.today()
    
    
    # ==== Obtener token (client_credentials) ====
    def get_access_token():
        url = f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
        data = {
            "client_id": client_id,
            "scope": "https://graph.microsoft.com/.default",
            "client_secret": client_secret,
            "grant_type": "client_credentials"
        }
    
        response = requests.post(url, data=data)
        response.raise_for_status()
        return response.json()["access_token"]
    
    
    # ==== Convertir archivo a base64 ====
    def file_to_base64(path):
        with open(path, "rb") as f:
            return base64.b64encode(f.read()).decode("utf-8")
    
    
    # ==== Enviar correo con adjuntos, CC, BCC ====
    def send_email(access_token):
        url = f"https://graph.microsoft.com/v1.0/users/{sender_email}/sendMail"
    
        
    
        email_message = {
            "message": {
                "subject": f"",
                "body": {
                    "contentType": "HTML",
                    "content":   f"""
                <p>Estimados,</p>

                <p>
                Se informa que el Script Ejecución Carga Docs hacia Tableau se ha ejecutado de forma exitosa el día {hoy}.
                </p>

                """
                },
                "toRecipients": [
                    {"emailAddress": {"address": ""}},
                    {"emailAddress": {"address": ""}},
                    {"emailAddress": {"address": ""}}
                ],
                "ccRecipients": [
                    {"emailAddress": {"address": ""}}
                ],
                "bccRecipients": [
                    {"emailAddress": {"address": ""}}
                ],
                "attachments": []
            },
            "saveToSentItems": "true"
        }
    
        headers = {
            "Authorization": f"Bearer {access_token}",
            "Content-Type": "application/json"
        }
    
        response = requests.post(url, headers=headers, json=email_message)
        response.raise_for_status()
    
        print("Correo enviado exitosamente")
        
    token = get_access_token()
    send_email(token)  

def leer_archivos_multiples(relative_path, archivo_local_temp):
    print("Ejecutando tarea programada...")
     
    ##Parámetros para conectarme a SharePoint##
    
    site_url = ""
    client_id = ""
    client_secret = ""
    
    ##Autenticación de SharePoint
    
    credentials = ClientCredential(client_id, client_secret)
    ctx = ClientContext(site_url).with_credentials(credentials)
        
    # Ruta de carpeta compartida donde guardar el archivo
    carpeta_destino = r""
    #archivo_local_temp = "archivo_temporal.xlsx"
    file = ctx.web.get_file_by_server_relative_url(relative_path)
    with open(archivo_local_temp, 'wb') as f:
        file.download(f).execute_query()
    print("Archivo descargado desde SharePoint.")
        

def conexion_filezilla(local_file, ruta_filezilla, archivo_local_temp_2):
    # Configuración
    host = ""
    port = 21
    username = ""
    password = ""
    
    # Conectar
    ftp = FTP()
    ftp.connect(host, port)
    ftp.login(username, password)
    ftp.cwd(ruta_filezilla)
    
    
    
    with open(local_file, "rb") as f:
        print(f"Subiendo {archivo_local_temp_2}...")
        ftp.storbinary(f"STOR {archivo_local_temp_2}", f)

    ftp.quit()
    print("Transferencia completada.")

def copiar_pegar_valores_inversiones(ruta_in, sheet_in, ruta_out, sheet_out=None):
    """
    Emula Ctrl+C / Pegado especial -> Valores:
      - Lee una hoja de un .xlsx
      - Convierte fechas a su número serial de Excel
      - Escribe un nuevo .xlsx sólo con valores (fechas como números, sin formato)

    ruta_in  : archivo origen (.xlsx)
    sheet_in : nombre de la hoja origen
    ruta_out : archivo destino (.xlsx)
    sheet_out: nombre de la hoja destino (si None, usa el mismo nombre)
    """
    if sheet_out is None:
        sheet_out = sheet_in

    # 1) Leer hoja con pandas (que normalmente parsea fechas a datetime)
    df = pd.read_excel(ruta_in, sheet_name=sheet_in, engine="openpyxl")

    # 2) Detectar columnas de tipo fecha
    date_cols = df.select_dtypes(include=["datetime64[ns]", "datetime64[ns, UTC]"]).columns

    # 3) Convertir fechas a número serial de Excel
    #    Base de Excel: 1899-12-30
    origen_excel = pd.Timestamp("1899-12-30")

    

    df[""] = (df[""] - origen_excel) / pd.Timedelta(days=1)
    df[""] = pd.to_datetime(df[""], origin = "1899-12-30", unit = "D")
    df[""] = df[""].dt.strftime("%Y/%m/%d")
    
    df[""] = (df[""] - origen_excel) / pd.Timedelta(days=1)
    df[""] = pd.to_datetime(df[""], origin = "1899-12-30", unit = "D")
    df[""] = df[""].dt.strftime("%Y/%m/%d")
    
    df[""] = (df[""] - origen_excel) / pd.Timedelta(days=1)
    df[""] = pd.to_datetime(df[""], origin = "1899-12-30", unit = "D")
    df[""] = df[""].dt.strftime("%Y/%m/%d")
    
    
    df.to_excel(ruta_out, sheet_name=sheet_out, index=False, engine="openpyxl")
    print(f"Archivo creado (solo valores, fechas como números) en: {ruta_out}")
    
    
def copiar_pegar_valores_backcaja(ruta_in, sheet_in, ruta_out, sheet_out=None):
    
    if sheet_out is None:
        sheet_out = sheet_in

    # 1) Leer la hoja usando openpyxl con data_only=True
    #    => trae el RESULTADO de la fórmula, no la fórmula
    wb = openpyxl.load_workbook(ruta_in, data_only=True)
    ws = wb[sheet_in]

    # Pasar la hoja a una lista de filas (primera fila = encabezados)
    data = list(ws.iter_rows(values_only=True))
    encabezados = data[0]
    filas = data[1:]
    
  

    # Crear DataFrame a partir de esos valores
    df = pd.DataFrame(filas, columns=encabezados)

    origen_excel = pd.Timestamp("1899-12-30")
    
    def limpiar_timestamp(x):
        # Caso: NaT o NaN → devolver tal cual
        if pd.isna(x):
            return x
    
        # Caso datetime/timestamp
        if isinstance(x, (pd.Timestamp, dt.datetime)):
            if x.hour == 0 and x.minute == 0 and x.second == 0:
                return x.strftime("%d-%m-%Y")   # sin hora
            else:
                return x.strftime("%d-%m-%Y %H:%M:%S")  # con hora
    
        # Si no es fecha, lo devolvemos igual
        return x

    # ---------- NUEVO: normalizador de fechas SUAVE ----------
    def es_string_fecha_corta(s: str) -> bool:
        s = s.strip()
        if len(s) != 10:
            return False
        # Formatos tipo dd-mm-aaaa o dd/mm/aaaa
        if s[2] in "-/" and s[5] in "-/" and s[:2].isdigit() and s[3:5].isdigit() and s[6:].isdigit():
            return True
        return False

    def normalizar_fecha(x):
        """
        Intenta convertir a datetime, pero si no puede, deja el valor tal cual.
        Así evitamos que algo se vuelva NaT (y luego celda vacía).
        """
        if pd.isna(x):
            return x

        if isinstance(x, (dt.datetime, dt.date, pd.Timestamp)):
            return pd.Timestamp(x)

        if isinstance(x, str):
            s = x.strip()
            if not s:
                return s

            # Probamos algunos formatos comunes
            for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%Y/%m/%d"):
                try:
                    return dt.datetime.strptime(s, fmt)
                except ValueError:
                    continue

            # Si no se pudo interpretar, devolvemos el string original
            return s

        # Otro tipo de dato, lo dejamos igual
        return x

    # 2) Detectar columnas que parecen ser de fecha y normalizarlas sin perder información
    for col in df.columns:
        serie = df[col]
        es_fecha = False

        for v in serie:
            if pd.isna(v):
                continue
            if isinstance(v, (dt.datetime, dt.date, pd.Timestamp)):
                es_fecha = True
                break
            if isinstance(v, str) and es_string_fecha_corta(v):
                es_fecha = True
                break

        if es_fecha:
            df[col] = df[col].apply(normalizar_fecha)

    # 3) Arreglar específicamente las columnas AK, AJ y G

    def excel_col_to_index(col):
        col = col.upper()
        n = 0
        for ch in col:
            n = n * 26 + (ord(ch) - ord("A") + 1)
        return n - 1

    idx_ak = excel_col_to_index("")
    idx_aj = excel_col_to_index("")
    idx_g  = excel_col_to_index("")

    col_ak = df.columns[idx_ak]
    col_aj = df.columns[idx_aj]
    col_g  = df.columns[idx_g]

    def arreglar_col(x):
        #  Primero: si es NaN / NaT, lo dejamos tal cual (celda vacía en Excel)
        if pd.isna(x):
            return x  # si prefieres vacío string: return ""

        # Caso datetime (por si quedara alguna)
        if isinstance(x, (pd.Timestamp, dt.datetime, dt.date)):
            if pd.Timestamp(x) < origen_excel:
                # tiempo "negativo" -> lo dejamos en 00:00:00
                return "00:00:00"
            else:
                # tiempo normal -> lo dejamos como HH:MM:SS
                return pd.Timestamp(x).strftime("%H:%M:%S")

        # Caso numérico (fracción de día estilo Excel)
        if isinstance(x, numbers.Number):
            if x < 0:
                return "00:00:00"
            segundos = int(round(float(x) * 86400))
            h = segundos // 3600 % 24
            m = segundos % 3600 // 60
            s = segundos % 60
            return f"{h:02d}:{m:02d}:{s:02d}"

        # Caso string
        if isinstance(x, str):
            s = x.strip()
            if not s:
                return s

            # Si ya viene como "HH:MM:SS", lo dejamos igual
            if len(s) == 8 and s[2] == ":" and s[5] == ":":
                return s

            # Intentamos interpretarlo como número (por si viene "0,5" o "0.5")
            try:
                v = float(s.replace(",", "."))
                if v < 0:
                    return "00:00:00"
                segundos = int(round(v * 86400))
                h = segundos // 3600 % 24
                m = segundos % 3600 // 60
                s2 = segundos % 60
                return f"{h:02d}:{m:02d}:{s2:02d}"
            except ValueError:
                # No es número, lo dejamos tal cual
                return s

        # Cualquier otro tipo, se deja igual
        return x
    
    def arreglar_col_G(x):
        if pd.isna(x):
            return x

        if isinstance(x, (pd.Timestamp, dt.datetime, dt.date)):
            if pd.Timestamp(x) < origen_excel:
                return ""
            else:
                return x

        if isinstance(x, numbers.Number):
            if x < 0:
                return ""
            return x

        if isinstance(x, str):
            s = x.strip()
            if not s:
                return s
            try:
                v = float(s.replace(",", "."))
                if v < 0:
                    return ""
            except ValueError:
                pass
            return s

        return x

    df[col_ak] = df[col_ak].apply(arreglar_col)
    df[col_aj] = df[col_aj].apply(arreglar_col)
    df[col_g]  = df[col_g].apply(arreglar_col_G)
    df = df.applymap(limpiar_timestamp)

    # 4) Guardar resultado con formato de fecha correcto
    with pd.ExcelWriter(
        ruta_out,
        engine="openpyxl",
        date_format="dd-mm-yyyy",
        datetime_format="dd-mm-yyyy HH:MM:SS"
    ) as writer:
        df.to_excel(writer, sheet_name=sheet_out, index=False)

    print(f"Archivo creado en: {ruta_out}")
    



# --- CONFIGURACIÓN DE REINTENTOS ---
MAX_RETRIES = 3 
RETRY_DELAY = 60 # Segundos de espera entre intentos
success = False
attempts = 0
# -----------------------------------

if __name__ == "__main__":
    
    while attempts < MAX_RETRIES and not success:
        
        try:
            
            lista_path = ["", "", "", "", "", "", ""]
            
            archivo_local_temp = ["", "", "", "", "", "", "", "", ""]
            
            for i in range(len(lista_path)):
                leer_archivos_multiples(lista_path[i], archivo_local_temp[i])
                print("se ejecutó", i)#Esta descarga deja los archivos en la carpeta de ejecución del Script
                
            ruta_origen = [cwd / archivo_local_temp[0], cwd / archivo_local_temp[1] , cwd / archivo_local_temp[2], cwd / archivo_local_temp[3], cwd / archivo_local_temp[4], cwd / archivo_local_temp[5], cwd / archivo_local_temp[6], cwd / archivo_local_temp[7], cwd / archivo_local_temp[8]]
            
            ruta_destino = [r"", r"", r"", r"", r"", r"", r"", r"", r""]
            nombre_xlsx_out_valores = ["", ""]
            ruta_out_valores = [cwd / nombre_xlsx_out_valores[0], cwd / nombre_xlsx_out_valores[1]]
            ##########Aquí va la lógica de convertir las respectivas hojas Inversiones y Captura a valores############
            
            copiar_pegar_valores_backcaja(ruta_origen[1], "", ruta_out_valores[1], sheet_out="")
            
            copiar_pegar_valores_inversiones(ruta_origen[0], "", ruta_out_valores[0], sheet_out="")
            
                
            #Movemos desde mi carpeta local a carpeta compartida
            for i in range(len(ruta_origen)):
                
                shutil.move(ruta_origen[i], ruta_destino[i])
                print("Se movió a la carpeta compartida", i)
                
            ruta_filezilla = ["", "", "", "", "", "", "", "", ""]
            
            for j in range(len(archivo_local_temp)):
                
                conexion_filezilla(ruta_destino[j], ruta_filezilla[j], archivo_local_temp[j])
                
                print(f"Se subió el {archivo_local_temp[j]} a FileZilla")
                
            enviar_correo_exito()
            identificador = None
            status = "OK"
            actualizar_lista_scripts(identificador, status)
            success = True
            print("Se ejecutó correctamente")
                
            
                
        except Exception as e:
            
             attempts += 1
             
             if attempts < MAX_RETRIES:
                 time.sleep(RETRY_DELAY)
                 print(f"intentado el intento, {attempts}")
                 
             
             
             else:
             
                 
                 enviar_correo_fracaso(e)
                 identificador = None
                 status = "ERROR"
                 actualizar_lista_scripts(identificador, status)
                 print("Hubo un error en la ejecución")
            
            
            
            
            
        
            
            
            
            
            