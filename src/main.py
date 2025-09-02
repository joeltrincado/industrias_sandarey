import flet as ft
import pandas as pd
import os
import qrcode
import win32print
from PIL import Image
import io
import base64
from fpdf import FPDF
import datetime
import json


# Ruta donde se guardará la configuración de la impresora
config_path = "printer_config.json"

def load_printer_config():
    """Carga la configuración de la impresora desde el archivo JSON"""
    if os.path.exists(config_path):
        try:
            with open(config_path, "r", encoding="utf-8") as f:
                config_data = json.load(f)
                return config_data.get("selected_printer", None), config_data.get("selected_printer_ticket", None)
        except Exception as e:
            print(f"Error al cargar la configuración de impresoras: {e}")
    return None, None

def save_printer_config(selected_printer, selected_printer_ticket):
    """Guarda la configuración de las impresoras en un archivo JSON"""
    config_data = {
        "selected_printer": selected_printer,
        "selected_printer_ticket": selected_printer_ticket
    }
    try:
        with open(config_path, "w", encoding="utf-8") as f:
            json.dump(config_data, f, ensure_ascii=False, indent=4)
    except Exception as e:
        print(f"Error al guardar la configuración de impresoras: {e}")

def main(page: ft.Page):

    # Cargar la impresora configurada al inicio
    selected_printer, selected_printer_ticket = load_printer_config()
    
    # Si no hay impresora configurada, tomar la predeterminada del sistema
    if not selected_printer:
        selected_printer = win32print.GetDefaultPrinter()

    if not selected_printer_ticket:
        selected_printer_ticket = win32print.GetDefaultPrinter()

    text = ft.Text("Seleccione un archivo", selectable=True, size=70, expand=True, text_align=ft.TextAlign.CENTER)
    table_container = ft.Container(expand=True, content=text, )
    current_file_path = None
    df = None
    selected_column = None
    used_columns = set()
    oc = ft.TextField(label="Órden de compra", expand=True, value="")

    fixed_columns = ["UPC", "ITEM", "MODELO", "GENERO", "TALLA", "COLOR"]

    alert = ft.AlertDialog(
        actions=[ft.TextButton("Cerrar", on_click=lambda e: close_alert())],
        on_dismiss=lambda e: close_alert(),
        shape=ft.RoundedRectangleBorder(radius=5)
    )
    alert.open = False

    def pick_file_result(e: ft.FilePickerResultEvent):
        nonlocal current_file_path, df, used_columns
        if e.files:
            current_file_path = e.files[0].path
            file_extension = os.path.splitext(current_file_path)[1].lower()

            try:
                if file_extension == ".xlsx":
                    df = pd.read_excel(current_file_path)
                elif file_extension == ".csv":
                    df = pd.read_csv(current_file_path)
                else:
                    show_alert("Error", "Formato de archivo no soportado.")
                    return

                df = df.fillna("-")
                if "UPC" in df.columns:
                    df["UPC"] = df["UPC"].astype(str).str.replace(".0", "", regex=False)
                used_columns = set()

            except Exception as ex:
                show_alert("Error al abrir el archivo", str(ex))
                return

            show_column_selection()

            select_button.text = "Eliminar archivo"
            select_button.on_click = eliminar_archivo
            select_button.bgcolor = ft.Colors.RED_700
            page.update()

    def show_column_selection():
        nonlocal selected_column, oc
        columns = [col for col in df.columns if col not in fixed_columns]
        column_checkboxes = {}

        def on_checkbox_change(e, col_name):
            nonlocal selected_column
            for name, cb in column_checkboxes.items():
                cb.value = (name == col_name)
            selected_column = col_name
            page.update()

        def confirm_selection(e):
            if selected_column and oc.value.strip() != "":
                oc.error_text = ""
                oc.border_color = ft.colors.BLACK54
                page.update()
                rebuild_table()
                close_alert()
            else:
                oc.error_text = "Campo obligatorio"
                page.update()
                #show_alert("Aviso", "Selecciona una columna antes de continuar.")

        for col in columns:
            cb = ft.Checkbox(
                label=col,
                value=False,
                disabled=col in used_columns,
                on_change=lambda e, name=col: on_checkbox_change(e, name)
            )
            column_checkboxes[col] = cb
        
        alert.title = ft.Text("Selecciona una tienda")
        alert.content = ft.Column([
            ft.Row([oc], alignment="center"),
            ft.Column(list(column_checkboxes.values()), scroll="auto", height=300, width=400),
            ft.Divider(),
            ft.ElevatedButton("Confirmar", on_click=confirm_selection,
                              style=ft.ButtonStyle(shape=ft.RoundedRectangleBorder(radius=5)), width=250, color=ft.colors.BLUE)
        ], tight=True, alignment="center", horizontal_alignment="center")
        alert.open = True
        page.update()

    def show_alert(title, message):
        alert.title = ft.Text(title)
        alert.content = ft.Text(message)
        alert.open = True
        page.update()

    def close_alert():
        alert.open = False
        if df is None:
            btn_loading.visible = False
        else:
            btn_loading.visible = True
        page.update()

    def rebuild_table():
        if df is None or selected_column is None:
            return

        table_rows = []
        headers = [ft.DataColumn(ft.Text(col, expand=True)) for col in fixed_columns + [selected_column]]

        for i, row in df.iloc[:-1].iterrows():
            column_value = row[selected_column]
            if str(column_value).strip() == "" or str(column_value).strip() == "-" or pd.isna(column_value):
                continue

            cells = [ft.DataCell(ft.Text(str(row.get(col, "-")), expand=True)) for col in fixed_columns]
            cells.append(ft.DataCell(ft.Text(str(column_value), expand=True)))
            table_rows.append(ft.DataRow(cells=cells))

        table_container.content = ft.Container(
            content=ft.DataTable(
                columns=headers,
                rows=table_rows,
                heading_row_color=ft.colors.GREY_400,
                expand=True
            ),
            expand=True,
            bgcolor=ft.colors.WHITE,
            padding=10
        )
        page.update()

    
    # Definir función que crea un PDF con los datos del lote
    def crear_pdf_etiqueta(piezas_text, cedis_text, qr_text, cantidad_codigos, etiqueta_num, total_etiquetas, orden_compra, batch):
        pdf = FPDF()
        pdf.add_page()
        
        # Título
        pdf.set_font("Arial", 'B', 14)
        pdf.cell(0, 10, "Etiqueta de Lote - Sandarey", ln=True, align="C")

        # Información general
        pdf.set_font("Arial", '', 12)
        pdf.ln(5)
        pdf.cell(0, 10, f"Órden de compra: {orden_compra}", ln=True)
        pdf.cell(0, 10, f"Tienda: {cedis_text}", ln=True)
        pdf.cell(0, 10, f"Piezas: {piezas_text}  |  Códigos: {cantidad_codigos}", ln=True)
        pdf.cell(0, 10, f"Etiqueta {etiqueta_num} de {total_etiquetas}", ln=True)

        # ---- Procesar QR para extraer piezas por UPC ----
        qr_lines = qr_text.strip().split("\n")
        piezas_dict = {}
        for i in range(0, len(qr_lines), 2):
            upc = str(qr_lines[i]).strip()  # <-- asegúrate del largo si aplica
            piezas = int(qr_lines[i+1]) if i+1 < len(qr_lines) and qr_lines[i+1].isdigit() else 0
            piezas_dict[upc] = piezas

        # ---- Tabla de productos ----
        pdf.set_font("Arial", 'B', 10)
        pdf.ln(5)
        pdf.cell(0, 10, "Detalle del lote:", ln=True)

        headers = ["UPC", "ITEM", "GENERO", "TALLA", "COLOR", "PIEZAS"]
        col_widths = [30, 50, 30, 20, 25, 20]

        # Encabezados
        pdf.set_font("Arial", 'B', 9)
        pdf.set_fill_color(200, 200, 200)
        for i, h in enumerate(headers):
            pdf.cell(col_widths[i], 8, h, border=1, fill=True)
        pdf.ln()

        # Filas de la tabla
        pdf.set_font("Arial", '', 9)
        for row in batch:
            upc_raw = row.get("UPC", "-")
            upc = str(upc_raw).strip()
            piezas = piezas_dict[upc]
            values = [
                str(upc_raw),
                str(row.get("ITEM", "-")),
                str(row.get("GENERO", "-")),
                str(row.get("TALLA", "-")),
                str(row.get("COLOR", "-")),
                str(piezas)
            ]
            for i, val in enumerate(values):
                pdf.cell(col_widths[i], 8, val, border=1)
            pdf.ln()

        # Guardar el archivo
        safe_tienda = str(cedis_text).replace(" ", "_").replace("/", "_")
        safe_orden = str(orden_compra).replace(" ", "_").replace("/", "_")
        folder = f"Orden {safe_orden} {datetime.datetime.now().strftime('%Y-%m-%d')}"
        os.makedirs(folder, exist_ok=True)
        filename = f"etiqueta_{etiqueta_num}_de_{total_etiquetas}_tienda_{safe_tienda}_orden_{safe_orden}.pdf"
        output_path = os.path.join(folder, filename)
        pdf.output(output_path)
        return output_path

    #GENERAR TICKET
    def print_ticket(piezas_text, cedis_text, qr_text, cantidad_codigos, etiqueta_num, total_etiquetas, orden_compra, batch):
        nonlocal selected_printer_ticket

        # Obtener piezas por UPC
        qr_lines = qr_text.strip().split("\n")
        piezas_dict = {}
        for i in range(0, len(qr_lines), 2):
            upc = str(qr_lines[i]).strip()
            piezas = int(qr_lines[i + 1]) if i + 1 < len(qr_lines) and qr_lines[i + 1].isdigit() else 0
            piezas_dict[upc] = piezas

        # Parámetros base
        base_height = 400  # altura base en dots para el encabezado
        line_height = 35   # altura por fila de producto
        total_lines = len(batch)
        label_length = base_height + (line_height * total_lines)

        # Construcción dinámica de filas de productos
        producto_lines = ""
        y_start = base_height - 5  # y inicial para la tabla de productos

        for row in batch:
            upc = str(row.get("UPC", "-"))[:13].strip()
            gen = str(row.get("GENERO", "-"))[:1]
            talla = str(row.get("TALLA", "-"))[:2]
            color = str(row.get("COLOR", "-"))
            piezas = str(piezas_dict.get(upc, "0"))
            modelo = str(row.get("MODELO", "-"))[:10]  # Modelo con un máximo de 10 caracteres

            producto_lines += f"""
                ^FT20,{y_start-5}^A0N,18,18^FH\\^CI28^FD{upc}^FS^CI27
                ^FT200,{y_start - 5}^A0N,18,18^FH\\^CI28^FD{gen}^FS^CI27
                ^FT260,{y_start - 5}^A0N,18,18^FH\\^CI28^FD{talla}^FS^CI27
                ^FT330,{y_start - 5}^A0N,18,18^FH\\^CI28^FD{color}^FS^CI27
                ^FT420,{y_start - 5}^A0N,18,18^FH\\^CI28^FD{modelo}^FS^CI27
                ^FT520,{y_start - 5}^A0N,18,18^FH\\^CI28^FD{piezas}^FS^CI27
                """
            y_start += line_height

        # Plantilla final ZPL
        zpl = f"""^XA
            ^MMT
            ^PW609
            ^LL{str(label_length) if label_length > 600 else "600"}
            ^LS0
            ^CI27
            ^PR4
            ~SD20
            ^MD0

            ^FT20,135^A0N,28,28^FH\\^CI28^FDIndustrias Sandarey S.A de C.V^FS^CI27
            ^FT20,172^A0N,28,28^FH\\^CI28^FDOrden: {orden_compra}^FS^CI27
            ^FT20,208^A0N,28,28^FH\\^CI28^FDTienda: {cedis_text}^FS^CI27
            ^FT20,244^A0N,28,28^FH\\^CI28^FDPiezas: {piezas_text}  Códigos: {cantidad_codigos}^FS^CI27
            ^FT20,280^A0N,28,28^FH\\^CI28^FDEtiqueta {etiqueta_num} de {total_etiquetas}^FS^CI27

            ^FT20,339^A0N,18,18^FH\\^CI28^FDUPC^FS^CI27
            ^FT200,339^A0N,18,18^FH\\^CI28^FDGen^FS^CI27
            ^FT260,339^A0N,18,18^FH\\^CI28^FDTalla^FS^CI27
            ^FT330,339^A0N,18,18^FH\\^CI28^FDColor^FS^CI27
            ^FT420,339^A0N,18,18^FH\\^CI28^FDModelo^FS^CI27
            ^FT520,339^A0N,18,18^FH\\^CI28^FDPzas^FS^CI27

            ^FO11,349^GFA,49,304,76,:Z64:eJzj4KAWYGCQoRaQYGCwoRawYGAQoBpgYAAAAPcgWQ==:C91B
            {producto_lines}
            ^PQ1,0,1,Y
            ^XZ"""

        # Enviar a impresora
        if selected_printer_ticket:
            try:
                printer_handle = win32print.OpenPrinter(selected_printer_ticket)
                job = win32print.StartDocPrinter(printer_handle, 1, ("Ticket Lote", None, "RAW"))
                win32print.StartPagePrinter(printer_handle)
                win32print.WritePrinter(printer_handle, zpl.encode("utf-8"))
                win32print.EndPagePrinter(printer_handle)
                win32print.EndDocPrinter(printer_handle)
                win32print.ClosePrinter(printer_handle)
            except Exception as e:
                print("Error al imprimir el ticket:", e)



    def generate_qr_image(data, target_size=315):
        qr = qrcode.QRCode(
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=1,
        border=0
        )
        qr.add_data(data)
        qr.make(fit=True)
        img = qr.make_image(fill_color="black", back_color="white").convert("1")

        # Redimensionar la imagen al tamaño deseado (315x315 píxeles ~ 4 cm en impresora de 203dpi)
        fixed_img = img.resize((target_size, target_size), Image.NEAREST)
        return fixed_img
    
    #generar qr en formato base64
    def generate_qr_base64(data):
        qr = qrcode.QRCode(
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=5,
        border=0
        )
        qr.add_data(data)
        qr.make(fit=True)
        img = qr.make_image(fill_color="black", back_color="white").convert("1")
        buffered = io.BytesIO()
        img.save(buffered, format="PNG")
        img_str = base64.b64encode(buffered.getvalue()).decode("utf-8")
        return img_str
    
    def convert_image_to_zpl(image):
        width, height = image.size
        bytes_per_row = (width + 7) // 8
        total_bytes = bytes_per_row * height

        bitmap = image.tobytes()

        zpl_data = ""
        for y in range(height):
            row = ""
            for x in range(bytes_per_row):
                byte = 0
                for b in range(8):
                    pixel_x = x * 8 + b
                    if pixel_x < width:
                        pixel = image.getpixel((pixel_x, y))
                        if pixel == 0:  # negro
                            byte |= 1 << (7 - b)
                row += f"{byte:02X}"
            zpl_data += row + "\n"

        zpl = f"^FO470,30\n^GFA,{total_bytes},{total_bytes},{bytes_per_row},\n{zpl_data}^FS"
        return zpl

    def send_to_printer_zpl(piezas_text, cedis_text, qr_text, cantidad_codigos, etiqueta_num, total_etiquetas, batches=None, tag=None):
        bar = "\\"
        if tag is None or tag == 0:
            image_qr = generate_qr_image(qr_text)
            qr_zpl = convert_image_to_zpl(image_qr)
            zpl = f"""
            ^XA
            ~TA000
            ~JSN
            ^LT0
            ^MNW
            ^MTT
            ^PON
            ^PMN
            ^LH0,0
            ^JMA
            ^PR6,6
            ~SD15
            ^JUS
            ^LRN
            ^CI27
            ^PA0,1,1,0
            ^XZ
            ^XA
            ^MMT
            ^PW815
            ^LL406
            ^LS0
            ^FT30,61^A0N,28,28^FB350,1,7,L^FH{bar}^CI28^FDINDUSTRIA SANDAREY S.A^FS^CI27
            ^FT30,96^A0N,28,28^FB247,1,7,L^FH{bar}^CI28^FDDE C.V^FS^CI27
            ^FT30,140^A0N,28,28^FB240,1,7,L^FH{bar}^CI28^FDCEDIS: 7493^FS^CI27
            {qr_zpl}
            ^FT30,280^A0N,28,28^FB300,1,7,L^FH{bar}^CI28^FDOrden: {oc.value}^FS^CI27
            ^FT30,325^A0N,28,28^FB300,1,7,L^FH{bar}^CI28^FDTienda: {cedis_text}^FS^CI27
            ^FT30,235^A0N,28,28^FB369,1,7,L^FH{bar}^CI28^FDCódigos: {cantidad_codigos} / Piezas: {int(piezas_text)}^FS^CI27
            ^FT30,377^A0N,28,28^FB150,1,7,L^FH{bar}^CI28^FD{etiqueta_num} de {total_etiquetas}^FS^CI27
            ^BY2,3,43^FT250,350
            ^BCN,,Y,N
            ^FD{cedis_text}^FS
            ^PQ1,0,1,Y
            ^XZ
            """
            # ^FT440,{y}^BQN,2,{size}
            # ^FH{bar}^FDMA,{qr_text}^FS  

            printer_name = selected_printer
            printer_handle = win32print.OpenPrinter(printer_name)
            job = win32print.StartDocPrinter(printer_handle, 1, ("QR Etiqueta", None, "RAW"))
            win32print.StartPagePrinter(printer_handle)
            win32print.WritePrinter(printer_handle, zpl.encode('utf-8'))
            win32print.EndPagePrinter(printer_handle)
            win32print.EndDocPrinter(printer_handle)
            win32print.ClosePrinter(printer_handle)
        else:
            for row in batches:
                zpl_100x40 = f"""
                    ^XA
                    ~TA000
                    ~JSN
                    ^LT0
                    ^MNW
                    ^MTT
                    ^PON
                    ^PMN
                    ^LH0,0
                    ^JMA
                    ^PR6,6
                    ~SD15
                    ^JUS
                    ^LRN
                    ^CI27
                    ^PA0,1,1,0
                    ^XZ
                    ^XA
                    ^MMT
                    ^PW799
                    ^LL304
                    ^LS0
                    ^FT33,43^A0N,25,25^FH{bar}^CI28^FDTIENDA:^FS^CI27
                    ^FT33,84^A0N,25,25^FH{bar}^CI28^FDESTILO/MODELO:^FS^CI27
                    ^FT33,117^A0N,25,25^FH{bar}^CI28^FDCOLOR:^FS^CI27
                    ^FT33,287^A0N,25,25^FH{bar}^CI28^FDTALLA: {str(row["TALLA"])[:2]}^FS^CI27
                    ^FT461,286^A0N,28,28^FH{bar}^CI28^FDTOTAL:^FS^CI27
                    ^FT722,290^A0N,28,28^FH{bar}^CI28^FDRFID^FS^CI27
                    ^BY4,2,60^FT71,200^BEN,,Y,N
                    ^FH{bar}^FD{row["UPC"]}^FS
                    ^BY2,3,46^FT546,71^BCN,,Y,N
                    ^FD{cedis_text}^FS
                    ^BY2,3,48^FT551,165^BCN,,Y,N
                    ^FD{row[cedis_text]}^FS
                    ^FT546,286^A0N,45,46^FH{bar}^CI28^FD{row[cedis_text]}^FS^CI27
                    ^FT258,121^A0N,39,38^FH{bar}^CI28^FD{row["COLOR"]}^FS^CI27
                    ^FT258,82^A0N,39,38^FH{bar}^CI28^FD{row["MODELO"]}^FS^CI27
                    ^FT258,43^A0N,39,71^FH{bar}^CI28^FD{cedis_text}^FS^CI27
                    ^PQ1,1,1,Y
                    ^XZ
                """

                printer_name = selected_printer
                printer_handle = win32print.OpenPrinter(printer_name)
                job = win32print.StartDocPrinter(printer_handle, 1, ("QR Etiqueta", None, "RAW"))
                win32print.StartPagePrinter(printer_handle)
                win32print.WritePrinter(printer_handle, zpl_100x40.encode('utf-8'))
                win32print.EndPagePrinter(printer_handle)
                win32print.EndDocPrinter(printer_handle)
                win32print.ClosePrinter(printer_handle)

    def open_qr_dialog(e, tag=None):
        nonlocal selected_column
        if df is None or selected_column is None:
            show_alert("Aviso", "Primero selecciona una columna y carga el archivo.")
            return

        raw_rows = []
        for i, row in df.iloc[:-1].iterrows():
            value = row[selected_column]
            if str(value).strip() and str(value).strip() != "-":
                try:
                    piezas = int(value)
                    if piezas > 0:
                        # Dividir si una sola fila tiene más de 40 piezas
                        while piezas > 0:
                            sub_row = row.copy()
                            piezas_lote = min(40, piezas)
                            sub_row[selected_column] = piezas_lote
                            raw_rows.append(sub_row)
                            piezas -= piezas_lote
                except:
                    continue

        MAX_FILAS = 10
        MAX_PIEZAS = 40
        batches = []
        current_batch = []
        current_sum = 0

        for row in raw_rows:
            piezas = int(row[selected_column])

            if len(current_batch) >= MAX_FILAS or (current_sum + piezas) > MAX_PIEZAS:
                # guardar lote actual
                batches.append((current_batch, current_sum))
                current_batch = []
                current_sum = 0

            current_batch.append(row)
            current_sum += piezas

        # Añadir el último lote si hay contenido
        if current_batch:
            batches.append((current_batch, current_sum))

        # Mostrar cuántas etiquetas se imprimirán
        page.open(ft.SnackBar(ft.Text(f"Se imprimirán {len(batches)} etiquetas.")))
        page.update()

        total_etiquetas = len(batches)
        for idx, (batch, suma_piezas) in enumerate(batches):
            qr_text = ""
            for row in batch:
                upc = convertir_si_es_numero(row["UPC"])
                val = convertir_si_es_numero(row[selected_column])
                qr_text += f"{upc}\n{val}\n"

            etiqueta_num = idx + 1

            crear_pdf_etiqueta(
                piezas_text=suma_piezas,
                cedis_text=selected_column,
                qr_text=qr_text.strip(),
                cantidad_codigos=len(batch),
                etiqueta_num=etiqueta_num,
                total_etiquetas=total_etiquetas,
                orden_compra=oc.value,
                batch=batch
            )
            if tag == 0:
                print_ticket( piezas_text=suma_piezas,
                cedis_text=selected_column,
                qr_text=qr_text.strip(),
                cantidad_codigos=len(batch),
                etiqueta_num=etiqueta_num,
                total_etiquetas=total_etiquetas,
                orden_compra=oc.value,
                batch=batch)
                
            send_to_printer_zpl(suma_piezas, selected_column, qr_text.strip(), len(batch), etiqueta_num, total_etiquetas, batches=batch, tag=tag)

        used_columns.add(selected_column)
        selected_column = None
        show_column_selection()

    def convertir_si_es_numero(valor):
        try:
            return int(valor)
        except (ValueError, TypeError):
            return valor


    def select_file(e):
        file_picker.pick_files(
            allow_multiple=False,
            allowed_extensions=["xlsx", "csv"]
        )

    def eliminar_archivo(e):
        nonlocal current_file_path, df, selected_column, used_columns
        current_file_path = None
        df = None
        oc.value = ""
        selected_column = None
        used_columns = set()
        table_container.content = text
        btn_loading.visible = False
        select_button.text = "Seleccionar archivo"
        select_button.bgcolor = ft.Colors.BLUE_700
        select_button.on_click = select_file
        page.update()

    def show_support_dialog(e):
        image = generate_qr_base64("https://wa.me/3319406154")
        alert.content = ft.Column([ft.Text(value="""
TÉRMINOS Y CONDICIONES DE USO DEL SOFTWARE
 El presente software ha sido desarrollado exclusivamente para uso interno de la empresa cliente
 Sandarey, conforme al objetivo de agilizar la logística de empaque y etiquetado mediante
 generación de etiquetas con código QR a partir de archivos de órdenes de compra (.xlsx o .csv).
 El sistema permite seleccionar tiendas, procesar información por lotes, generar QR dinámicamente
 y enviar etiquetas a una impresora térmica configurada.
 Cualquier modificación fuera del alcance previamente acordado requerirá una cotización adicional.
 El cliente se compromete a proporcionar la información necesaria para el desarrollo del sistema.
                                
 SOPORTE TÉCNICO
 El soporte técnico está incluido exclusivamente para fallos funcionales del sistema.
 Política de soporte:- Se considera fallo funcional cualquier error que impida el correcto funcionamiento del sistema bajo
 condiciones normales.- El soporte se brindará a través del contacto directo vía WhatsApp (ver código QR).- No se incluye en el soporte gratuito: cambios estéticos, ajustes por mal uso o nuevos
 requerimientos.
 En caso de requerir soporte extendido o fuera de lo establecido, se emitirá una propuesta técnica y
 económica.
                                
 POLÍTICA DE ACTUALIZACIONES
 Toda solicitud de nuevas funcionalidades, como agregar información, generar nuevos campos o
modificar la lógica del sistema, será considerada una actualización.
 Dichas solicitudes estarán sujetas a análisis técnico y presupuestal, y tendrán un costo adicional
 que deberá ser aprobado por el cliente antes de su implementación.
                                """),
    ft.Divider(),
    ft.Text(value="CÓDIGO QR DE SOPORTE"),
    ft.Image(src_base64=image)], scroll="auto")
        alert.open = True
        alert.actions = [ft.TextButton("Cerrar", on_click=lambda e: close_alert())]
        page.update()


    btn_loading = ft.ElevatedButton("Seleccionar tienda", on_click=lambda e: show_column_selection(), width=200, style=ft.ButtonStyle(shape=ft.RoundedRectangleBorder(radius=5)))
    btn_loading.visible = False
    file_picker = ft.FilePicker(on_result=pick_file_result)
    page.overlay.append(file_picker)
    page.scroll = "auto"
    page.floating_action_button = ft.FloatingActionButton(
        icon=ft.Icons.SUPPORT_AGENT,tooltip="Soporte", shape=ft.RoundedRectangleBorder(radius=5), width=35, height=35, on_click=lambda e: show_support_dialog(e)
    )

    select_button = ft.ElevatedButton("Seleccionar archivo", on_click=select_file, style=ft.ButtonStyle(shape=ft.RoundedRectangleBorder(radius=5), 
                                    color=ft.Colors.WHITE), bgcolor=ft.Colors.BLUE_700, height=50)
    
    btn_print = ft.ElevatedButton("Imprimir QR", on_click=lambda e: open_qr_dialog(e, 0), width=150, height=50,
                                                  style=ft.ButtonStyle(shape=ft.RoundedRectangleBorder(radius=5)), bgcolor=ft.Colors.GREEN_700, color=ft.Colors.WHITE)
    
    btn_print_tags = ft.ElevatedButton("Imprimir etiquetas", on_click=lambda e: open_qr_dialog(e, 1), width=200, height=50, 
                                                  style=ft.ButtonStyle(shape=ft.RoundedRectangleBorder(radius=5)), bgcolor=ft.Colors.YELLOW_700, color=ft.Colors.WHITE)
    
    #selected_printer = win32print.GetDefaultPrinter()

    printer_dropdown = ft.Dropdown(
        label="Impresora de etiquetas",
        value=selected_printer,
        options=[
            ft.dropdown.Option(p[2]) for p in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)
        ],
        on_change=lambda e: set_printer(e.control.value),
        width=250
    )
    printer_ticket_dropdown = ft.Dropdown(
        label="Impresora de tickets",
        value=selected_printer_ticket,
        options=[
            ft.dropdown.Option(p[2]) for p in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)
        ],
        on_change=lambda e: set_printer_ticket(e.control.value),
        width=250
    )

    def set_printer(name):
        nonlocal selected_printer
        selected_printer = name
        save_printer_config(selected_printer, selected_printer_ticket)
    def set_printer_ticket(name):
        nonlocal selected_printer_ticket
        selected_printer_ticket = name
        save_printer_config(selected_printer, selected_printer_ticket)


    page.title = "SANDAREY S.A DE C.V"
    page.appbar = ft.AppBar(
        center_title=False,
        actions=[
            ft.Row(
                controls=[
                    printer_dropdown,
                    printer_ticket_dropdown,
                    select_button,
                    ft.Container(
                        content= ft.Row([btn_print, btn_print_tags], alignment=ft.MainAxisAlignment.END), 
                        padding=ft.Padding(0, 0, 30, 0)
                    )
                ],
                spacing=20
            )
        ],
    )
    content = ft.Column([ft.Row([btn_loading], expand=True, alignment=ft.MainAxisAlignment.END), ft.Row([table_container], expand=True), alert], expand=True)
    page.add(content)

    page.theme_mode = ft.ThemeMode.LIGHT
ft.app(main, assets_dir="assets")
