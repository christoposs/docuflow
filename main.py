from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import StreamingResponse
from fastapi.middleware.cors import CORSMiddleware
import io
import re
import pdfplumber
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = FastAPI(title="API de Auditoría Logística")

# Permitir que te conectes desde cualquier lugar más adelante
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

def extraer_datos_factura(pdf_bytes):
    items = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            texto = page.extract_text()
            if not texto: continue
            filas = texto.split("\n")
            for fila in filas:
                partes = fila.strip().split()
                if len(partes) >= 6 and ('PQT' in partes or 'UND' in partes):
                    try:
                        idx_uni = partes.index('PQT') if 'PQT' in partes else partes.index('UND')
                        cant = float(partes[idx_uni - 1].replace(",", ""))
                        uni = partes[idx_uni]
                        val_unit = float(partes[-2].replace(",", ""))
                        kn_val = partes[-3].replace(",", "")
                        desc_limpia = " ".join(partes[idx_uni + 1 : -3])
                        
                        items.append({
                            "cantidad": cant,
                            "unidad": uni,
                            "descripcion": desc_limpia.strip(),
                            "kn": float(kn_val) if kn_val.replace(".","").isdigit() else kn_val,
                            "valor_unitario": val_unit
                        })
                    except Exception: continue
    return items

def extraer_datos_pl(pdf_bytes):
    contenedores = []
    tg_number = "X"
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for page in pdf.pages:
            texto = page.extract_text() or ""
            if tg_number == "X":
                tg_match = re.search(r'PACKING\\s+LIST\\s+Nº\\s+\\d+\\s*-\\s*(\\d+)', texto, re.IGNORECASE)
                if tg_match: tg_number = tg_match.group(1)
            
            id_contenedor = "DESCONOCIDO"
            cont_match = re.search(r'Contenedor\\s*(?:Nº|No|#)?\\s*([A-Z0-9]+)', texto, re.IGNORECASE)
            if cont_match:
                posible_cont = cont_match.group(1)
                if posible_cont.upper() == "TIPO" or len(posible_cont) < 4:
                    secundario = re.search(r'Contenedor\\s*(?:Nº|No|#)?\\s*([A-Z0-9]{4,12})', texto, re.IGNORECASE)
                    id_contenedor = secundario.group(1) if secundario else "DESCONOCIDO"
                else: id_contenedor = posible_cont
            
            tablas = page.extract_tables()
            items_contenedor = []
            for tabla in tablas:
                for fila in tabla:
                    if not fila or len(fila) < 7: continue
                    if not str(fila[0]).isdigit(): continue
                    try:
                        items_contenedor.append({
                            "codigo": str(fila[1]).strip() if fila[1] else "",
                            "descripcion": str(fila[2]).strip() if fila[2] else "",
                            "cantidad": float(str(fila[3]).replace(",", "")) if fila[3] else 0.0,
                            "unidad_cant": str(fila[4]).strip() if fila[4] else "PQT",
                            "peso_bruto": float(str(fila[5]).replace(",", "")) if fila[5] else 0.0,
                            "peso_neto": float(str(fila[6]).replace(",", "")) if fila[6] else 0.0,
                            "unidad_peso": str(fila[7]).strip() if len(fila) > 7 and fila[7] else "KG",
                            "fecha_prod": str(fila[8]).strip() if len(fila) > 8 and fila[8] else "-",
                            "fecha_venc": str(fila[9]).strip() if len(fila) > 9 and fila[9] else "-",
                            "lote": str(fila[10]).strip() if len(fila) > 10 and fila[10] else "-"
                        })
                    except Exception: continue
            if items_contenedor:
                contenedores.append({"contenedor": f"CONTENEDOR: {id_contenedor}", "items": items_contenedor})
    return contenedores, tg_number

def generar_matriz_conciliada(datos_factura, datos_pl):
    wb = openpyxl.Workbook()
    font_general = Font(name="Arial", size=10)
    font_bold = Font(name="Arial", size=10, bold=True)
    font_header = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    font_container_title = Font(name="Arial", size=11, bold=True, color="1F4E78")
    fill_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_total = PatternFill(start_color="F2F4F4", end_color="F2F4F4", fill_type="solid")
    thin_border = Border(left=Side(style='thin', color='D3D3D3'), right=Side(style='thin', color='D3D3D3'),
                         top=Side(style='thin', color='D3D3D3'), bottom=Side(style='thin', color='D3D3D3'))
    
    fmt_number = "#,##0.00"
    fmt_currency = "$#,##0.00"

    ws1 = wb.active
    ws1.title = "PL Consolidado"
    ws1.views.sheetView[0].showGridLines = True
    headers_pl = ["N°", "Código", "Descripción", "Cantidad", "Unidad", "Peso Bruto", "Peso Neto", "Unidad", "Fecha Prod.", "Fecha Venc.", "Lote", "COA IDENTIFIER", "COA FORMULA"]
    
    row_idx = 1
    filas_cantidades, filas_brutos, filas_netos = [], [], []
    diccionario_coa = set()
    
    for cont_data in datos_pl:
        ws1.cell(row=row_idx, column=1, value=cont_data["contenedor"]).font = font_container_title
        row_idx += 1
        for col_idx, h in enumerate(headers_pl, 1):
            cell = ws1.cell(row=row_idx, column=col_idx, value=h)
            cell.font = font_header; cell.fill = fill_header; cell.alignment = Alignment(horizontal="center")
        row_idx += 1
        
        for idx, item in enumerate(cont_data["items"], 1):
            ws1.cell(row=row_idx, column=1, value=idx).alignment = Alignment(horizontal="center")
            ws1.cell(row=row_idx, column=2, value=item["codigo"])
            ws1.cell(row=row_idx, column=3, value=item["descripcion"])
            ws1.cell(row=row_idx, column=4, value=item["cantidad"]).number_format = fmt_number
            filas_cantidades.append(row_idx)
            ws1.cell(row=row_idx, column=5, value=item["unidad_cant"]).alignment = Alignment(horizontal="center")
            ws1.cell(row=row_idx, column=6, value=item["peso_bruto"]).number_format = fmt_number
            filas_brutos.append(row_idx)
            ws1.cell(row=row_idx, column=7, value=item["peso_neto"]).number_format = fmt_number
            filas_netos.append(row_idx)
            ws1.cell(row=row_idx, column=8, value=item["unidad_peso"]).alignment = Alignment(horizontal="center")
            ws1.cell(row=row_idx, column=9, value=item["fecha_prod"]).alignment = Alignment(horizontal="center")
            ws1.cell(row=row_idx, column=10, value=item["fecha_venc"]).alignment = Alignment(horizontal="center")
            ws1.cell(row=row_idx, column=11, value=item["lote"])
            
            texto_limpio_coa = f"{item['codigo']}{item['descripcion']}{item['fecha_prod']}{item['fecha_venc']}{item['lote']}".strip()
            if texto_limpio_coa in diccionario_coa:
                ws1.cell(row=row_idx, column=12, value="")
                if row_idx >= 3: ws1.row_dimensions[row_idx].hidden = True
            else:
                ws1.cell(row=row_idx, column=12, value=f'=CONCATENATE(B{row_idx}, C{row_idx}, I{row_idx}, J{row_idx}, K{row_idx})')
                diccionario_coa.add(texto_limpio_coa)
                
            ws1.cell(row=row_idx, column=13, value=f'=I{row_idx}&" AND "&B{row_idx}')
                
            for col_idx in range(1, 14):
                c = ws1.cell(row=row_idx, column=col_idx)
                c.font = font_general; c.border = thin_border
            row_idx += 1
        row_idx += 1

    total_row = row_idx
    ws1.cell(row=total_row, column=1, value="TOTAL GENERAL").font = font_bold
    if filas_cantidades:
        ws1.cell(row=total_row, column=4, value=f"={'+'.join([f'D{r}' for r in filas_cantidades])}").number_format = fmt_number
        ws1.cell(row=total_row, column=6, value=f"={'+'.join([f'F{r}' for r in filas_brutos])}").number_format = fmt_number
        ws1.cell(row=total_row, column=7, value=f"={'+'.join([f'G{r}' for r in filas_netos])}").number_format = fmt_number
    for col_idx in range(1, 14):
        c = ws1.cell(row=total_row, column=col_idx)
        c.font = font_bold; c.fill = fill_total; c.border = thin_border

    # PESTAÑA FACTURA
    ws2 = wb.create_sheet(title="Factura")
    ws2.views.sheetView[0].showGridLines = True
    headers_factura = ["Cantidad", "Unidad", "Descripción", "KN", "Valor Unitario USD", "Valor Venta Total USD", "", "CANTIDAD PL", "PESO NETO PL", "CONTROL CANTIDAD", "CONTROL PESO"]
    
    for col_idx, header in enumerate(headers_factura, 1):
        cell = ws2.cell(row=1, column=col_idx, value=header)
        if header != "":
            cell.font = font_header; cell.fill = fill_header; cell.alignment = Alignment(horizontal="center")
            
    for f_idx, item in enumerate(datos_factura, 2):
        ws2.cell(row=f_idx, column=1, value=item["cantidad"]).number_format = fmt_number
        ws2.cell(row=f_idx, column=2, value=item["unidad"]).alignment = Alignment(horizontal="center")
        ws2.cell(row=f_idx, column=3, value=item["descripcion"])
        cell_kn = ws2.cell(row=f_idx, column=4, value=item["kn"])
        if isinstance(item["kn"], float): cell_kn.number_format = fmt_number
        cell_kn.alignment = Alignment(horizontal="right")
        
        ws2.cell(row=f_idx, column=5, value=item["valor_unitario"]).number_format = fmt_currency
        ws2.cell(row=f_idx, column=6, value=f"=A{f_idx}*E{f_idx}").number_format = fmt_currency
        ws2.cell(row=f_idx, column=8, value=f"=SUMIF('PL Consolidado'!$C$1:$C$5000, C{f_idx}, 'PL Consolidado'!$D$1:$D$5000)").number_format = fmt_number
        ws2.cell(row=f_idx, column=9, value=f"=SUMIF('PL Consolidado'!$C$1:$C$5000, C{f_idx}, 'PL Consolidado'!$G$1:$G$5000)").number_format = fmt_number
        ws2.cell(row=f_idx, column=10, value=f"=A{f_idx}-H{f_idx}").number_format = fmt_number
        ws2.cell(row=f_idx, column=11, value=f"=D{f_idx}-I{f_idx}").number_format = fmt_number
        
        for col_idx in range(1, 12):
            cell = ws2.cell(row=f_idx, column=col_idx)
            if col_idx != 7: cell.font = font_general; cell.border = thin_border

    for sheet in [ws1, ws2]:
        for col in sheet.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            if sheet.title == "Factura" and col_letter == "G":
                sheet.column_dimensions[col_letter].width = 3
                continue
            for cell in col:
                val_len = 16 if cell.value and str(cell.value).startswith('=') else len(str(cell.value or ''))
                if val_len > max_len: max_len = val_len
            sheet.column_dimensions[col_letter].width = max(max_len + 4, 12)
            
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output, tg_number

@app.post("/procesar-despacho/")
async def procesar_despacho(factura: UploadFile = File(...), packing_list: UploadFile = File(...)):
    try:
        f_bytes = await factura.read()
        p_bytes = await packing_list.read()
        datos_factura = extraer_datos_factura(f_bytes)
        datos_pl, tg_id = extraer_datos_pl(p_bytes)
        excel_stream, tg_number = generar_matriz_conciliada(datos_factura, datos_pl)
        
        return StreamingResponse(
            excel_stream,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename=TG_{tg_number}.xlsx"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))