import re
import sys
from pathlib import Path
from openpyxl import load_workbook


def extract_doc_number(text):
    s = str(text).strip()
    match = re.search(r'Document\s+(\d+)', s)
    if match:
        return match.group(1)
    if re.match(r'^\d{6,}$', s):
        return s
    return None


def parse_base(base_path):
    wb = load_workbook(base_path, data_only=True)
    ws = wb.active

    documents = {}
    order = []
    current_doc = None
    first_data_row_seen = False

    for row in ws.iter_rows(min_row=2, values_only=True):
        col_a = row[0]
        if col_a and extract_doc_number(col_a):
            doc_num = extract_doc_number(col_a)
            if doc_num:
                current_doc = doc_num
                first_data_row_seen = False
                if doc_num not in documents:
                    documents[doc_num] = {
                        'rows': [],
                        'posting_date': row[3],   # D - va a E8
                        'moneda': row[7],          # H - va a F8
                        'monto': row[8],           # I - va a I8
                        'doc_reference': row[10],  # K - va a M8
                        'account': None,           # E del primer doc abajo - va a K1
                    }
                    order.append(doc_num)
        elif current_doc is not None:
            if not first_data_row_seen:
                documents[current_doc]['account'] = row[4]  # E
                first_data_row_seen = True

            uuid = row[31]   # AF
            serie = row[32]  # AG
            folio = row[33]  # AH
            moneda = row[34] # AI
            monto = row[8]   # I
            if uuid and '-' in str(uuid) and str(uuid) != '----':
                documents[current_doc]['rows'].append((uuid, serie, folio, moneda, monto))

    return documents, order

#MODIFICACIONES EDUARDO.
#AHORA LA HOJA SOLAMENTE SE GENERA CON EL NÚMERO EXACTO DE FILAS DE ACUERDO A LAS FACTURAS EXISTENTES. LAS FÓRMULAS TAMBIÉN SE
##AJUSTAN
#SE AGREGAN LOS NUEVOS REQUERIMIENTOS DE EBS COMO COPIAR EL UUDI INMEDIATAMENTE DEBAJO DE CADA FILA 90 


def fill_sheet(ws, doc):
    rows = doc['rows']

    
    ws['K1'] = doc['account']
    ws['E8'] = doc['posting_date']
    ws['F8'] = doc['moneda']
    ws['I8'] = doc['monto']
    ws['M8'] = doc['doc_reference']

    
    available_slots = [
        r for r in range(13, 746, 2)
        if ws.cell(row=r, column=1).value == 90
    ]

    if len(rows) > len(available_slots):
        raise ValueError(
            f"El documento requiere {len(rows)} facturas, "
            f"pero la plantilla solo admite {len(available_slots)}."
        )

    
    invoice_rows = []

    for idx, (uuid, serie, folio, moneda, monto) in enumerate(rows):

        row_num = available_slots[idx]
        invoice_rows.append(row_num)

        
        ws.cell(row=row_num, column=2).value = uuid
        ws.cell(row=row_num, column=3).value = serie
        ws.cell(row=row_num, column=4).value = folio
        ws.cell(row=row_num, column=5).value = moneda
        ws.cell(row=row_num, column=11).value = monto

       
        ws.cell(row=row_num + 1, column=2).value = uuid

    
    for col in ['K', 'L', 'M']:
        if invoice_rows:
            references = ','.join(
                f'{col}{r}' for r in invoice_rows
            )
            ws[f'{col}11'] = f'=SUM({references})'
        else:
            ws[f'{col}11'] = '=0'

    ws['N11'] = '=I8-L11'

    
    first_to_delete = 13 + (2 * len(rows))
    total_section_start = 747

    deleted = total_section_start - first_to_delete

    if deleted > 0:
        ws.delete_rows(first_to_delete, deleted)

    
    r748 = 748 - deleted
    r750 = 750 - deleted
    r751 = 751 - deleted


    ws.cell(row=r750, column=4).value = (
        f'=ROUND(+H{r748}/1.16,2)'
    )

    ws.cell(row=r751, column=4).value = (
        f'=ROUND(D{r750}*16%,2)'
    )



def generate_complementos(base_path, complemento_path, output_path):
    documents, order = parse_base(base_path)

    print(f"Documentos encontrados en Base: {len(order)}")
    for doc in order:
        print(f"  {doc}: {len(documents[doc]['rows'])} fila(s)")

    wb = load_workbook(complemento_path)
    mia_template = wb['MIA']

    for doc_num in order:
        new_ws = wb.copy_worksheet(mia_template)
        new_ws.title = doc_num[:31]
        fill_sheet(new_ws, documents[doc_num])
        filas = len(documents[doc_num]['rows'])
        aviso = ' (sin UUIDs en base)' if filas == 0 else ''
        print(f"  Hoja '{doc_num}' creada{aviso}")

    wb.save(output_path)
    print(f"\nArchivo guardado: {output_path}")


def find_file(folder, name):
    for f in Path(folder).iterdir():
        if f.name.lower() == name.lower():
            return f
    return None


if __name__ == '__main__':
    folder = Path(__file__).parent

    base = find_file(folder, 'base 9.xlsx')
    complemento = find_file(folder, 'complemento.xlsx')

    if not base:
        print(f"Error: no se encontró 'base.xlsx' en {folder}")
        sys.exit(1)
    if not complemento:
        print(f"Error: no se encontró 'complemento.xlsx' en {folder}")
        sys.exit(1)

    output = folder / 'complemento_PRUEBA.xlsx'
    if output.exists():
        output.unlink()

    print(f"Base:        {base}")
    print(f"Complemento: {complemento}")
    print(f"Output:      {output}\n")

    generate_complementos(base, complemento, output)
