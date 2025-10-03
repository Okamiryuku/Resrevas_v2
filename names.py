import pandas as pd
import numpy as np
import re
from datetime import datetime

# Se usan los nombres de archivo simples solicitados.
RESERVAS_FILENAME = "Reservas.xlsx"
TEMPLATE_FILENAME = "Template.xlsx"
OUTPUT_FILENAME = "Template_Lleno_FINAL_V2.xlsx"  # Nuevo nombre de archivo para diferenciar


def extract_reservation_data_final(df):
    """
    Procesa el DataFrame para extraer todos los campos requeridos con lógica robusta y final.
    """
    reservations = []

    # CRUCIAL FIX: Convertir todas las columnas a string y reemplazar NaN/None.
    df = df.astype(str).replace('nan', '', regex=True)

    # --- BÚSQUEDA ROBUSTA DE LA TARJETA (Columna E / índice 4) ---
    # Usamos una expresión regular para ignorar el acento en 'Reservación'.
    search_pattern = r'Datos de Reservaci.n'
    start_indices = df[df.iloc[:, 4].str.contains(search_pattern, case=False, na=False)].index

    if len(start_indices) == 0:
        print(
            f"❌ ¡Búsqueda fallida! No se encontró ninguna tarjeta usando el patrón '{search_pattern}' en la Columna E.")
        return pd.DataFrame(reservations)

        # --- Bucle de Extracción ---
    for i, start_index in enumerate(start_indices):
        end_index = start_indices[i + 1] if i + 1 < len(start_indices) else len(df)
        card_data = df.iloc[start_index:end_index].reset_index(drop=True)

        # Inicializar variables
        first_name, last_name, email, external_ref_id, phone, source, status, country, note, payment_type = [''] * 10
        arrival_date, departure_date, accommodation, adults, children, amount = [''] * 6

        # --- BÚSQUEDA ROBUSTA DE CAMPOS GENERALES (Columna A/B) ---

        # 1. External Reference ID (Reservación:) - Columna A/B (Usa regex 'Reservaci.n')
        res_row = card_data[card_data.iloc[:, 0].str.contains(r'Reservaci.n', case=False, na=False)]
        external_ref_id = str(res_row.iloc[0, 1]).strip() if not res_row.empty else ''

        # 2. Nombre (Nombre :) - Columna A/B
        name_row = card_data[card_data.iloc[:, 0].str.strip() == 'Nombre :']
        if not name_row.empty:
            full_name = str(name_row.iloc[0, 1]).strip()
            if full_name:
                name_parts = full_name.split()
                first_name = name_parts[-1] if name_parts else ''
                last_name = ' '.join(name_parts[:-1]) if len(name_parts) > 1 else ''

        # 3. Teléfono (Teléfono :) - Columna A/B (Usa regex 'Tel.fono')
        phone_row = card_data[card_data.iloc[:, 0].str.contains(r'Tel.fono', case=False, na=False)]
        phone = str(phone_row.iloc[0, 1]).strip() if not phone_row.empty else ''

        # 4. Note (Comentarios:) - Columna A/B (Usa regex 'Comentarios')
        comment_row = card_data[card_data.iloc[:, 0].str.contains(r'Comentarios:', case=False, na=False)]
        note = str(comment_row.iloc[0, 1]).strip() if not comment_row.empty else ''

        # 5. Fuente (Agencia :) - Columna A/B
        agency_row = card_data[card_data.iloc[:, 0].str.strip() == 'Agencia :']
        source = str(agency_row.iloc[0, 1]).strip() if not agency_row.empty else ''

        # 6. Status (Status :) - Columna A/B
        status_row = card_data[card_data.iloc[:, 0].str.strip() == 'Status :']
        status = str(status_row.iloc[0, 1]).strip() if not status_row.empty else ''

        # --- BÚSQUEDA DE CAMPOS LATERALES ---

        # 7. Email: Buscar '@' en Columna H (índice 7)
        email_row = card_data[card_data.iloc[:, 7].str.contains(r'@', case=False, na=False)]
        if not email_row.empty:
            email = str(email_row.iloc[0, 7]).strip()

            # 8. FIX FINAL: País (Procedencia :) - Columna F/H (índice 5/7)
        # Búsqueda robusta de la etiqueta 'Procedencia' en Columna F (índice 5)
        country_row = card_data[card_data.iloc[:, 5].str.contains(r'Procedencia', case=False, na=False)]
        country_full = str(country_row.iloc[0, 7]).strip() if not country_row.empty else ''

        # Lógica de Extracción: Solo tomar la ÚLTIMA palabra (Ej. "., MEXICO" -> "MEXICO")
        if country_full:
            # Quitamos comillas y limpiamos espacios
            country_clean = country_full.replace('"', '').replace('.', '').strip()
            # Tomamos la última palabra
            country = country_clean.split()[-1] if country_clean.split() else ''

        # 9. Payment Type (Depositos/Forma De Pago) - Columna I (índice 8)
        depositos_header_row = card_data[card_data.iloc[:, 3] == 'Depositos']
        if not depositos_header_row.empty:
            depositos_start = depositos_header_row.index[0]
            depositos_data_idx = depositos_start + 2
            if depositos_data_idx < len(card_data):
                depositos_data_row = card_data.iloc[depositos_data_idx]
                payment_type = str(depositos_data_row.iloc[8]).strip()

        # --- CAMPOS DE HABITACIÓN (Extracción por Offset de Tipos de Habitacion) ---

        habitacion_header_row = card_data[card_data.iloc[:, 4] == 'Tipos de Habitacion']
        if not habitacion_header_row.empty:
            habitacion_start = habitacion_header_row.index[0] + 1
            first_room_data_idx = habitacion_start + 2

            if first_room_data_idx < len(card_data):
                room_data = card_data.iloc[first_room_data_idx]

                # Alojamiento (Col A/B)
                accommodation = str(room_data.iloc[0]).strip() if str(room_data.iloc[0]).strip() else str(
                    room_data.iloc[1]).strip()
                # Fechas (Col D/E)
                arrival_date = str(room_data.iloc[3]).strip()
                departure_date = str(room_data.iloc[4]).strip()
                # Huéspedes (Col F/G)
                adults = re.sub(r'\D', '', str(room_data.iloc[5]).strip())
                children = re.sub(r'\D', '', str(room_data.iloc[6]).strip())
                # Importe (Col J)
                amount = str(room_data.iloc[9]).strip()

        # --- Construir el registro del template ---
        reservations.append({
            'First Name*': first_name,
            'Last Name*': last_name,
            'Email*': email,
            'Arrival Date*': arrival_date,
            'Departure Date*': departure_date,
            'Accommodation*': accommodation,
            'Phone': phone,
            'Address': '',
            'Country*': country,
            'State': '',
            'Zip Code': '',
            'Source*': source,
            'Status*': status,
            'Adults*': adults if adults else '1',
            'Children*': children if children else '0',
            'External Reference ID': external_ref_id,
            'Note': note,
            'Payment Type': payment_type,
            'Payment amount (without taxes)': amount
        })

    return pd.DataFrame(reservations)


# --- Lógica Principal de Ejecución ---

try:
    # 1. Cargar archivos.
    df_reservas = pd.read_excel(
        RESERVAS_FILENAME,
        sheet_name=0,
        header=None,
        keep_default_na=False
    )

    df_template_header = pd.read_excel(TEMPLATE_FILENAME, sheet_name=0)
    template_columns = df_template_header.columns.tolist()

    # 2. Extraer todos los datos.
    df_output = extract_reservation_data_final(df_reservas)
    df_output = df_output.reindex(columns=template_columns, fill_value='')

    # 3. Guardar el resultado en XLSX.
    df_output.to_excel(OUTPUT_FILENAME, index=False, sheet_name="Reservaciones")

    print(f"✅ ¡Proceso completado con éxito!")
    print(f"Se extrajeron {len(df_output)} reservaciones y se guardaron en el formato final.")
    print(f"El archivo de salida es: {OUTPUT_FILENAME}")

except FileNotFoundError:
    print(
        f"❌ Error: Asegúrate de que los archivos '{RESERVAS_FILENAME}' y '{TEMPLATE_FILENAME}' existan en el mismo directorio.")
except Exception as e:
    print(f"❌ Ocurrió un error inesperado durante el procesamiento. Error: {e}")