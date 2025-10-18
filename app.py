import streamlit as st
import pandas as pd
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# --- LÓGICA DEL ALGORITMO ROUND ROBIN (SIN CAMBIOS) ---
def run_simulation(processes, quantum):
    time = 0
    queue = []
    history = []
    
    remaining_burst = {p['id']: p['burst_time'] for p in processes}
    completion_time = {p['id']: 0 for p in processes}
    process_list = sorted(processes, key=lambda p: p['arrive_time'])
    
    current_process_id = None
    running_in_quantum = 0

    active_processes = list(remaining_burst.keys())
    while active_processes:
        process_to_requeue = None
        if running_in_quantum == quantum and current_process_id is not None:
            process_to_requeue = current_process_id
            current_process_id = None

        newly_arrived = [p['id'] for p in process_list if p['arrive_time'] == time]
        queue.extend(newly_arrived)

        if process_to_requeue:
            queue.append(process_to_requeue)

        if current_process_id is None and queue:
            current_process_id = queue.pop(0)
            running_in_quantum = 0

        history.append({
            'time': time, 'cpu': current_process_id, 'queue': list(queue), 'newly_arrived': newly_arrived
        })

        if current_process_id:
            remaining_burst[current_process_id] -= 1
            running_in_quantum += 1
            if remaining_burst[current_process_id] == 0:
                completion_time[current_process_id] = time + 1
                active_processes.remove(current_process_id)
                current_process_id = None

        time += 1
        if time > 500:
            st.error("La simulación excedió el límite de tiempo.")
            break
    
    results = []
    total_wt, total_tr, num_finished = 0, 0, 0
    for p in processes:
        pid, at, bt = p['id'], p['arrive_time'], p['burst_time']
        ct = completion_time.get(pid, 0)
        if ct > 0:
            tr = ct - at
            wt = tr - bt
            total_tr += tr
            total_wt += wt
            num_finished += 1
            results.append({
                'Proceso': f'P{pid}', 'Llegada': at, 'Ráfaga': bt, 
                'Finalización': ct, 'T. Retorno (TR)': tr, 'T. Espera (WT)': wt
            })
    
    avg_wt = total_wt / num_finished if num_finished > 0 else 0
    avg_tr = total_tr / num_finished if num_finished > 0 else 0
    
    return history, pd.DataFrame(results), avg_wt, avg_tr

# --- NUEVA FUNCIÓN PARA CREAR EL ARCHIVO EXCEL ---
def create_excel_download(history, results_df, processes):
    output = BytesIO()
    writer = pd.ExcelWriter(output, engine='openpyxl')

    # Definir estilos de celda
    yellow_fill = PatternFill(start_color="FFD700", end_color="FFD700", fill_type="solid")
    green_fill = PatternFill(start_color="28a745", end_color="28a745", fill_type="solid")
    purple_fill = PatternFill(start_color="6a5acd", end_color="6a5acd", fill_type="solid")
    bold_font = Font(bold=True, color="FFFFFF")
    
    process_colors = {
        f"P{p['id']}": PatternFill(start_color=f"{(int(p['id']) * 100) % 256:02X}{(int(p['id']) * 60) % 256:02X}{(int(p['id']) * 30) % 256:02X}", end_color=f"{(int(p['id']) * 100) % 256:02X}{(int(p['id']) * 60) % 256:02X}{(int(p['id']) * 30) % 256:02X}", fill_type="solid")
        for p in processes
    }

    # --- Hoja 1: Diagrama de Gantt Detallado ---
    max_time = max(s['time'] for s in history) + 1 if history else 0
    if max_time > 0:
        gantt_data = [[''] * max_time, list(range(max_time))]
        for step in history:
            t = step['time']
            if step['cpu']:
                gantt_data[0][t] = f"P{step['cpu']}"
        
        gantt_df = pd.DataFrame(gantt_data)
        gantt_df.to_excel(writer, sheet_name="Diagrama de Gantt", index=False, header=False)
        ws = writer.sheets["Diagrama de Gantt"]
        for col_idx, cell_value in enumerate(gantt_df.iloc[0], 1):
            if cell_value in process_colors:
                ws.cell(row=1, column=col_idx).fill = process_colors[cell_value]
        for col in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col)].width = 5

    # --- Hoja 2: Estado de Procesos ---
    completion_time = {int(row['Proceso'][1:]): row['Finalización'] for _, row in results_df.iterrows()}
    if max_time > 0:
        state_data = {f"P{p['id']}": [''] * max_time for p in processes}
        for step in history:
            t = step['time']
            if t >= max_time: continue
            for p_id_str in state_data:
                p_id = int(p_id_str[1:])
                if p_id == step['cpu']: state_data[p_id_str][t] = '0'
                elif p_id in step['queue']: state_data[p_id_str][t] = str(step['queue'].index(p_id) + 1)
        for pid, ct in completion_time.items():
            for t in range(ct, max_time): state_data[f"P{pid}"][t] = 'Fi'
        
        state_df = pd.DataFrame(state_data).T
        state_df.columns = list(range(max_time))
        state_df.to_excel(writer, sheet_name="Estado de Procesos")
        ws = writer.sheets["Estado de Procesos"]
        for r_idx, (p_id_str, row) in enumerate(state_df.iterrows(), 2):
            for c_idx, value in enumerate(row, 2):
                cell = ws.cell(row=r_idx, column=c_idx)
                if str(value) == '0': cell.fill = yellow_fill
                elif str(value) == 'Fi': cell.fill = green_fill
                # Chequear si acaba de llegar
                p_id = int(p_id_str[1:])
                for h in history:
                    if h['time'] == c_idx - 2 and p_id in h['newly_arrived'] and str(value) != '0':
                         cell.fill = purple_fill


    # --- Hoja 3: Análisis y Resultados ---
    results_df.to_excel(writer, sheet_name="Resultados Finales", index=False)

    # --- Guardar el archivo ---
    writer.close()
    return output.getvalue()


# --- FUNCIONES DE VISUALIZACIÓN HTML (SIN CAMBIOS) ---
def generate_styles(processes):
    styles = "<style>"
    styles += ".table-container { overflow-x: auto; margin-bottom: 2rem; }"
    styles += ".styled-table { border-collapse: collapse; width: 100%; min-width: 400px; }"
    styles += ".styled-table th, .styled-table td { border: 1px solid #444; padding: 8px; text-align: center; font-size: 0.9em; }"
    styles += ".styled-table th { background-color: #333; color: white; }"
    styles += ".styled-table td { background-color: #262730; color: white; }"
    styles += ".styled-table .running { background-color: #FFD700; color: black; font-weight: bold; }"
    styles += ".styled-table .finished { background-color: #28a745; color: white; font-weight: bold; }"
    styles += ".styled-table .arrived { background-color: #6a5acd; color: white; font-weight: bold; }"
    for p in processes:
        color = f"hsl({(p['id'] * 100) % 360}, 70%, 50%)"
        styles += f".styled-table .P{p['id']} {{ background-color: {color}; color: black; font-weight: bold; }}"
    styles += "</style>"
    return styles

def format_detailed_gantt_html(history, processes):
    max_time = max(s['time'] for s in history) + 1 if history else 0
    if not max_time: return ""
    gantt_cells = [''] * max_time
    for step in history:
        t, cpu = step['time'], step['cpu']
        if t < max_time and cpu: gantt_cells[t] = f"P{cpu}"
    html = '<div class="table-container"><table class="styled-table"><tr>' + ''.join(f'<td class="{c}">{c}</td>' for c in gantt_cells) + '</tr><tr>' + ''.join(f'<td>{t}</td>' for t in range(max_time)) + '</tr></table></div>'
    return html

def format_state_table_html(history, processes, results_df):
    completion_time = {int(row['Proceso'][1:]): row['Finalización'] for _, row in results_df.iterrows()}
    max_time = max(completion_time.values()) if completion_time else 0
    if not max_time: return ""
    data = {f"P{p['id']}": [''] * max_time for p in processes}
    classes = {f"P{p['id']}": [''] * max_time for p in processes}
    for step in history:
        t = step['time']
        if t >= max_time: continue
        for p_id_str in data:
            p_id = int(p_id_str[1:])
            if p_id == step['cpu']: data[p_id_str][t], classes[p_id_str][t] = '0', 'running'
            elif p_id in step['queue']:
                data[p_id_str][t] = str(step['queue'].index(p_id) + 1)
                if p_id in step['newly_arrived']: classes[p_id_str][t] = 'arrived'
    for pid, ct in completion_time.items():
        for t in range(ct, max_time): data[f"P{pid}"][t], classes[f"P{pid}"][t] = 'Fi', 'finished'
    html = '<div class="table-container"><table class="styled-table"><thead><tr><th>Proceso</th>' + ''.join(f'<th>{t}</th>' for t in range(max_time)) + '</tr></thead><tbody>'
    for p_id_str, row_data in data.items():
        html += f'<tr><td>{p_id_str}</td>' + ''.join(f'<td class="{classes[p_id_str][i]}">{cell}</td>' for i, cell in enumerate(row_data)) + '</tr>'
    html += '</tbody></table></div>'
    return html

def create_analysis_table_html(results_df):
    if results_df.empty: return ""
    html = '<div class="table-container"><table class="styled-table">'
    html += '<thead><tr><th>Proceso</th><th>Análisis de Tiempo de Retorno (CT/TR)</th><th>Análisis de Tiempo de Espera (WT)</th></tr></thead><tbody>'
    for _, row in results_df.iterrows():
        html += f"<tr><td>{row['Proceso']}</td><td>({row['Finalización']} - {row['Llegada']}) = <b>{row['T. Retorno (TR)']}</b></td><td>({row['T. Retorno (TR)']} - {row['Ráfaga']}) = <b>{row['T. Espera (WT)']}</b></td></tr>"
    total_wt, total_tr = results_df['T. Espera (WT)'].sum(), results_df['T. Retorno (TR)'].sum()
    avg_wt, avg_tr = results_df['T. Espera (WT)'].mean(), results_df['T. Retorno (TR)'].mean()
    html += f"<tr><td><b>Totales</b></td><td><b>{total_tr}</b></td><td><b>{total_wt}</b></td></tr>"
    html += f"<tr><td><b>Promedios</b></td><td><b>{avg_tr:.2f}</b></td><td><b>{avg_wt:.2f}</b></td></tr></tbody></table></div>"
    return html

# --- INTERFAZ DE LA PÁGINA WEB ---
st.set_page_config(layout="wide", page_title="Simulador Round Robin", page_icon="⚙️")
st.title("⚙️ Simulador de Planificación Round Robin")

with st.sidebar:
    st.header("Parámetros de Simulación")
    quantum = st.slider("Quantum (Q)", 1, 10, 2)
    num_processes = st.number_input("Cantidad de Procesos", 1, 10, 4)
    processes_input = []
    st.subheader("Detalles de los Procesos")
    default_arrivals, default_bursts = [5, 2, 0, 3], [6, 4, 3, 7]
    for i in range(num_processes):
        cols = st.columns(2)
        at = cols[0].number_input(f"P{i+1} Llegada", 0, value=default_arrivals[i] if i<len(default_arrivals) else 0, key=f"at_{i}")
        bt = cols[1].number_input(f"P{i+1} Ráfaga", 1, value=default_bursts[i] if i<len(default_bursts) else 1, key=f"bt_{i}")
        processes_input.append({'id': i + 1, 'arrive_time': at, 'burst_time': bt})

if st.sidebar.button("▶️ Ejecutar Simulación", type="primary"):
    history, results_df, awt, act = run_simulation(processes_input, quantum)
    if history:
        st.markdown(generate_styles(processes_input), unsafe_allow_html=True)
        st.header("📊 Resultados de la Simulación")
        
        # --- Botón de Descarga ---
        excel_data = create_excel_download(history, results_df, processes_input)
        st.download_button(
            label="📥 Descargar Reporte en Excel",
            data=excel_data,
            file_name="reporte_round_robin.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        st.markdown("---") # Separador visual

        # --- Visualizaciones en la App ---
        st.subheader("Diagrama de Gantt")
        st.markdown(format_detailed_gantt_html(history, processes_input), unsafe_allow_html=True)
        st.subheader("Proceso en Cola y Estado de Ejecución")
        st.markdown("`0`: Ejecutándose (🟡), `1,2...`: En cola, `Fi`: Finalizado (🟢), `Número`: Recién llegado (🟣)")
        st.markdown(format_state_table_html(history, processes_input, results_df), unsafe_allow_html=True)
        st.subheader("Análisis de Tiempos (WT y CT)")
        st.markdown(create_analysis_table_html(results_df), unsafe_allow_html=True)
        st.subheader("Tabla de Resultados Finales")
        st.dataframe(results_df, use_container_width=True)