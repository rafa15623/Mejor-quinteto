import os
import time
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

FILENAME = "Juego_23-11-2025_(5v5).xlsx"

BASE_COLS = [
    "Jugador","Numero","MP","FG","FGA","FG%","3P","M3P","3PA","3P%",
    "2P","M2P","2PA","2P%","FT","MFT","FTA","FT%","ORB","DRB","TRB",
    "AST","STL","BLK","TOV","PF","PTS","GmSc","+/-"
]

ALL_COLS = BASE_COLS

# ---------- Manejo de archivo ----------
def create_file():
    wb = Workbook()
    ws = wb.active
    ws.title = "BoxScore"
    for col, name in enumerate(ALL_COLS, 1):
        ws.cell(row=1, column=col, value=name)
    wb.save(FILENAME)

def get_workbook():
    if not os.path.exists(FILENAME):
        create_file()
    return load_workbook(FILENAME)

# ---------- Jugador ----------
def ensure_player_row(ws, jugador):
    jugador = jugador.strip().title()
    for row in range(2, ws.max_row + 1):
        celda = ws.cell(row=row, column=1).value
        if celda and celda.strip().title() == jugador:
            return row
    return None

def create_player_row(ws, jugador):
    jugador = jugador.strip().title()
    
    total_row = find_total_row(ws)
    
    if total_row:
        row = total_row
        ws.insert_rows(row)
    else:
        row = ws.max_row + 1
    
    ws.cell(row, 1, jugador)
    for col in range(2, len(ALL_COLS)+1):
        ws.cell(row, col, value=0 if ALL_COLS[col-1] not in ["FG%","2P%","3P%","FT%","GmSc"] else None)
    return row

# ---------- Fórmulas ----------
def update_formulas(ws):
    col_map = {col: idx+1 for idx, col in enumerate(ALL_COLS)}
    for row in range(2, ws.max_row + 1):
        jugador = ws.cell(row, 1).value
        if jugador == "Total":
            continue
        r = row
        ws.cell(r, col_map["FG"], value=f"=G{r}+K{r}")
        ws.cell(r, col_map["FGA"], value=f"=G{r}+H{r}+K{r}+L{r}")
        ws.cell(r, col_map["FG%"], value=f"=IF(E{r}=0,\"\",D{r}/E{r})")
        ws.cell(r, col_map["3PA"], value=f"=G{r}+H{r}")
        ws.cell(r, col_map["3P%"], value=f"=IF(I{r}=0,\"\",G{r}/I{r})")
        ws.cell(r, col_map["2PA"], value=f"=K{r}+L{r}")
        ws.cell(r, col_map["2P%"], value=f"=IF(M{r}=0,\"\",K{r}/M{r})")
        ws.cell(r, col_map["FTA"], value=f"=O{r}+P{r}")
        ws.cell(r, col_map["FT%"], value=f"=IF(Q{r}=0,\"\",O{r}/Q{r})")
        ws.cell(r, col_map["TRB"], value=f"=S{r}+T{r}")
        ws.cell(r, col_map["PTS"], value=f"=3*G{r}+2*K{r}+O{r}")
        ws.cell(r, col_map["GmSc"], value=(
            f"=AA{r}+0.4*D{r}-0.7*E{r}-0.4*(Q{r}-O{r})"
            f"+0.7*S{r}+0.3*T{r}+W{r}+0.7*V{r}+0.7*X{r}"
            f"-0.4*Z{r}-Y{r}"
        ))

# ---------- Total ----------
def find_total_row(ws):
    """Busca la fila del Total si existe, devuelve None si no existe."""
    for row in range(2, ws.max_row + 1):
        if ws.cell(row, 1).value == "Total":
            return row
    return None

def remove_existing_total(ws):
    """Elimina la fila Total existente si hay más de una."""
    total_rows = []
    for row in range(2, ws.max_row + 1):
        if ws.cell(row, 1).value == "Total":
            total_rows.append(row)
    
    if len(total_rows) > 1:
        for row in sorted(total_rows[1:], reverse=True):
            ws.delete_rows(row)
        return total_rows[0]
    elif len(total_rows) == 1:
        return total_rows[0]
    return None

def update_total(ws, total_game_time=0):
    existing_total = remove_existing_total(ws)
    
    col_map = {col: idx+1 for idx, col in enumerate(ALL_COLS)}
    
    if existing_total:
        ws.delete_rows(existing_total)
    
    total_row = ws.max_row + 1
    ws.cell(row=total_row, column=1, value="Total")
    
    last_data_row = total_row - 1
    
    for col in range(2, len(ALL_COLS) + 1):
        col_letter = ws.cell(1, col).column_letter
        col_name = ALL_COLS[col-1]
        
        if col_name == "MP":
            ws.cell(row=total_row, column=col).value = round(total_game_time, 1)
        elif col_name not in ["FG%","2P%","3P%","FT%","GmSc"]:
            ws.cell(row=total_row, column=col).value = f"=SUM({col_letter}2:{col_letter}{last_data_row})"

    ws.cell(total_row, col_map["FG%"], value=f"=IF(E{total_row}=0,\"\",D{total_row}/E{total_row})")
    ws.cell(total_row, col_map["2P%"], value=f"=IF(M{total_row}=0,\"\",K{total_row}/M{total_row})")
    ws.cell(total_row, col_map["3P%"], value=f"=IF(I{total_row}=0,\"\",G{total_row}/I{total_row})")
    ws.cell(total_row, col_map["FT%"], value=f"=IF(Q{total_row}=0,\"\",O{total_row}/Q{total_row})")
    ws.cell(total_row, col_map["GmSc"], value=(
        f"=AA{total_row}+0.4*D{total_row}-0.7*E{total_row}-0.4*(Q{total_row}-O{total_row})"
        f"+0.7*S{total_row}+0.3*T{total_row}+W{total_row}+0.7*V{total_row}+0.7*X{total_row}"
        f"-0.4*Z{total_row}-Y{total_row}"
    ))

# ---------- Acciones ----------
def add_action(ws, jugador, accion):
    row_player = ensure_player_row(ws, jugador)
    if row_player and accion in BASE_COLS:
        col_idx = BASE_COLS.index(accion)+1
        current = ws.cell(row_player, col_idx).value
        ws.cell(row_player, col_idx).value = (current or 0) + 1

# ---------- MP ----------
def update_mp(ws, player_times):
    for jugador, t in player_times.items():
        row = ensure_player_row(ws, jugador)
        if row:
            ws.cell(row, 3, value=round(t,1))

# ---------- Main ----------
if __name__ == "__main__":
    jugadores_iniciales = input("Dame los jugadores iniciales separados por coma: ").title().split(",")
    jugadores_iniciales = [j.strip() for j in jugadores_iniciales]
    player_times = {j:0 for j in jugadores_iniciales}
    on_court = set(jugadores_iniciales)
    
    last_time = time.time()
    pausado = True  
    total_game_time = 0  

    wb = get_workbook()
    ws = wb.active

    for jugador in jugadores_iniciales:
        if not ensure_player_row(ws, jugador):
            create_player_row(ws, jugador)

    update_total(ws, total_game_time)
    wb.save(FILENAME)

    print("Partido listo (cronómetro PAUSADO)")

    while True:
        now = time.time()
        
        if not pausado:
            delta = (now - last_time)/60  
            for j in on_court:
                player_times[j] += delta
            total_game_time += delta  
        
        last_time = now

        update_mp(ws, player_times)
        update_formulas(ws)
        update_total(ws, total_game_time)  
        wb.save(FILENAME)

        if pausado:
            elapsed_sec = int(total_game_time * 60)
        else:
            elapsed_sec = int((total_game_time + (time.time() - last_time)/60) * 60)
            
        estado = "PAUSADO" if pausado else "EN JUEGO"
        print(f"\nTiempo: {int(elapsed_sec/60):02}:{elapsed_sec%60:02} | {estado} | Jugadores: {', '.join(on_court)}")

        accion = input(
            "Acción (ej: 2P, M2P, 3P, M3P, FT, MFT, ORB, DRB, AST, STL, BLK, TOV, PF) "
            "o 'cambio' o 'pausa' o 'salir': "
        ).strip().upper()

        if accion == "SALIR":
            print("Partido terminado")
            break
        elif accion == "PAUSA":
            pausado = not pausado
            if pausado:
                print("Cronómetro pausado")
            else:
                print("Cronómetro iniciado/reanudado")
        elif accion == "CAMBIO":
            entra_input = input("Jugador(es) que entra(n) (separados por coma): ").title().strip()
            sale_input = input("Jugador(es) que sale(n) (separados por coma): ").title().strip()
            
            jugadores_salen = [j.strip() for j in sale_input.split(",") if j.strip()]
            for sale in jugadores_salen:
                if sale in on_court:
                    on_court.remove(sale)
                    print(f"{sale} sale")
                else:
                    print(f"{sale} no está en cancha")
            
            jugadores_entran = [j.strip() for j in entra_input.split(",") if j.strip()]
            for entra in jugadores_entran:
                on_court.add(entra)
                if entra not in player_times:
                    player_times[entra] = 0
                if not ensure_player_row(ws, entra):
                    create_player_row(ws, entra)
                print(f"{entra} entra")
            
            if len(on_court) != 5:
                print(f"ADVERTENCIA: Hay {len(on_court)} jugadores en cancha (deberían ser 5)")
                
        elif accion in BASE_COLS:
            jugador = input("¿De quién?: ").title().strip()
            if jugador in on_court:
                if not ensure_player_row(ws, jugador):
                    create_player_row(ws, jugador)
                add_action(ws, jugador, accion)
                print(f"Registrado {accion} para {jugador}")
            else:
                print("Ese jugador no está en cancha")
