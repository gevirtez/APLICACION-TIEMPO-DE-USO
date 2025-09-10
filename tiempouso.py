import sqlite3
import hashlib
from datetime import datetime, timedelta
import pandas as pd
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from tkinter import simpledialog, messagebox
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# ---------------------------
# BASE DE DATOS
# ---------------------------
conn = sqlite3.connect("registro_actividades.db")
cursor = conn.cursor()

cursor.execute("""
CREATE TABLE IF NOT EXISTS usuarios (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nombre TEXT UNIQUE,
    password_hash TEXT
)
""")

cursor.execute("""
CREATE TABLE IF NOT EXISTS registro (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    usuario TEXT,
    tipo TEXT,
    descripcion TEXT,
    inicio TEXT,
    fin TEXT
)
""")
conn.commit()

# ---------------------------
# FUNCIONES DE SEGURIDAD
# ---------------------------
def hash_password(password: str) -> str:
    """Devuelve un hash SHA-256 de la contraseña."""
    return hashlib.sha256(password.encode("utf-8")).hexdigest()

def registrar_usuario(nombre: str, password: str):
    """Agrega un usuario si no existe."""
    cursor.execute("INSERT OR IGNORE INTO usuarios (nombre, password_hash) VALUES (?, ?)",
                   (nombre, hash_password(password)))
    conn.commit()

def autenticar_usuario(nombre: str, password: str) -> bool:
    """Verifica la contraseña de un usuario."""
    cursor.execute("SELECT password_hash FROM usuarios WHERE nombre=?", (nombre,))
    row = cursor.fetchone()
    if not row:
        return False
    return row[0] == hash_password(password)

# ---------------------------
# USUARIOS DISPONIBLES
# ---------------------------
usuarios_disponibles = [
    ("Alejandro Lopera", "1111"),
    ("Alejandro Serrano", "0903"),
    ("Gloria Mangones", "6064"),
    ("Jhojan Sanchez", "4316"),
    ("Jorge Ospina", "9742"),
    ("Jose Zapata", "9081"),
    ("Juliana Santana", "0197"),
    ("Juliana Vasquez", "2008"),
    ("Maricella Pamplona", "2307"),
    ("Natalia Heredia", "3850"),
    ("Santiago Rojas", "9831"),
    ("Veronica Osorio", "3527"),
    ("Yackeline García", "4178")
]

# Registrar en BD con contraseñas
for nombre, clave in usuarios_disponibles:
    registrar_usuario(nombre, clave)

# ---------------------------
# VARIABLES
# ---------------------------
actividad_actual = None
usuario_actual = None
inicio_actividad = None
inicio_tiempo_muerto = datetime.now()
cronometro_corriendo = False
tiempo_transcurrido = timedelta()

# ---------------------------
# FUNCIONES
# ---------------------------
def centrar_ventana(ventana, ancho=800, alto=600):
    """Centra la ventana en la pantalla."""
    ventana.update_idletasks()
    screen_width = ventana.winfo_screenwidth()
    screen_height = ventana.winfo_screenheight()
    x = (screen_width // 2) - (ancho // 2)
    y = (screen_height // 2) - (alto // 2)
    ventana.geometry(f"{ancho}x{alto}+{x}+{y}")

def iniciar_actividad():
    global actividad_actual, usuario_actual, inicio_actividad, inicio_tiempo_muerto, cronometro_corriendo, tiempo_transcurrido
    
    if actividad_actual:
        messagebox.showwarning("Aviso", "Ya hay una actividad en curso.")
        return
    
    usuario_actual = combo_usuario.get()
    if not usuario_actual:
        messagebox.showwarning("Aviso", "Debe seleccionar un usuario antes de iniciar la actividad.")
        return

    # Autenticación de contraseña (ventana en primer plano)
    password = simpledialog.askstring("Autenticación",
                                      f"Ingrese contraseña para {usuario_actual}:",
                                      show="*", parent=root)
    if not password or not autenticar_usuario(usuario_actual, password):
        messagebox.showerror("Error", "Contraseña incorrecta.")
        return
    
    # Nombre de la actividad (ventana en primer plano)
    nombre = simpledialog.askstring("Iniciar actividad",
                                    "Nombre de la actividad:",
                                    parent=root)
    if not nombre:
        return

    # Registrar tiempo muerto si existía
    if inicio_tiempo_muerto:
        cursor.execute(
            "INSERT INTO registro (usuario, tipo, descripcion, inicio, fin) VALUES (?, ?, ?, ?, ?)",
            ("No aplica", "Tiempo muerto", "Sin actividad",
             inicio_tiempo_muerto.strftime("%Y-%m-%d %H:%M:%S"),
             datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        )
        conn.commit()
    
    actividad_actual = nombre
    inicio_actividad = datetime.now()
    cronometro_corriendo = True
    tiempo_transcurrido = timedelta()
    actualizar_cronometro()
    actualizar_tabla()

def pausar_actividad():
    global actividad_actual, usuario_actual, inicio_actividad, inicio_tiempo_muerto, cronometro_corriendo
    
    if not actividad_actual:
        messagebox.showwarning("Aviso", "No hay ninguna actividad en curso.")
        return
    
    cursor.execute(
        "INSERT INTO registro (usuario, tipo, descripcion, inicio, fin) VALUES (?, ?, ?, ?, ?)",
        (usuario_actual, "Actividad", actividad_actual,
         inicio_actividad.strftime("%Y-%m-%d %H:%M:%S"),
         datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    )
    conn.commit()
    
    inicio_tiempo_muerto = datetime.now()
    actividad_actual = None
    inicio_actividad = None
    cronometro_corriendo = False
    lbl_cronometro.config(text="00:00:00")
    actualizar_tabla()

def actualizar_cronometro():
    global tiempo_transcurrido
    
    if cronometro_corriendo and inicio_actividad:
        tiempo_transcurrido = datetime.now() - inicio_actividad
        horas, resto = divmod(int(tiempo_transcurrido.total_seconds()), 3600)
        minutos, segundos = divmod(resto, 60)
        lbl_cronometro.config(text=f"{horas:02}:{minutos:02}:{segundos:02}")
    
    root.after(1000, actualizar_cronometro)

def actualizar_tabla():
    for row in tabla.get_children():
        tabla.delete(row)
    
    cursor.execute("SELECT usuario, tipo, descripcion, inicio, fin FROM registro ORDER BY id DESC")
    for usuario, tipo, descripcion, inicio, fin in cursor.fetchall():
        if tipo == "Actividad":
            color = "success"
        else:
            color = "danger"
        tabla.insert("", "end", values=(usuario, tipo, descripcion, inicio, fin), tags=(color,))
    
    tabla.tag_configure("success", background="#d4f7d4")
    tabla.tag_configure("danger", background="#f7d4d4")

def exportar_excel():
    cursor.execute("SELECT usuario, tipo, descripcion, inicio, fin FROM registro ORDER BY id ASC")
    data = cursor.fetchall()
    df = pd.DataFrame(data, columns=["Usuario","Tipo", "Descripción", "Inicio", "Fin"])
    
    archivo = f"registro_actividades_EDT278_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    df.to_excel(archivo, index=False)

    # --- Estilos con openpyxl ---
    from openpyxl import load_workbook
    wb = load_workbook(archivo)
    ws = wb.active

    # Encabezados en negrita y centrados
    for col in range(1, ws.max_column + 1):
        celda = ws.cell(row=1, column=col)
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
        celda.alignment = Alignment(horizontal="center", vertical="center")

    # Colorear filas según tipo
    for row in range(2, ws.max_row + 1):
        tipo = ws.cell(row=row, column=2).value
        if tipo == "Actividad":
            fill_color = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")  # Verde claro
        else:
            fill_color = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")  # Rojo claro
        for col in range(1, ws.max_column + 1):
            ws.cell(row=row, column=col).fill = fill_color

    # Ajustar ancho de columnas automáticamente
    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max_length + 2  # +2 para espacio extra

    wb.save(archivo)
    messagebox.showinfo("Exportar", f"Datos exportados correctamente a {archivo}")

def confirmar_cierre():
    if actividad_actual:
        messagebox.showwarning(
            "Aviso",
            "No puedes cerrar el programa mientras haya una actividad en curso.\n\n"
            "Pausa la actividad antes de salir."
        )
        return
    else:
        root.destroy()

# ---------------------------
# INTERFAZ MODERNA
# ---------------------------
root = ttk.Window(themename="cosmo")
root.title("Registro de Uso de Equipos")

# Centrar ventana principal
centrar_ventana(root, 800, 700)

# Evitar cierre con actividad en curso
root.protocol("WM_DELETE_WINDOW", confirmar_cierre)

# Encabezado
lbl_titulo = ttk.Label(root, text="⏱ Registro de Uso de Equipos", font=("Segoe UI", 18, "bold"))
lbl_titulo.pack(pady=10)

# Selección de usuario
frame_usuario = ttk.Frame(root)
frame_usuario.pack(pady=5)

lbl_usuario = ttk.Label(frame_usuario, text="Seleccione usuario:", font=("Segoe UI", 12))
lbl_usuario.grid(row=0, column=0, padx=5)

combo_usuario = ttk.Combobox(frame_usuario, values=[u[0] for u in usuarios_disponibles], state="readonly", width=20)
combo_usuario.grid(row=0, column=1, padx=5)
combo_usuario.set("")

# Botones
frame_botones = ttk.Frame(root)
frame_botones.pack(pady=5)

btn_iniciar = ttk.Button(frame_botones, text="▶ Iniciar actividad", bootstyle=SUCCESS, command=iniciar_actividad)
btn_iniciar.grid(row=0, column=0, padx=5)

btn_pausar = ttk.Button(frame_botones, text="⏸ Pausar actividad", bootstyle=DANGER, command=pausar_actividad)
btn_pausar.grid(row=0, column=1, padx=5)

btn_exportar = ttk.Button(frame_botones, text="📤 Exportar a Excel", bootstyle=INFO, command=exportar_excel)
btn_exportar.grid(row=0, column=2, padx=5)

# Cronómetro
lbl_cronometro = ttk.Label(root, text="00:00:00", font=("Consolas", 36, "bold"), bootstyle=PRIMARY)
lbl_cronometro.pack(pady=15)

# Tabla
tabla = ttk.Treeview(root, columns=("Usuario", "Tipo", "Descripción", "Inicio", "Fin"), show="headings", height=15)
tabla.pack(fill="both", expand=True, padx=10, pady=10)

for col in ("Usuario", "Tipo", "Descripción", "Inicio", "Fin"):
    tabla.heading(col, text=col)
    tabla.column(col, width=150)

# ---------------------------
# Footer / Pie de página
# ---------------------------
footer = ttk.Label(
    root,
    text="Una aplicación de Delivery Technologies Laboratory SAS",
    font=("Segoe UI", 10, "italic"),
    bootstyle=SECONDARY
)
footer.pack(side="bottom", pady=5) 


# Inicialización
actualizar_tabla()
actualizar_cronometro()

root.mainloop()
