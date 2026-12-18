
import ast
import os
import time
import threading
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import webbrowser

import pyautogui


# ==========================================================
# CONFIGURACION
# ==========================================================

pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.10

ARCHIVO = None
COORDENADAS = []
DETENER = threading.Event()
EJECUTANDO = False


# ==========================================================
# DETECTAR VARIABLES DE COORDENADAS
# ==========================================================

def leer_coordenadas(ruta):

    with open(ruta, "r", encoding="utf-8-sig") as archivo:
        codigo = archivo.read()

    arbol = ast.parse(codigo)

    resultados = []

    # Buscar asignaciones como:
    # LANZAR = (506, 300)
    # ESTADO = (185, 790)
    # FICHERO_SALIDA = (198, 641)

    for nodo in ast.walk(arbol):

        nombre = None
        valor_nodo = None

        if isinstance(nodo, ast.Assign):

            valor_nodo = nodo.value

            for destino in nodo.targets:

                if isinstance(destino, ast.Name):
                    nombre = destino.id
                    break

        elif isinstance(nodo, ast.AnnAssign):

            valor_nodo = nodo.value

            if isinstance(nodo.target, ast.Name):
                nombre = nodo.target.id

        if nombre is None or valor_nodo is None:
            continue

        try:
            valor = ast.literal_eval(valor_nodo)

        except (ValueError, TypeError):
            continue

        if not isinstance(valor, (tuple, list)):
            continue

        if len(valor) != 2:
            continue

        x, y = valor

        if (
            isinstance(x, bool)
            or isinstance(y, bool)
            or not isinstance(x, (int, float))
            or not isinstance(y, (int, float))
        ):
            continue

        if x < 0 or y < 0:
            continue

        resultados.append({
            "nombre": nombre,
            "x": int(x),
            "y": int(y),
            "linea": nodo.lineno,
            "cantidad": 1
        })

    # Ordenar según la posición en el archivo.
    resultados.sort(
        key=lambda item: item["linea"]
    )

    return resultados


# ==========================================================
# ACTUALIZAR LISTA
# ==========================================================

def actualizar_lista():

    lista.delete(0, tk.END)

    for i, item in enumerate(COORDENADAS):

        texto = (
            f"{i+1:03} | {item['nombre']} | "
            f"X={item['x']} | Y={item['y']} | "
            f"Clics={item['cantidad']} | "
            f"Línea={item['linea']}"
        )

        lista.insert(tk.END, texto)

    total = sum(
        item["cantidad"] for item in COORDENADAS
    )

    etiqueta_estado.config(
        text=(
            f"Coordenadas detectadas: {len(COORDENADAS)} | "
            f"Total de clics configurados: {total}"
        )
    )


# ==========================================================
# SELECCIONAR ARCHIVO
# ==========================================================

def seleccionar_archivo():

    global ARCHIVO, COORDENADAS

    ruta = filedialog.askopenfilename(
        title="Seleccionar archivo Python",
        filetypes=[("Archivos Python", "*.py")]
    )

    if not ruta:
        return

    try:

        resultados = leer_coordenadas(ruta)

    except Exception as e:

        messagebox.showerror(
            "Error al analizar archivo",
            str(e)
        )

        return

    ARCHIVO = ruta
    COORDENADAS = resultados

    etiqueta_archivo.config(
        text=os.path.basename(ruta)
    )

    actualizar_lista()

    if not resultados:

        messagebox.showwarning(
            "Sin coordenadas",
            "No se encontraron variables con coordenadas."
        )


# ==========================================================
# CONFIGURAR CANTIDAD DE CLICS
# ==========================================================

def editar_cantidad(event=None):

    seleccion = lista.curselection()

    if not seleccion:
        return

    indice = seleccion[0]

    item = COORDENADAS[indice]

    ventana_edicion = tk.Toplevel(ventana)

    ventana_edicion.title(
        "Configurar cantidad de clics"
    )

    ventana_edicion.geometry("330x200")
    ventana_edicion.resizable(False, False)
    ventana_edicion.transient(ventana)
    ventana_edicion.grab_set()

    ttk.Label(
        ventana_edicion,
        text=f"Coordenada: {item['nombre']}",
        font=("Arial", 11, "bold")
    ).pack(pady=10)

    ttk.Label(
        ventana_edicion,
        text=f"X={item['x']} | Y={item['y']}"
    ).pack()

    ttk.Label(
        ventana_edicion,
        text="Cantidad de clics:"
    ).pack(pady=(10, 3))

    entrada = ttk.Entry(
        ventana_edicion,
        width=15,
        justify="center"
    )

    entrada.insert(
        0,
        str(item["cantidad"])
    )

    entrada.pack()

    entrada.focus_set()
    entrada.select_range(0, tk.END)

    def guardar():

        try:

            cantidad = int(entrada.get())

            if cantidad < 1 or cantidad > 10000:
                raise ValueError

        except ValueError:

            messagebox.showerror(
                "Valor incorrecto",
                "Introduce un entero entre 1 y 10000.",
                parent=ventana_edicion
            )

            return

        COORDENADAS[indice]["cantidad"] = cantidad

        actualizar_lista()

        lista.selection_set(indice)

        ventana_edicion.destroy()

    ttk.Button(
        ventana_edicion,
        text="GUARDAR",
        command=guardar
    ).pack(pady=12)

    entrada.bind(
        "<Return>",
        lambda event: guardar()
    )


# ==========================================================
# RESTABLECER CLICS
# ==========================================================

def restablecer_clics():

    for item in COORDENADAS:
        item["cantidad"] = 1

    actualizar_lista()


# ==========================================================
# SELECCIONAR / DESELECCIONAR
# ==========================================================

def seleccionar_todas():

    lista.selection_set(0, tk.END)


def deseleccionar_todas():

    lista.selection_clear(0, tk.END)


# ==========================================================
# ABRIR GOOGLE CHROME EN GOOGLE
# ==========================================================

def abrir_google_chrome():

    posibles_rutas = [

        os.path.expandvars(
            r"%ProgramFiles%\Google\Chrome\Application\chrome.exe"
        ),

        os.path.expandvars(
            r"%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"
        ),

        os.path.expandvars(
            r"%LocalAppData%\Google\Chrome\Application\chrome.exe"
        )

    ]

    chrome = next(
        (ruta for ruta in posibles_rutas if os.path.exists(ruta)),
        None
    )

    if chrome:

        subprocess.Popen([
            chrome,
            "--new-tab",
            "https://www.google.com"
        ])

    else:

        webbrowser.open_new_tab(
            "https://www.google.com"
        )


# ==========================================================
# ACTUALIZAR ESTADO
# ==========================================================

def actualizar_estado(mensaje):

    ventana.after(
        0,
        lambda: etiqueta_estado.config(text=mensaje)
    )


# ==========================================================
# EJECUTAR PRUEBA
# ==========================================================

def ejecutar_prueba():

    global EJECUTANDO

    if EJECUTANDO:
        return

    if not ARCHIVO:

        messagebox.showwarning(
            "Atención",
            "Primero selecciona un archivo .py."
        )

        return

    indices = lista.curselection()

    if not indices:

        messagebox.showwarning(
            "Atención",
            "Selecciona las coordenadas que deseas ejecutar."
        )

        return

    seleccionadas = [
        COORDENADAS[i].copy()
        for i in indices
    ]

    total = sum(
        item["cantidad"] for item in seleccionadas
    )

    try:

        espera = float(entrada_espera.get())
        pausa = float(entrada_pausa.get())

        if espera < 0 or pausa < 0:
            raise ValueError

    except ValueError:

        messagebox.showerror(
            "Error",
            "Los tiempos deben ser positivos."
        )

        return

    confirmar = messagebox.askyesno(
        "Confirmar prueba",
        f"Coordenadas seleccionadas: {len(seleccionadas)}\n"
        f"Total de clics: {total}\n\n"
        "Se abrirá Google Chrome en Google.\n"
        "Los clics serán reales en la pantalla.\n\n"
        "¿Deseas continuar?"
    )

    if not confirmar:
        return

    DETENER.clear()
    EJECUTANDO = True

    boton_ejecutar.config(
        state="disabled"
    )

    hilo = threading.Thread(
        target=proceso_clics,
        args=(seleccionadas, espera, pausa),
        daemon=True
    )

    hilo.start()


def proceso_clics(seleccionadas, espera, pausa):

    global EJECUTANDO

    try:

        # Abrir Google Chrome.
        abrir_google_chrome()

        # Esperar a que Chrome esté listo.
        tiempo_final = time.monotonic() + espera

        while time.monotonic() < tiempo_final:

            if DETENER.is_set():
                return

            segundos = max(
                0,
                int(tiempo_final - time.monotonic())
            )

            actualizar_estado(
                f"Preparando Google Chrome... {segundos} segundos"
            )

            if DETENER.wait(0.2):
                return

        ancho, alto = pyautogui.size()

        # Ejecutar solo las coordenadas seleccionadas.
        for numero, item in enumerate(seleccionadas, start=1):

            if DETENER.is_set():
                break

            x = item["x"]
            y = item["y"]
            cantidad = item["cantidad"]

            if not (0 <= x < ancho and 0 <= y < alto):

                actualizar_estado(
                    f"Coordenada fuera de pantalla: {x}, {y}"
                )

                break

            for repeticion in range(cantidad):

                if DETENER.is_set():
                    break

                actualizar_estado(
                    f"Coordenada {numero}/{len(seleccionadas)} | "
                    f"{item['nombre']} | "
                    f"Clic {repeticion+1}/{cantidad} | "
                    f"X={x}, Y={y}"
                )

                pyautogui.click(x, y)

                if DETENER.wait(pausa):
                    break

        if DETENER.is_set():

            actualizar_estado(
                "Prueba detenida."
            )

        else:

            actualizar_estado(
                "Prueba finalizada correctamente."
            )

    except pyautogui.FailSafeException:

        actualizar_estado(
            "Prueba detenida por seguridad."
        )

    except Exception as e:

        actualizar_estado(
            f"Error: {e}"
        )

    finally:

        EJECUTANDO = False

        ventana.after(
            0,
            lambda: boton_ejecutar.config(state="normal")
        )


# ==========================================================
# DETENER
# ==========================================================

def detener_prueba():

    DETENER.set()

    etiqueta_estado.config(
        text="Deteniendo ejecución..."
    )


# ==========================================================
# INTERFAZ GRAFICA
# ==========================================================

ventana = tk.Tk()

ventana.title(
    "Probador de Coordenadas RPA"
)

ventana.geometry("1100x700")
ventana.minsize(850, 550)

contenedor = ttk.Frame(
    ventana,
    padding=15
)

contenedor.pack(
    fill="both",
    expand=True
)


# TITULO

ttk.Label(
    contenedor,
    text="PROBADOR DE COORDENADAS RPA",
    font=("Arial", 18, "bold")
).pack(pady=10)


# SELECCIONAR ARCHIVO

ttk.Button(
    contenedor,
    text="SELECCIONAR ARCHIVO PY",
    command=seleccionar_archivo
).pack(fill="x", pady=5)

etiqueta_archivo = ttk.Label(
    contenedor,
    text="Ningún archivo seleccionado"
)

etiqueta_archivo.pack(pady=5)


# LISTA DE COORDENADAS

ttk.Label(
    contenedor,
    text=(
        "COORDENADAS DETECTADAS | "
        "DOBLE CLIC PARA CONFIGURAR LA CANTIDAD:"
    )
).pack(anchor="w", pady=(10, 5))

marco_lista = ttk.Frame(contenedor)
marco_lista.pack(fill="both", expand=True)

barra = ttk.Scrollbar(marco_lista)
barra.pack(side="right", fill="y")

lista = tk.Listbox(
    marco_lista,
    selectmode=tk.EXTENDED,
    font=("Consolas", 10),
    yscrollcommand=barra.set,
    height=17
)

lista.pack(
    side="left",
    fill="both",
    expand=True
)

barra.config(command=lista.yview)

lista.bind(
    "<Double-Button-1>",
    editar_cantidad
)


# BOTONES DE SELECCION

marco_seleccion = ttk.Frame(contenedor)
marco_seleccion.pack(fill="x", pady=8)

ttk.Button(
    marco_seleccion,
    text="Seleccionar todas",
    command=seleccionar_todas
).pack(side="left", padx=4)

ttk.Button(
    marco_seleccion,
    text="Deseleccionar todas",
    command=deseleccionar_todas
).pack(side="left", padx=4)

ttk.Button(
    marco_seleccion,
    text="Restablecer todos a 1 clic",
    command=restablecer_clics
).pack(side="left", padx=4)


# CONFIGURACION DE TIEMPOS

marco_tiempos = ttk.LabelFrame(
    contenedor,
    text="Configuración de ejecución",
    padding=10
)

marco_tiempos.pack(fill="x", pady=8)

ttk.Label(
    marco_tiempos,
    text="Espera inicial (segundos):"
).grid(row=0, column=0, sticky="w")

entrada_espera = ttk.Entry(
    marco_tiempos,
    width=10
)

entrada_espera.insert(0, "8")

entrada_espera.grid(
    row=0,
    column=1,
    padx=10
)

ttk.Label(
    marco_tiempos,
    text="Pausa entre clics (segundos):"
).grid(row=0, column=2, sticky="w")

entrada_pausa = ttk.Entry(
    marco_tiempos,
    width=10
)

entrada_pausa.insert(0, "0.5")

entrada_pausa.grid(
    row=0,
    column=3,
    padx=10
)


# EJECUCION

marco_ejecucion = ttk.Frame(contenedor)
marco_ejecucion.pack(fill="x", pady=10)

boton_ejecutar = ttk.Button(
    marco_ejecucion,
    text="EJECUTAR COORDENADAS SELECCIONADAS",
    command=ejecutar_prueba
)

boton_ejecutar.pack(
    side="left",
    fill="x",
    expand=True,
    padx=5
)

ttk.Button(
    marco_ejecucion,
    text="DETENER",
    command=detener_prueba
).pack(side="left", padx=5)


# ESTADO

etiqueta_estado = ttk.Label(
    contenedor,
    text="Esperando archivo...",
    font=("Arial", 10, "bold")
)

etiqueta_estado.pack(pady=8)


# AVISO

ttk.Label(
    contenedor,
    text=(
        "El RPA original no se ejecuta. "
        "Todas las coordenadas comienzan con 1 clic. "
        "Puedes modificar individualmente su cantidad. "
        "Los clics actúan sobre la ventana activa."
    ),
    foreground="gray",
    wraplength=1000
).pack(pady=5)


ventana.mainloop()
