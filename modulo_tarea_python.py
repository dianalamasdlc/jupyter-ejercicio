# ANTES DE LEER ESTE CÓDIGO LA AUTORA QUIERE SEÑALAR QUE ELLA RECONOCE QUE EXISTE CÓDIGO MUY SIMILAR QUE PODRÍA SER REUTILIZADO PERO ESTO ES LO MEJOR QUE HA SABIDO HACER Y ESPERA QUE EL LECTOR LO DISFRUTE :)


# LIBRERIAS UTILIZADAS

import random
import getpass
import openpyxl
from IPython.display import clear_output
import os
import winsound
import matplotlib.pyplot as plt


# VARIABLES CON LA RUTA DE EXCEL GUARDADA Y PARA ABRIR EL DOCUMENTO

ruta_excel = "C:/EjerciciosPython/estadisticas.xlsx" # Ruta donde se guardará el archivo excel con las estadísticas

if os.path.exists(ruta_excel): # Comprueba si el archivo excel ya existe en esa ruta
    excel = openpyxl.load_workbook(ruta_excel) # Si existe, lo abre para poder leer y guardar partidas

else:
    excel = openpyxl.Workbook() # Si no existe, crea un nuevo archivo excel

    hoja1 = excel.active # Accede a la hoja que se crea por defecto
    hoja1.title = "Solitario" # Cambia el nombre de la hoja a Solitario
    hoja1.append(["Jugador", "Intentos", "Resultado", "Dificultad"]) # Añade la fila de títulos para las estadísticas del modo solitario

    hoja2 = excel.create_sheet("Multijugador") # Crea una segunda hoja llamada Multijugador
    hoja2.append(["J1", "J2", "Intentos", "Ganador", "Dificultad"]) # Añade la fila de títulos para las estadísticas del modo multijugador

    excel.save(ruta_excel) # Guarda el archivo excel que se ha creado en la ruta indicada


# SONIDOS

def sonido_menu():
    winsound.Beep(500,250)
    winsound.Beep(700,250)
    winsound.Beep(900,250)
    winsound.Beep(1100,400)


def sonido_victoria():
    winsound.Beep(523,200)
    winsound.Beep(659,200)
    winsound.Beep(784,220)
    winsound.Beep(1046,250)
    winsound.Beep(1318,300)


def sonido_derrota():
    winsound.Beep(600,200)
    winsound.Beep(500,200)
    winsound.Beep(400,200)
    winsound.Beep(300,350)
    
    
# COLORES

NEGRO = "\033[0m"
ROSA = "\033[38;2;255;183;197m"
LAVANDA = "\033[38;2;200;162;255m"
AZUL = "\033[38;2;160;231;229m"
MENTA = "\033[38;2;180;248;200m"
MELOCOTON = "\033[38;2;255;214;165m"
MORADO = "\033[38;2;157;78;221m"
ROSA_NEON = "\033[38;2;255;110;199m"
AZUL_ELECTRICO = "\033[38;2;106;141;255m"
AZUL_MARINO = "\033[38;2;10;30;120m"
FRAMBUESA = "\033[38;2;220;20;60m"
DORADO = "\033[38;2;255;190;0m"


def limpiar_pantalla(): # Función que limpia la pantalla para que solo se vea el contenido actual

    try:
        clear_output(wait=True) # Intenta usar clear_output para limpiar la pantalla en Jupyter
    except:
        os.system("cls" if os.name == "nt" else "clear") # Si falla (porque no es Jupyter), limpia la terminal usando el comando del sistema operativo


# MENÚ PRINCIPAL

def mostrar_menu():

    limpiar_pantalla() # Limpia la pantalla antes de mostrar el menú
    
    sonido_menu()

    # Visuales
    
    print("\n" * 2)

    titulo = "👾🎮  ARCADE  🎮👾"
    ancho_titulo = len(titulo)
    diamantes = "◆" * ancho_titulo

    print(MORADO + diamantes)
    print(DORADO + titulo)
    print(MORADO + diamantes)

    print()

    print(MENTA + "1. PARTIDA DE 1 JUGADOR" + NEGRO)
    print(AZUL + "2. PARTIDA DE 2 JUGADORES" + NEGRO)
    print(AZUL_ELECTRICO + "3. ESTADÍSTICAS" + NEGRO)
    print(AZUL_MARINO + "4. SALIR" + NEGRO)

    print("\n" * 2)

    try:

        print(LAVANDA + "¿A QUÉ TE APETECE JUGAR HOY?" + NEGRO) # Pregunta al jugador qué quiere hacer

        respuesta = int(input("➡️ "))

        if respuesta == 1:
            sub_menu_solitario() # Llama a funciones en función de la opción escogida

        elif respuesta == 2:
            sub_menu_multijugador()

        elif respuesta == 3:
            submenu_estadisticas()

        elif respuesta == 4:
            salir()
            return False

        else: # Si introduce un número que no corresponde a ninguna opción
            input("Opción no válida, pulsa ENTER para volver a intentarlo") # Pausa el programa hasta que el usuario pulse ENTER

    except ValueError: # Si el usuario introduce algo que no es un número
        
        input("Opción no válida, pulsa ENTER para volver a intentarlo")



def pedir_nombre(): # Función reutilizable para pedir el nombre del jugador

    nombre = input().strip() # Pide el nombre al jugador y elimina los espacios al principio y al final

    while nombre == "": # Mientras el nombre esté vacío (por ejemplo si el jugador pulsa solo Enter o escribe espacios) no se puede avanzar
        print(FRAMBUESA + "Necesitas un nombre" + NEGRO)
        nombre = input("➡️Otra vez").strip()

    return nombre # Cuando el nombre es válido, lo devuelve para poder usarlo en el programa


# SUBMENÚS DIFICULTADES

def mostrar_dificultades():

    print("\n")
    print(ROSA + "1. FÁCIL - 20 INTENTOS" + NEGRO)
    print(ROSA_NEON + "2. MEDIO - 12 INTENTOS" + NEGRO)
    print(FRAMBUESA + "3. DIFÍCIL - 5 INTENTOS" + NEGRO)
    print(LAVANDA + "4. VOLVER" + NEGRO)
    
def sub_menu_solitario():

    limpiar_pantalla()
    
    print("\n")
    print(AZUL + "👤 JUGADOR 1, introduce tu nombre: " + NEGRO)
    
    nombre_J1 = pedir_nombre() # Se llama a la función de pedir nombre

    limpiar_pantalla()

    opcion = "" # Se pone una variable para poder darle valores

    while opcion != "4": # El menú se repite mientras no se elija volver

        limpiar_pantalla()
        
        mostrar_dificultades()

        opcion = input("➡️ ")

        while opcion not in ["1", "2", "3", "4"]: # Se asegura que la opción elegida esté dentro de las mostradas
            print(FRAMBUESA + "⚠️ Opción no válida" + NEGRO)
            input("Pulsa ENTER para continuar...")
            limpiar_pantalla()
            mostrar_dificultades()
            opcion = input("➡️ ")

        if opcion == "1":
            modo_solitario(20, nombre_J1, "Fácil") # Se llama a la función con los distintos parámetros según la opción
            break

        elif opcion == "2":
            modo_solitario(12, nombre_J1, "Medio")
            break

        elif opcion == "3":
            modo_solitario(5, nombre_J1, "Difícil")
            break



def sub_menu_multijugador(): # Código parecido al submenú solitario
    
    limpiar_pantalla()
    
    print("\n")
    print(AZUL + "👤 JUGADOR 1, introduce tu nombre: " + NEGRO)
    nombre_J1 = pedir_nombre()
    
    print("\n")
    print(ROSA + "👤 JUGADOR 2, introduce tu nombre: " + NEGRO)
    nombre_J2 = pedir_nombre()

    limpiar_pantalla()

    opcion = ""

    while opcion != "4":

        limpiar_pantalla()

        mostrar_dificultades()

        opcion = input("➡️ ")

        while opcion not in ["1", "2", "3", "4"]:
            print(FRAMBUESA + "⚠️ Opción no válida" + NEGRO)
            input("Pulsa ENTER para continuar...")
            limpiar_pantalla()
            mostrar_dificultades()
            opcion = input("➡️ ")

        if opcion == "1":
            limpiar_pantalla()
            modo_multijugador(20, nombre_J1, nombre_J2, "Fácil")
            break

        elif opcion == "2":
            limpiar_pantalla()
            modo_multijugador(12, nombre_J1, nombre_J2, "Medio")
            break

        elif opcion == "3":
            limpiar_pantalla()
            modo_multijugador(5, nombre_J1, nombre_J2, "Difícil")
            break



# EL JUEGO

def modo_solitario(max_intentos, nombre_J1, dificultad): # Recibe los parámetros elegidos

    limpiar_pantalla()

    numero = random.randint(1, 1000) # Genera un número aleatorio entre 1 y 1000

    contador_de_intentos = 0 # Variable que cuenta cuántos intentos ha usado el jugador

    while contador_de_intentos < max_intentos: # El juego continúa mientras el jugador no supere el número máximo de intentos

        limpiar_pantalla()

        contador_de_intentos += 1 # Aumenta el contador de intentos

        # Visuales
        
        print("\n")
        print(LAVANDA + f"🎯 Intento {contador_de_intentos} / {max_intentos}" + NEGRO)
        print("Intenta adivinar un número entre 1 y 1000")

        try: # Se convierte lo que introduce el jugador a número entero

            prueba = int(input("👉 ")) # El jugador introduce el número

            if prueba < 1 or prueba > 1000: # Comprueba que el número esté dentro del rango permitido

                print("Tiene que ser entre 1 y 1000")
                input("Pulsa ENTER para continuar...")
                contador_de_intentos -= 1 # Restamos un intento para que no cuente
                continue # Vuelve a empezar el bucle

            if numero == prueba: # Si el número es correcto, el jugador gana

                print(AZUL_MARINO + f"🏆 ¡Has ganado en el intento {contador_de_intentos}! 🎉" + NEGRO)
                sonido_victoria()
                guardar_solitario(excel, nombre_J1, contador_de_intentos, "Ganado", dificultad) # Guarda el resultado de la partida en el excel
                input("Pulsa ENTER para volver al menú principal...")
                break # Sale del bucle y termina la partida
            
            if contador_de_intentos == max_intentos: # Si el jugador ha usado el último intento y no ha acertado

                print(MORADO + f"💔 Has perdido. El número era {numero}" + NEGRO)
                sonido_derrota()
                guardar_solitario(excel, nombre_J1, contador_de_intentos, "Perdido", dificultad) # Guarda la partida como perdida
                input("Pulsa ENTER para volver al menú principal...")
                break # Termina la partida
            
            if numero < prueba: # Si el número introducido es mayor que el número secreto

                print(MENTA + "Es menor" + NEGRO)

            else: # Si el número introducido es menor que el número secreto

                print(MELOCOTON + "Es mayor" + NEGRO)

            input("Pulsa ENTER para continuar...") # Pausa antes de pasar al siguiente intento

        except ValueError: # Si el jugador introduce algo que no es un número

            print("Eso no es un número")
            input("Pulsa ENTER para continuar...")
            contador_de_intentos -= 1 # Se resta el intento para que no cuente


def modo_multijugador(max_intentos, nombre_J1, nombre_J2, dificultad): # Código parecido al modo solitario

    numero = getpass.getpass(f"{nombre_J1}, escribe el número secreto (1-1000): ") # El jugador 1 introduce el número secreto y getpass lo oculta para que el jugador 2 no lo vea

    while not numero.isdigit() or int(numero) < 1 or int(numero) > 1000: # Se comprueba que el número sea un número y que esté en el rango

        print("El número debe estar entre 1 y 1000")
        input("Pulsa ENTER para continuar...")
        numero = getpass.getpass(f"{nombre_J1}, escribe el número secreto (1-1000): ")

    numero = int(numero)

    limpiar_pantalla() # Limpia la pantalla después de introducir el número secreto para que el jugador 2 no pueda verlo

    contador = 0

    while contador < max_intentos:

        limpiar_pantalla()

        contador += 1

        print("\n")
        print(LAVANDA + f"🎯 Intento {contador} / {max_intentos}" + NEGRO)

        try:

            prueba = int(input(f"{nombre_J2}, intenta adivinar: "))

            if prueba < 1 or prueba > 1000:

                print("El número debe estar entre 1 y 1000")
                input("Pulsa ENTER para continuar...")
                contador -= 1
                continue

            if numero == prueba: # Si el jugador 2 acierta el número secreto

                print(MENTA + f"🏆 ¡{nombre_J2} ha ganado! 🎉" + NEGRO)
                sonido_victoria()
                guardar_multijugador(excel, nombre_J1, nombre_J2, contador, nombre_J2, dificultad) # Guarda el resultado
                input("Pulsa ENTER para volver al menú principal...")
                break

            if contador == max_intentos:

                print(ROSA_NEON + f"💔 {nombre_J2} no lo consiguió. El número era {numero}" + NEGRO)
                sonido_derrota()
                print(MELOCOTON + f"🏆 Gana {nombre_J1}" + NEGRO) # El ganador es el jugador que puso el número
                guardar_multijugador(excel, nombre_J1, nombre_J2, contador, nombre_J1, dificultad) # Guarda la partida indicando que gana el jugador 1
                input("Pulsa ENTER para volver al menú principal...")
                break

            if numero < prueba:

                print(MENTA + "Es menor" + NEGRO)

            else:

                print(MELOCOTON + "Es mayor" + NEGRO)

            input("Pulsa ENTER para continuar...")

        except ValueError:

            print("Eso no es un número")
            input("Pulsa ENTER para continuar...")
            contador -= 1



# GUARDAR ESTADÍSTICAS

def guardar_solitario(excel, nombre_J1, intentos, resultado, dificultad): # La variable de excel está al principio del módulo

    hoja = excel["Solitario"] # Accede a la hoja llamada "Solitario"

    hoja.append([nombre_J1, intentos, resultado, dificultad]) # Añade una nueva fila al final de la hoja con los datos de la partida

    excel.save(ruta_excel) # Guarda los cambios en el archivo excel

    
def guardar_multijugador(excel, nombre_J1, nombre_J2, intentos, ganador, dificultad):

    hoja = excel["Multijugador"]

    hoja.append([nombre_J1, nombre_J2, intentos, ganador, dificultad])

    excel.save(ruta_excel)



# OPCIÓN 3, SUBMENÚ ESTADÍSTICAS

def submenu_estadisticas():

    opcion = "" # Inicializamos la variable

    while opcion != "4": # El menú se repite mientras no se elija volver

        limpiar_pantalla()

        # Visuales
        
        print("\n")
        print(MENTA + "1. SOLITARIO" + NEGRO)
        print(AZUL + "2. MULTIJUGADOR" + NEGRO)
        print(LAVANDA + "3. GRÁFICO" + NEGRO)
        print(MORADO + "4. VOLVER" + NEGRO)
        opcion = input("➡️ ")

        if opcion == "1":
            mostrar_estadisticas_solitario()

        elif opcion == "2":
            mostrar_estadisticas_multijugador()

        elif opcion == "3":
            grafico()

    
def mostrar_estadisticas_solitario():

    limpiar_pantalla()

    hoja = excel["Solitario"] # Accede a la hoja llamada Solitario

    filas = list(hoja.iter_rows(values_only=True)) # Guarda todas las filas de la hoja en una lista
    ultimas = filas[-5:][::-1] # Selecciona solo las últimas 5 partidas guardadas y las muestra al revés, la última partida arriba

    print(MORADO + "\n🎯 ESTADÍSTICAS SOLITARIO\n" + NEGRO) # Visuales
    print(AZUL + f"{'Jugador':<12}{'Intentos':<12}{'Resultado':<12}{'Dificultad':<12}" + NEGRO)
    print("-" * 48) # 12*4

    for fila in ultimas: # Recorre las últimas partidas y muestra cada una
        print(f"{fila[0]:<12}{fila[1]:<12}{fila[2]:<12}{fila[3]:<12}") # Muestra los datos alineados en columnas

    input("\nPulsa ENTER para volver...") # Para el programa hasta que se pulse ENTER


def mostrar_estadisticas_multijugador():
    
    limpiar_pantalla()

    hoja = excel["Multijugador"]

    filas = list(hoja.iter_rows(values_only=True))
    ultimas = filas[-5:][::-1]

    print(MORADO + "\n🎮 ESTADÍSTICAS MULTIJUGADOR\n" + NEGRO)
    print(AZUL + f"{'J1':<12}{'J2':<12}{'Intentos':<12}{'Ganador':<12}{'Dificultad':<12}" + NEGRO)
    print("-" * 60) # 12*5

    for fila in ultimas:
        print(f"{fila[0]:<12}{fila[1]:<12}{fila[2]:<12}{fila[3]:<12}{fila[4]:<12}")

    input("\nPulsa ENTER para volver...")


def grafico(): # Función que genera un gráfico con el número de partidas jugadas en cada dificultad y modo

    limpiar_pantalla()

    hoja_s = excel["Solitario"] # Accede a la hoja Solitario del excel
    filas_s = list(hoja_s.iter_rows(values_only=True)) # Convierte todas las filas de la hoja en una lista

    facil_s = 0 # Contador de partidas en dificultad fácil en modo solitario
    medio_s = 0
    dificil_s = 0

    for fila in filas_s[1:]: # Recorre todas las filas excepto la primera que son los encabezados

        if fila[3] == "Fácil": # Si la dificultad de la partida es fácil (columna 4 en el excel)
            facil_s += 1 # Se suma una a fácil

        elif fila[3] == "Medio":
            medio_s += 1

        elif fila[3] == "Difícil":
            dificil_s += 1

    hoja_m = excel["Multijugador"] # Accede a la hoja Multijugador del excel, lo mismo que con solitario
    filas_m = list(hoja_m.iter_rows(values_only=True))

    facil_m = 0 # Contadores
    medio_m = 0
    dificil_m = 0

    for fila in filas_m[1:]: # Recorre todas las filas excepto los encabezados

        if fila[4] == "Fácil": # Comprueba la dificultad de la partida (columna 5 en el excel)
            facil_m += 1 # Aumenta el contador de fácil

        elif fila[4] == "Medio":
            medio_m += 1

        elif fila[4] == "Difícil":
            dificil_m += 1

    categorias = ["FácilSolit", "MedioSolit", "DifícilSolit","FácilMultij", "MedioMultij", "DifícilMultij"] # Etiquetas del eje horizontal del gráfico

    valores = [facil_s, medio_s, dificil_s, facil_m, medio_m, dificil_m] # Valores de cada barra del gráfico

    colores = ["pink", "violet", "purple", "lightblue", "deepskyblue", "blue"] # Color de cada barra (rosas para solitario, azules para multijugador)

    plt.bar(categorias, valores, color=colores) # Crea el gráfico de barras con las categorías y sus valores

    plt.title("Dificultades jugadas") # Título del gráfico
    plt.ylabel("Número de partidas") # Etiqueta del eje vertical

    plt.show() # Muestra el gráfico

    input("\nPulsa ENTER para volver...")


    
# OPCIÓN 4, SALIR

def salir():

    limpiar_pantalla()
    
    print(AZUL_ELECTRICO + "\n♠️ GRACIAS POR JUGAR ♠️\n" + NEGRO)



# TODO EL JUEGO ESTÁ GUARDADO AQUÍ

def principal(): # Función principal que controla el flujo del programa

    while True: # Mantiene el juego funcionando hasta que el usuario decida salir

        resultado = mostrar_menu() # Muestra el menú principal y guarda lo que devuelve la función

        if resultado == False: # Si el menú devuelve False significa que el usuario eligió salir
            
            break # Rompe el bucle y termina el programa

    excel.close() # Cierra el archivo excel al finalizar el programa
