while True:
    print("Hola Mundo")
    respuesta = input("¿Continuar? (s/n): ").strip().lower()
    if respuesta != 's':
        print("Adiós")
        break
