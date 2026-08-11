# Definición estándar de versión en el archivo __init__.py
__version__ = "1.0.0"

def obtener_version():
    """
    Función que retorna la versión actual del módulo.
    
    Returns:
        str: Cadena de texto con la versión en formato Semantic Versioning (MAJOR.MINOR.PATCH).
    """
    return __version__

# Ejemplo de uso en consola o scripts externos
if __name__ == "__main__":
    print(f"Versión actual del proyecto: {obtener_version()}")