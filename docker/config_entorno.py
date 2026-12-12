# Reemplaza consolidado_v1/conection/config.py DENTRO DE LA IMAGEN: lee las conexiones de variables de entorno,
# así las credenciales no quedan en la imagen. Mismas claves que el config.py de escritorio.
import os


def _requerida(nombre):
    valor = os.environ.get(nombre)
    if not valor:
        raise RuntimeError(f"Falta la variable de entorno {nombre} (conexión al DWH / HANA).")
    return valor


POSTGRES = {
    "host": _requerida("PG_HOST"),
    "port": int(os.environ.get("PG_PORT", "5432")),
    "dbname": _requerida("PG_DATABASE"),
    "user": _requerida("PG_USER"),
    "password": _requerida("PG_PASSWORD"),
}

# Solo se usa en "Actualizar todo" (tabla resumen ddmrp_bodega). Si no se configura, esa tabla fallará
# al actualizarse, pero el resto de la aplicación funciona.
HANA = {
    "address": os.environ.get("HANA_HOST", ""),
    "port": int(os.environ.get("HANA_PORT", "30015")),
    "user": os.environ.get("HANA_USER", ""),
    "password": os.environ.get("HANA_PASSWORD", ""),
}
