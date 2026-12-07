# =============================================================================
# DDMRP CONSOLIDADO v1 - TABLAS RESUMEN (botón "Actualizar todo")
#
# Corre las tablas resumen del DDMRP en el MISMO orden que master_llantas.py (lista PROCESOS),
# sin usar master_llantas.py. Solo las tablas resumen: NO carga core.ddmrp_llantas (el consolidado
# v1 no la usa).
#
# Lo usan la ventana de escritorio y la web (botón "Actualizar todo"). También se puede ejecutar solo:
#     python ddmrp_v1_tablas_resumen.py
#
# Los scripts de cada tabla están en consolidado_v1\tablas_resumen\ y la conexión en
# consolidado_v1\conection\config.py.
# Si en master_llantas.py se agrega, quita o cambia de orden una tabla resumen, cambiarlo también aquí.
# =============================================================================
import logging
import sys
import time
from pathlib import Path

CARPETA_V1 = Path(__file__).resolve().parent                        # ...\consolidado_v1
sys.path.insert(0, str(CARPETA_V1 / "conection"))                    # config.py (conexión al DWH)
sys.path.insert(0, str(CARPETA_V1 / "tablas_resumen"))               # scripts de las tablas resumen

import ddmrp_abc
import ddmrp_bodega
import ddmrp_inventario
import ddmrp_medidas_top
import ddmrp_proveedor_item
import ddmrp_proveedores_dlt
import ddmrp_ventas_picos

log = logging.getLogger("tablas_resumen_v1")

# Tablas resumen, en el orden de master_llantas.PROCESOS
PROCESOS = [
    ("ddmrp_bodega", ddmrp_bodega.ejecutar),
    ("ddmrp_inventario", ddmrp_inventario.ejecutar),
    ("ddmrp_ventas_picos", ddmrp_ventas_picos.ejecutar),
    #("ddmrp_proveedores", ddmrp_proveedores.ejecutar),          # también comentada en master_llantas.py
    ("ddmrp_proveedores_dlt", ddmrp_proveedores_dlt.ejecutar),
    ("ddmrp_proveedor_item", ddmrp_proveedor_item.ejecutar),     # proveedor 1 y 2 por ítem
    ("ddmrp_medidas_top", ddmrp_medidas_top.ejecutar),
    ("ddmrp_abc", ddmrp_abc.ejecutar),
]


def actualizar(avance=None):
    """Corre todas las tablas resumen en orden. Como master_llantas.py: si una falla sigue con las demás
    y al final avisa. avance(n, total, nombre) se llama antes de cada una.
    Devuelve [(nombre, error)] de las que fallaron (vacío = todo bien)."""
    fallidos = []
    for n, (nombre, ejecutar) in enumerate(PROCESOS, start=1):
        if avance:
            avance(n, len(PROCESOS), nombre)
        log.info("=== Inicio %s ===", nombre)
        inicio = time.time()
        try:
            ejecutar()
            log.info("=== Fin %s (%.1f s) ===", nombre, time.time() - inicio)
        except Exception as error:
            log.exception("=== Error en %s ===", nombre)
            fallidos.append((nombre, str(error)))
    return fallidos


def main():
    logging.basicConfig(level=logging.INFO, format="%(asctime)s | %(levelname)s | %(message)s")
    fallidos = actualizar()
    if fallidos:
        log.error("Terminó con errores en: %s", ", ".join(n for n, _ in fallidos))
        sys.exit(1)
    log.info("Todas las tablas resumen terminaron correctamente")


if __name__ == "__main__":
    main()
