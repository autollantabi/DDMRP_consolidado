"""
Configuración de conexiones a bases de datos (DDMRP) - EJEMPLO.

Copiar este archivo como config.py (en esta misma carpeta) y poner los datos reales.
config.py NO se sube a GitHub (está en .gitignore); este ejemplo sí.
"""

# ---------------------------------------------------------------------------
# SQL Server -> DWH (origen)
# ---------------------------------------------------------------------------
SQLSERVER = {
    "driver":   "ODBC Driver 17 for SQL Server",
    "server":   "servidor_sql",
    "database": "nombre_base",
    "user":     "usuario",
    "password": "contraseña",
}

# ---------------------------------------------------------------------------
# PostgreSQL -> dwh (destino)
# ---------------------------------------------------------------------------
POSTGRES = {
    "host":     "servidor_postgres",
    "port":     5432,
    "dbname":   "nombre_base",
    "user":     "usuario",
    "password": "contraseña",
}


# ---------------------------------------------------------------------------
# SAP HANA (SAP Business One) -> origen de stock por bodega
# ---------------------------------------------------------------------------
HANA = {
    "address":  "servidor_hana",
    "port":     4444,
    "user":     "usuario",
    "password": "contraseña",
}


def sqlserver_conn_str(cfg=SQLSERVER):
    """Cadena de conexión ODBC para pyodbc."""
    return (
        f"DRIVER={{{cfg['driver']}}};"
        f"SERVER={cfg['server']};"
        f"DATABASE={cfg['database']};"
        f"UID={cfg['user']};PWD={cfg['password']};"
    )
