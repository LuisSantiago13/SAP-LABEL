import pyodbc

conn_str = (
    "DRIVER={ODBC Driver 18 for SQL Server};"
    "SERVER=10.20.10.6;"
    "DATABASE=PVLSAP;"
    "UID=NicelabelDB;"
    "PWD=Papal0apan;"
    "Encrypt=yes;"
    "TrustServerCertificate=yes;"
    "Connection Timeout=30;"
)

# Datos completos con columnas obligatorias
datos = [
    ("9000000", "1-05495-DOJ1", "1000", "OPEN"),
]

try:
    conn = pyodbc.connect(conn_str)
    cursor = conn.cursor()

    query = """
    INSERT INTO dbo.Z_ProdOrder
    (AUFNR, SAPMaterialNo, Plant_WERKS, Status)
    VALUES (?, ?, ?, ?)
    """

    cursor.executemany(query, datos)
    conn.commit()

    print("✅ Datos insertados correctamente.")

except Exception as e:
    print("❌ Error:")
    print(e)

finally:
    try:
        cursor.close()
        conn.close()
    except:
        pass