import pandas as pd
import os

# 1. Parámetros
archivo = 'Dependientes_1.xlsx'
salida = 'coincidencias_dependientes.xlsx'

# 2. Comprueba que el archivo exista y muestra las hojas
print(f"¿Existe '{archivo}'? ->", os.path.exists(archivo))
xls = pd.ExcelFile(archivo)
print("Hojas disponibles:", xls.sheet_names)

# 3. Carga las hojas
df1 = xls.parse('Sheet - 1')
df2 = xls.parse('Empleados')

# 4. Muestra qué columnas lee cada hoja
print("Columnas en Sheet - 1:", df1.columns.tolist())
print("Columnas en empleados:", df2.columns.tolist())

# 5. Normaliza posibles espacios y tipos
df1.columns = df1.columns.str.strip()
df2.columns = df2.columns.str.strip()
df1['ID de empleado'] = df1['ID de empleado'].astype(str).str.strip()
df2['dni'] = df2['dni'].astype(str).str.strip()

# 6. Filtra coincidencias
mask = df1['ID de empleado'].isin(df2['dni'])
print("Número de coincidencias encontradas:", mask.sum())

coincidencias = df1[mask]

# 7. Guarda si hay algo que guardar
if not coincidencias.empty:
    with pd.ExcelWriter(salida, engine='xlsxwriter') as writer:
        coincidencias.to_excel(writer, sheet_name='Coincidencias', index=False)
    print(f"✅ Fichero generado: {salida}")
else:
    print("⚠️ No se encontraron coincidencias. No se creó ningún fichero.")
