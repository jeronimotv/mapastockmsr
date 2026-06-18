# mapastock.py — Instrucciones de uso

## Requisitos del sistema

- Python 3.8 o superior
- Acceso de escritura en la carpeta donde se encuentra el script

---

## Instalación de dependencias

### Opción A — Instalación automática (recomendada)

El propio script comprueba e instala sus dependencias al arrancar.
Simplemente ejecútalo normalmente; si falta algún paquete lo instalará solo.

### Opción B — Instalación manual

```bash
pip install -r requirements.txt
```

Para el modo DB2 (opcional):

```bash
pip install ibm_db
```

> **Nota:** `ibm_db` requiere el IBM Data Server Driver instalado en el sistema.
> Descárgalo desde: https://www.ibm.com/support/pages/db2-jdbc-driver-versions-and-downloads

---

## Ficheros de entrada y salida

| Fichero                | Descripción                                      |
|------------------------|--------------------------------------------------|
| `foto-stock.xlsx`      | Fichero de entrada con la columna `Posición`     |
| `posiciones.xlsx`      | Salida con cada posición desglosada en columnas  |
| `rangoposiciones.xlsx` | Salida con rangos resumidos de posiciones        |

Todos los ficheros se esperan/crean en la misma carpeta que el script.

---

## Modos de uso

### Modo local (sin DB2)

Lee `foto-stock.xlsx` y genera `posiciones.xlsx` y `rangoposiciones.xlsx`.

```bash
python mapastock.py
```

### Modo DB2

Extrae datos directamente de la tabla `SCHEMA.POSICION` de una base de datos DB2,
los vuelca en `foto-stock.xlsx` y continúa el pipeline normal.

```bash
python mapastock.py \
  --server  <hostname_o_url_jdbc> \
  --port    <puerto>              \   # Por defecto: 50000
  --database <nombre_bbdd>       \   # Por defecto: centro
  --user    <usuario>            \
  --schema  <esquema>
```

La contraseña se solicita de forma segura si no se pasa con `--password`.

#### Ejemplos

```bash
# Con parámetros individuales
python mapastock.py --server db2host.example.com --port 50000 --database CENTRO --user jdoe --schema WH01

# Con URL JDBC completa
python mapastock.py --server "jdbc:db2://db2host.example.com:50000/CENTRO" --user jdoe --schema WH01
```

---

## Descripción de las columnas de salida

| Columna        | Descripción                                              |
|----------------|----------------------------------------------------------|
| `AREA`         | Área del almacén (primer segmento de la posición)        |
| `STOCK`        | Identificador de stock (segundo segmento)                |
| `AISLE`        | Pasillo (tercer segmento)                                |
| `HEIGHT`       | Altura/nivel (cuarto segmento)                           |
| `POSITIONS`    | Posición individual o rango compacto                     |
| `OBSERVATIONS` | `PAR`, `IMPAR` o `PAR E IMPAR` según paridad de posición |

---

## Solución de problemas

| Problema                                      | Solución                                                      |
|-----------------------------------------------|---------------------------------------------------------------|
| `ModuleNotFoundError: No module named 'openpyxl'` | Ejecuta `pip install openpyxl` o deja que el script lo instale |
| `ModuleNotFoundError: No module named 'ibm_db'`   | Ejecuta `pip install ibm_db` (requiere IBM Data Server Driver) |
| Error de conexión DB2                         | Verifica host, puerto, usuario y contraseña                   |
| `foto-stock.xlsx` no encontrado               | Coloca el fichero en la misma carpeta que el script o usa `--schema` |
