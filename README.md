# Importador SII → Softland (Ver. 1.0)

Herramienta ETL desarrollada en Python por **Data Codex** para automatizar la transformación y estandarización de los registros de compras y ventas descargados desde el **Servicio de Impuestos Internos (SII)** de Chile hacia el formato de importación contable de **Softland**.

---

## Características Principales

- **Lectura inteligente de CSV del SII:** Detecta automáticamente codificaciones `UTF-8-SIG` y `Latin-1`, limpiando caracteres especiales y normalizando campos de texto al estándar ASCII estricto requerido por Softland.
- **Arquitectura multi-empresa sin sobrescritura:** Separa la configuración global (`config.json`) de los parámetros contables individuales de cada empresa (`<NOMBRE_EMPRESA>.json`), evitando pérdida de reglas al alternar entre clientes.
- **Herencia de empresa modelo:** Permite definir una empresa base en `config.json` para inicializar automáticamente nuevas empresas con cuentas por defecto y homologaciones de tipos de documento.
- **Compatibilidad con planillas contables:** Lee archivos `.xlsx` y `.xls` ubicados en la carpeta `Contable` para mapear proveedores (`RUT Fornecedor` → `CUENTA CONTABLE`).
- **Doble salida estandarizada:**
  - `Padronizacion.xlsx`: Libro de auditoría con las hojas `Origen SII` y `Padronizacion`.
  - `carregar_sistema.csv`: Archivo listo para cargar en Softland (codificación ASCII, separado por `;`, sin fila de encabezado y conservando ceros a la izquierda).
- **Ejecución portátil y continua:** Empaquetable en un único ejecutable `.exe` mediante PyInstaller, con consola persistente en bucle y manejo controlado de excepciones.

---

## Estructura del Proyecto

```text
importador-sii-softland/
├── .gitignore
├── README.md
├── requirements.txt
├── etl.py
├── cuenta.proveedores.example.xlsx
├── config.example.json
└── empresa.example.json

```

### Estructura de Carpetas Operativa (Datos)

Para procesar un período contable, los archivos de origen deben organizarse bajo la siguiente jerarquía:

```text
<ruta_base>/
└── <NOMBRE_EMPRESA>/
    └── Contable/
        ├── <NOMBRE_EMPRESA>.json          # Parámetros contables de la empresa
        ├── CUENTAS_PROVEEDORES.xlsx       # Planilla opcional de homologación RUT -> Cuenta
        └── <AÑO>/                         # Ej: 2026
            └── <MES>/                     # Ej: 01.2026
                ├── Compra/
                │   └── RCV_COMPRA_...csv  # Archivo descargado del SII
                └── Venta/
                    └── RCV_VENTA_...csv
```

---

## Requisitos e Instalación

### 1. Clonar el repositorio e instalar dependencias

```bash
git clone https://github.com/tu-usuario/importador-sii-softland.git
cd importador-sii-softland
pip install -r requirements.txt
```

Contenido de `requirements.txt`:

```text
pandas>=2.0.0
openpyxl>=3.1.0
xlrd>=2.0.1
pyinstaller>=6.0.0
```

### 2. Configurar archivos JSON

Copie los archivos de ejemplo para crear su configuración local (estos archivos están excluidos en `.gitignore` para proteger datos sensibles):

```bash
cp config.example.json config.json
```

#### Configuración global (`config.json`)

Define la ruta raíz donde se almacenan las carpetas de las empresas y la empresa modelo por defecto:

```json
{
    "ruta_base": "C:/Ruta/A/Tus/Empresas",
    "empresa_modelo": "EMPRESA_EJEMPLO_SPA"
}
```

#### Configuración por empresa (`<NOMBRE_EMPRESA>.json`)

Se ubica en `<ruta_base>/<NOMBRE_EMPRESA>/Contable/<NOMBRE_EMPRESA>.json` o junto al ejecutable. Si no existe en la primera ejecución, el sistema lo crea automáticamente a partir de la empresa modelo:

```json
{
    "empresa": "EMPRESA_EJEMPLO_SPA",
    "cuenta_defecto": "3-01-05-01",
    "cuenta_iva": "1-01-12-01",
    "cuenta_proveedor": "2-01-04-07",
    "mapeo_tipo_doc": {
        "33": "01",
        "34": "04"
    },
    "rut_a_cuenta": {
        "76000000": "3-01-05-01"
    }
}
```

#### Planilla Excel de Homologación (Opcional)

Si utiliza una planilla Excel (`.xlsx` o `.xls`) dentro de la carpeta `Contable` (al mismo nivel de las carpetas de los años), debe contener exactamente las siguientes columnas:

| RUT Fornecedor | CUENTA CONTABLE |
| :--- | :--- |
| `76000000-1` | `3-01-05-01` |
| `77000000-K` | `3-01-05-02` |

---

## Uso

### Ejecución desde código fuente

```bash
python etl.py
```

El sistema solicitará de forma interactiva:
1. **Nombre de la empresa** (debe coincidir con el nombre de su carpeta).
2. **Año** (ej. `2026`).
3. **Mes** (ej. `01.2026`).
4. **Libro** (`Compra` o `Venta`).

Al finalizar, generará `Padronizacion.xlsx` y `carregar_sistema.csv` dentro de la misma carpeta del archivo `RCV_*.csv`.

---

## Compilación de Ejecutable Portátil (`.exe`)

Para distribuir la herramienta en equipos Windows sin Python instalado, compile con **PyInstaller** incluyendo `--hidden-import=xlrd` para garantizar soporte completo de planillas `.xls`:

```bash
python -m PyInstaller --onefile --clean --hidden-import=xlrd --name "Importador_SII_Softland" etl.py
```

El ejecutable final se generará en `dist/Importador_SII_Softland.exe`. Para desplegarlo en otro computador, copie únicamente `Importador_SII_Softland.exe` junto con su `config.json` ajustado a la ruta local de ese equipo.

---

## Seguridad y Buenas Prácticas

- Nunca suba archivos reales de clientes (`config.json`, `<EMPRESA_REAL>.json`, `RCV_*.csv`, `Padronizacion.xlsx`) al repositorio.
- Verifique con `git status` antes de cada commit que únicamente los archivos de código y plantillas `.example.json` estén rastreados.
