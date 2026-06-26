# Automatización de Gestión de Documentos Financieros (SWIFT)

Automatización RPA en Python para la descarga, clasificación, validación, almacenamiento y envío de documentos financieros (SWIFT, Declaraciones y Liquidaciones) recibidos por correo electrónico.

**Empresas gestionadas:** Comodin S.A.S · John Uribe e Hijos S.A. (se identifican por el cuerpo del correo)
**Modalidad:** Tarea programada semanal (Windows Task Scheduler)

---

## Estructura del proyecto

```
proyecto/
├── config_swift.ini   # Configuración editable: credenciales, NITs, rutas, responsables.
├── config_loader.py   # Carga el .ini y expone valores tipados (clase ConfigSwift).
├── main.py            # Orquestador del flujo semanal.
├── pdf_handler.py     # Desbloqueo (pikepdf) y extracción de campos (pdfplumber).
├── validators.py      # Reglas de negocio con pandas: ¿es factura? ¿hay pago EUR?
├── file_manager.py    # Rutas dinámicas AÑO/MES, creación de carpetas, almacenamiento.
├── mailer.py          # Envío de SWIFT de factura y notificaciones.
└── logs/
    └── proceso.log    # Log rotativo diario.
```

## División de responsabilidades en Excel

- **pandas** → toda la lógica operativa: lectura de XLSM/XLSX, filtros, cruces, comparación de montos, agrupaciones.
- **win32com** → apertura/escritura de archivos cuando se requiere fórmulas vivas, formato o guardado preservando el libro (igual que en el proyecto de proyecciones). En este flujo SWIFT la lectura es operativa (pandas); win32com se reserva para escritura sobre libros existentes si llega a requerirse.

## Stack tecnológico

| Componente                       | Herramienta                |
| -------------------------------- | -------------------------- |
| Lenguaje                         | Python 3.11+               |
| Correo (lectura/envío)          | exchangelib (EWS, M365)    |
| Desbloqueo PDF                   | pikepdf                    |
| Extracción PDF                  | pdfplumber                 |
| Lógica de datos / lectura Excel | pandas (engine openpyxl)   |
| Escritura Excel con formato      | win32com (pywin32)         |
| Configuración                   | configparser (.ini)        |
| Rutas                            | pathlib                    |
| Logging                          | logging (stdlib, rotativo) |
| Scheduler                        | Windows Task Scheduler     |

## Instalación

```Python
pip install exchangelib pikepdf pdfplumber pandas openpyxl pywin32
```

## Flujo general

1. Task Scheduler lanza `main.py` (lunes en la mañana).
2. Carga `config_swift.ini`, conecta al buzón y lee correos no leídos.
3. Identifica la empresa (Comodin / John Uribe) desde el cuerpo del correo.
4. Desbloquea cada PDF con el NIT correspondiente.
5. Clasifica por nombre: Declaración / LIQ / SWIFT.
6. Declaraciones y Liquidaciones → almacenar (AÑO/MES) y fin.
7. SWIFT → extraer datos, validar EUR contra proyección, cruzar contra XLSM, renombrar, almacenar.
8. SWIFT de factura → enviar al responsable correspondiente.
9. Marcar correo como leído y registrar en log.

## Localización dinámica de la proyección

La proyección **no es una ruta fija**: es un único archivo semanal (compartido por ambas empresas, que se distinguen por columnas) ubicado bajo una carpeta base con el mismo estándar `AÑO {año} / {MES}` que la salida. El archivo se nombra con la fecha de la semana (`DÍA MES AÑO.xlsx`):

```
O:\...\PROYECCION PAGOS SEMANAL Y MENSUAL\
└── AÑO 2026\
    └── JUNIO\
        └── 24 JUNIO 2026.xlsx
```

`file_manager.localizar_proyeccion(fecha)` construye la carpeta del mes, lista los `.xlsx/.xlsm`, lee la fecha embebida en cada nombre y devuelve el que cae en la **misma semana ISO** que la fecha de referencia (revisando también meses adyacentes cuando la semana cruza fin de mes). En el `.ini` solo se configura `base_proyecciones`.

## Estructura de carpetas de salida

```
<ruta_raiz_empresa>/
└── SWIFT/  (o Declaraciones / Liquidaciones / _Revision)
    └── AÑO 2026/
        └── JUNIO/
            └── IMP12345_ProveedorABC.pdf
```
