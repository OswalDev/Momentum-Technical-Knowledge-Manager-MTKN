# Tecnologías utilizadas en MTKM

Inventario de las tecnologías que el proyecto **usa realmente**, con el lugar del repositorio donde
se puede comprobar cada una. No se enumeran tecnologías "relacionadas" ni previstas: si algo figura
aquí, está en el código.

> **Aviso académico.** Prototipo con datos sintéticos. Momentum Telecom se menciona solo como
> contexto organizacional del estudio; este trabajo no está patrocinado, encargado, avalado ni
> validado por esa empresa.

---

## 1. Aplicación (lo que se ejecuta)

| Tecnología | Versión / forma | Uso en el proyecto | Dónde se comprueba |
|---|---|---|---|
| Microsoft Access (escritorio) | 16.0.20326.20440, incluido en Microsoft 365 Home Premium x64 | Contenedor de la aplicación: formularios, informes y código detrás | `scripts/Test-Environment.ps1` |
| ACCDB | Archivo único (~3,9 MB) | Entrega: la aplicación completa viaja en un solo archivo | `build/<marca>/MomentumTechnicalKnowledgeManager.accdb` |
| Motor ACE | `DAO.DBEngine.120`, v16.0 | Crea, abre y consulta la base de datos; 16 tablas | `scripts/lib/Mtkm.Ace.ps1` |
| VBA | 6 módulos estándar + clases de formulario | Toda la lógica de negocio y las reglas BR-xx | `src/modules/*.bas`, `src/forms/*.bas` |
| DAO | Objetos `Database`, `Recordset`, `QueryDef`, `Workspace` | Acceso a datos, consultas parametrizadas, transacciones con `dbFailOnError` | `scripts/Build-Database.ps1`, `src/modules/modDataAccess.bas` |
| SQL de Access | Dialecto propio | DDL de 16 tablas, 35 índices (15 únicos + 20 de búsqueda) y 68 consultas guardadas | `database/schema/`, `database/indexes/`, `database/queries/` |
| COM / automatización | `Access.Application`, modelo de objetos VBE | El build crea formularios e informes y compila el proyecto por código | `scripts/Build-Modules.ps1`, `scripts/Build-Forms.ps1`, `scripts/Build-OperationalForms.ps1` |
| Objetos nativos de informe y `DoCmd` | `CreateReport`, `DoCmd.OutputTo` | 3 informes nativos con vista previa y exportación PDF/XLSX | `scripts/Build-Reports.ps1` |

---

## 2. Sistema operativo y automatización del build

| Tecnología | Versión / forma | Uso en el proyecto | Dónde se comprueba |
|---|---|---|---|
| Windows | 10.0.19045 (probado), 10 u 11 (requisito) | Sistema objetivo; no hay versión web ni móvil | `README.md` §2 |
| Windows PowerShell | 5.1.19041.6456 | Orquestación del build de 9 etapas y de todas las pruebas | `scripts/*.ps1`, `scripts/lib/*.ps1` |
| Archivos de datos PowerShell | `.psd1` leídos con `Import-PowerShellDataFile` | Configuración, relaciones y semillas como datos puros: se leen **sin ejecutar código** | `config/build.config.psd1`, `database/relationships/relationships.psd1`, `database/seeds/*.psd1` |
| JSON | Manifiestos y reportes | Catálogo de consultas, reporte de build, resultados de pruebas | `database/queries/queries.json`, `build/reports/build-report.json`, `tests/results/application-tests.json` |
| Git | 2.46.0.windows.1 | Control de versiones; el build lo descubre aunque no esté en `PATH` | `Test-Environment.ps1` |
| NTFS | Permisos de archivo | Único control de acceso: la aplicación no implementa login | `README.md` §6 |

---

## 3. Pruebas y verificación

| Tecnología | Versión / forma | Uso en el proyecto | Dónde se comprueba |
|---|---|---|---|
| Python | 3.12 | Preflight que valida la base sin necesidad de Access | `tests/preflight/` |
| SQLite | Módulo `sqlite3` de la biblioteca estándar | **Segundo motor independiente**: reconstruye esquema, índices, relaciones, semillas y las 68 consultas, y las ejecuta | `tests/preflight/run_preflight.py` |
| Biblioteca estándar de Python | `sqlite3`, `json`, `re`, `pathlib`, `argparse`, `datetime`, `dataclasses`, `__future__` | Todo el preflight. **Sin dependencias externas: no hay `pip install`, no hay `requirements.txt`** | `findstr /b "import " tests\preflight\*.py` |
| Traductor de dialecto propio | `access_sql.py` | Convierte Access→SQLite (`IIf`, `Nz`, `Date()`/`Now()`, `DateDiff`, `#fecha#`, concatenación `&`, `SELECT TOP n`, comodines `*`/`?`, cabeceras `PARAMETERS`). Falla ante lo que no reconoce, en vez de aproximarlo | `tests/preflight/access_sql.py` |
| Pruebas de aceptación en PowerShell | — | Entorno y capacidades (`Test-Environment`), base de datos construida (25 comprobaciones), aplicación completa (14), semillas, sintaxis de los scripts, catálogo de consultas | `scripts/Test-*.ps1`, `tests/validation/*.ps1` |

---

## 4. Formatos e intercambio de datos

| Tecnología | Uso en el proyecto | Dónde se comprueba |
|---|---|---|
| CSV UTF-8 conforme a RFC 4180 | Contrato de importación de casos de Salesforce, parseado a mano: comillas, comas y saltos de línea embebidos, comillas duplicadas, BOM, ceros a la izquierda preservados | `config/build.config.psd1` (`CsvColumns`), `src/modules/modDataAccess.bas` |
| Normalización a UTC | Comparación de marcas de tiempo del origen para no retroceder un caso por diferencia horaria | `config/appsettings.json` |
| PDF y XLSX | Exportación de los informes nativos | `scripts/Build-Reports.ps1` |
| HTTPS a SharePoint / OneDrive | Almacenamiento externo de documentos por enlace, con lista blanca de hosts y **sin OAuth** | `config/appsettings.json` (`approvedLinkHosts`) |
| Markdown | Documentación generada y manuales | `docs/generated/`, `docs/technical/`, `docs/user/` |
| HTML generado | Previsualización de pantallas desde las consultas reales | `docs/generated/05-pantallas-preview.html` |
| DBML | Modelo entidad-relación para dibujar en dbdiagram.io | `docs/diagrams/mtkm.dbml` |

---

## 5. Lo que el proyecto deliberadamente **no** usa

Excluido por decisión de alcance, no por falta de tiempo. El motivo está en `ARCHITECTURE.md` §8.

Sin API REST · sin front-end web · sin base de datos externa · sin microservicios · sin Docker ·
sin ORM · sin servicio en segundo plano · sin sincronización en tiempo real · sin cliente móvil ·
sin despliegue en la nube · sin autenticación propia · sin dependencias de terceros en Python.

La razón es la misma en todos los casos: cada una añadiría superficie operativa sin servir al
objetivo planteado, y el alcance académico pide un entregable de pregrado mantenible, no una
plataforma.

---

## 6. Resumen en una línea

Aplicación de escritorio en **Microsoft Access + ACCDB + ACE + VBA + DAO + SQL de Access**,
construida por **PowerShell con automatización COM**, verificada contra **SQLite desde Python 3** y
versionada con **Git**.
