# Navegación y uso de pantallas

Guía de uso de MTKM para quien ya tiene la aplicación compilada y abierta en Microsoft Access.
La instalación y la compilación se describen en
`docs/technical/instalar-access-y-ejecutar-la-aplicacion.md`.

---

## 1. Abrir la aplicación

```powershell
.\scripts\Open-Database.ps1
```

También se puede hacer doble clic en
`build\<marca temporal>\MomentumTechnicalKnowledgeManager.accdb`. La base abre directamente en el
panel principal, `frmDashboard`, sin mostrar el panel de navegación de Access.

Si Access muestra la barra amarilla de contenido bloqueado, pulsar **Habilitar contenido**. Sin ese
paso las tarjetas muestran ceros y los botones no ejecutan código.

---

## 2. Barra de navegación

Todas las pantallas comparten la misma barra de botones en la parte inferior. La pantalla activa
aparece resaltada en color oscuro.

| Botón | Pantalla | Para qué sirve |
|---|---|---|
| `Dashboard` | Panel principal | Volver al resumen de indicadores |
| `Documents` | Registro de documentos | Consultar y filtrar documentos |
| `Procedures` | Registro de procedimientos | Consultar SOP y su cobertura |
| `Knowledge base` | Base de conocimiento | Buscar en documentos y procedimientos publicados |
| `Cases` | Casos de referencia | Consultar casos y sus SOP asociados |
| `Versions` | Control de versiones | Revisar, promover o degradar versiones |
| `Reports` | Centro de informes | Previsualizar o exportar informes nativos |
| `Settings` | Configuración | Editar parámetros almacenados en `tblSettings` |

Para volver al resumen desde cualquier pantalla, pulsar **Dashboard**.

---

## 3. Abrir un registro de detalle

Las pantallas de detalle no se abren desde la barra; parten del registro seleccionado:

1. Abrir **Documents** o **Procedures**.
2. Seleccionar una fila de la lista.
3. Pulsar **Open selected**.

En Documents se abre `frmDocumentDetails`, que muestra clasificación, versión actual e historial.
En Procedures se abre `frmProcedureDetails`, con objetivo, pasos ordenados y dispositivos cubiertos.

El botón **Back** de cada detalle regresa al registro sin cerrar la aplicación.

---

## 4. Leer el contenido de un documento

La ficha de detalle describe y clasifica el documento; el contenido se lee en una pantalla aparte,
`frmDocumentReader`, pensada para lectura y no para edición.

1. Abrir **Documents**.
2. Seleccionar el documento en la lista.
3. Pulsar **Read content**. Se abre la versión vigente del documento.

También se puede abrir desde `frmDocumentDetails`: seleccionar una versión del historial y pulsar
**Read content**. Sin selección, se abre la versión vigente.

La pantalla muestra, de arriba abajo:

| Bloque | Contenido |
|---|---|
| Cabecera | Código y título del documento |
| Versión | Número, estado y si es la publicación vigente |
| Clasificación | Tipo de documento y categoría |
| Responsables | Autor, quién creó la versión y quién la revisó |
| Fechas | Creación, revisión, aprobación y próxima revisión |
| Descripción | Para qué sirve el documento |
| Resumen de la versión | Qué cambió en esa revisión |
| Palabras clave | Términos de búsqueda |
| Contenido | El texto del documento |

Todos los campos son de solo lectura: el lector no modifica el documento.

### Dónde está el contenido

| Tipo de almacenamiento | Qué muestra el lector | Botón **Open file** |
|---|---|---|
| `InlineText` | El texto guardado en la base de datos, directamente en pantalla | Deshabilitado: no hay archivo que abrir |
| `LocalFile` (archivo de texto) | El contenido del archivo, leído desde `data\documents` | Habilitado |
| `LocalFile` (PDF, DOCX, XLSX) | La ruta del archivo y la indicación de abrirlo en su aplicación | Habilitado |
| `ExternalLink` | La dirección del enlace | Habilitado: abre el navegador |

La ruta se muestra bajo el encabezado **Document content**. Los archivos locales se resuelven contra
la carpeta `data\documents` del repositorio, dos niveles por encima de la carpeta de compilación
donde vive el ACCDB.

Si el archivo no está en su sitio, el lector lo dice y muestra la ruta completa que intentó abrir;
no inventa contenido ni presenta un error de ejecución. Un documento cuyo archivo falte sigue
apareciendo en el registro, porque su ficha y su historial de versiones existen en la base.

**Back** regresa a la pantalla desde la que se abrió el lector: el registro o la ficha de detalle.

---

## 5. Filtros de cada registro

| Pantalla | Filtros disponibles | Acción |
|---|---|---|
| Documents | Texto de búsqueda, categoría, estado, incluir archivados | **Search**, **Refresh** |
| Procedures | Texto de búsqueda, categoría, estado, incluir inactivos | **Search**, **Open reports** |
| Knowledge base | Texto, tipo de resultado, categoría | **Search**, **Open selected** |
| Reference cases | Texto, estado, prioridad, archivados, solo vinculados | **Search**, **Link SOP to case** |
| Settings | Selección directa del parámetro | **Save setting**, **Revert** |

Los filtros se aplican con el botón **Search**. Los registros se cargan desde las consultas
guardadas del ACCDB; no se escriben instrucciones SQL en los formularios.

---

## 6. Informes

1. Abrir **Reports**.
2. Seleccionar `rptDocumentCatalogue`, `rptSopRegister` o `rptReviewAgenda`.
3. Pulsar **Preview** para verlo en Access o **Export PDF** para generar un archivo en la carpeta
   `exports\` de la compilación.

La ruta del PDF exportado se muestra en la propia pantalla.

---

## 7. Si la ventana no aparece

* Usar `Alt+Tab` y seleccionar **MomentumTechnicalKnowledgeManager**.
* Comprobar que el proceso `MSACCESS.EXE` está activo.
* Si la pantalla está en blanco o muestra ceros, revisar la barra de seguridad de Access y
  habilitar el contenido.
* Si la aplicación no abre, ejecutar de nuevo `.\scripts\Open-Database.ps1`.
