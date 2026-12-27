# Instalar, compilar y ejecutar MTKM

Guía completa para pasar del repositorio a la aplicación abierta en pantalla, en un equipo Windows
con Microsoft Access de escritorio. Todos los pasos de esta guía se ejecutaron en el equipo de
preparación y se describen tal como se comportaron, no como se supone que deberían comportarse.

---

## 1. Requisitos

| Requisito | Detalle | Cómo se comprueba |
|---|---|---|
| Windows 10 o superior, 64 bits | El proyecto se preparó en Windows 10.0.19045 | — |
| Windows PowerShell 5.1 | El conjunto de scripts no usa PowerShell 7 | `$PSVersionTable.PSVersion` |
| **Microsoft Access de escritorio** | Access 2016/2019/2021 o el incluido en Microsoft 365. **El Access Runtime no sirve**: ejecuta bases existentes pero no crea formularios ni compila VBA | `Test-Environment.ps1` |
| Motor ACE (`DAO.DBEngine.120`) | Viene con Access; es lo que crea el archivo `.accdb` | `Test-Environment.ps1` |
| Git (opcional) | Solo para el historial; no hace falta para compilar | `Test-Environment.ps1` |

El proyecto **nunca** escribe en el registro ni cambia opciones de seguridad de Office. Los dos
ajustes que hacen falta son manuales y están en el paso 2.

---

## 2. Dos ajustes manuales, una sola vez

### 2.1 Confiar en el acceso al modelo de objetos de VBA

Sin esto, Access rechaza el acceso programático a `VBProject` y `Build-Modules.ps1` se detiene con
un mensaje que indica esta misma ruta.

1. Abrir **Microsoft Access** (la aplicación, no un archivo).
2. **Archivo** → **Opciones**.
3. **Centro de confianza** → **Configuración del Centro de confianza…**
4. En la lista de la izquierda, **Configuración de macros**.
5. Abajo, marcar **Confiar en el acceso al modelo de objetos de los proyectos de VBA**
   (*Trust access to the VBA project object model*).
6. **Aceptar** en las dos ventanas y **cerrar Access por completo**. Un proceso ya arrancado no ve
   el cambio.

En inglés: *File → Options → Trust Center → Trust Center Settings… → Macro Settings → Trust access
to the VBA project object model*.

Por qué los scripts no lo hacen: `config/build.config.psd1` declara `NeverModifyOfficeSecurity =
$true`. Debilitar en silencio una opción del Centro de confianza es el tipo de efecto secundario que
un script de compilación no debe tener. Es una decisión de seguridad, no una limitación técnica.

### 2.2 Permitir el contenido activo en la carpeta de compilación

Access abre cualquier base que no esté en una ubicación de confianza con la **barra de mensajes**
encendida, y con el código VBA desactivado. Si eso ocurre, `frmDashboard` se abre con las tarjetas a
cero porque `Form_Load` no se ejecuta.

Dos formas de resolverlo, ambas manuales:

* Al abrir la aplicación, pulsar **Habilitar contenido** (*Enable Content*) en la barra amarilla.
  Es por archivo y por sesión.
* Mejor: **Archivo → Opciones → Centro de confianza → Configuración del Centro de confianza… →
  Ubicaciones de confianza → Agregar nueva ubicación**, y añadir la carpeta `build\` del
  repositorio, marcando *Los subcarpetas de esta ubicación también son de confianza*. Cada
  compilación crea una carpeta nueva bajo `build\`, así que conviene confiar en `build\` entero y no
  en una carpeta con marca temporal.

Ajuste relacionado que ya viene escrito en la base de datos, y que **no** hay que cambiar a mano:

| Propiedad | Valor | Efecto |
|---|---|---|
| `StartupForm` | `frmDashboard` | El archivo abre en el panel, no en el panel de navegación |
| `StartupShowDBWindow` | `False` | Oculta el panel de navegación |
| `StartupShowStatusBar` | `False` | Oculta la barra de estado |

---

## 3. Comprobar el entorno

```powershell
.\scripts\Test-Environment.ps1
```

| Código de salida | Significado |
|---|---|
| `0` | Access completo y motor ACE: se puede construir todo |
| `1` | Falta una herramienta obligatoria (Git, PowerShell, sistema de archivos) |
| `2` | No hay motor de base de datos: la entrega sería solo código fuente |
| `3` | Hay motor ACE pero no automatización de Access |

El informe completo queda en `build\environment-report.json`. Las dos claves que importan:

* `ProductReleaseIds` — `AccessRetail` es Access completo; `AccessRuntimeRetail` es solo el Runtime.
* `Com.AccessApplication` — debe decir `PASS`. Es lo que distingue el perfil `FullAccess` del
  `DataOnly`.

---

## 4. Compilar

```powershell
.\scripts\Build-All.ps1
```

El perfil se detecta solo:

| Perfil | Cuándo | Qué ejecuta |
|---|---|---|
| `FullAccess` | `Access.Application` responde | Las nueve etapas: base de datos, relaciones, consultas, datos, módulos, formulario del panel, formularios operativos, informes y pruebas |
| `DataOnly` | Solo responde el motor ACE | La capa de datos; módulos y formularios se informan como `BLOCKED` con el motivo |

Etapas del perfil `FullAccess`:

| Etapa | Script | Qué hace |
|---|---|---|
| Database | `Build-Database.ps1` | Crea el `.accdb` y las 16 tablas con sus propiedades de campo |
| Relationships | `Build-Relationships.ps1` | 17 relaciones con integridad referencial, sin borrado en cascada |
| Queries | `Build-Queries.ps1` | 68 consultas guardadas |
| Seed | `Seed-Database.ps1` | Datos sintéticos: 30 documentos, 20 procedimientos, 130 pasos, 30 casos |
| Modules | `Build-Modules.ps1` | Importa los seis `.bas` de `src/modules/` y **compila el proyecto** |
| Dashboard form | `Build-Forms.ps1` | Crea `frmDashboard` con sus nueve tarjetas, le adjunta el código y escribe las propiedades de arranque |
| Operational forms | `Build-OperationalForms.ps1` | Crea los diez formularios operativos, incluido el lector de documentos |
| Reports | `Build-Reports.ps1` | Crea los tres informes nativos |
| Launcher | `Build-Launcher.ps1` | Compila `build\launcher\MTKM.exe` desde `src\launcher\*.cs` (C#) y lo prueba con `--check` |
| Tests | `Test-Application.ps1` | Comprobaciones sobre el archivo recién construido, incluido el ejecutable |

Cada ejecución crea una carpeta nueva bajo `build\` con marca temporal; nunca sobrescribe una
compilación anterior. El resultado queda registrado en `build\latest-build.json` y en
`build\reports\build-report.json`, donde `BuildMode` debe decir `FullAccess` y `BlockedStages` debe
estar vacío.

Para recorrer pantallas y refrescar `tests\results\TEST-RESULTS.md`:

```powershell
.\scripts\Test-Application.ps1
```

---

## 5. Abrir la aplicación

La forma de abrirla como una aplicación es el ejecutable que compila el propio build:

```powershell
.\scripts\Build-All.ps1            # incluye la etapa Launcher -> build\launcher\MTKM.exe
.\scripts\New-Release.ps1 -Force   # opcional: arma dist\MTKM-v1.0.0\ con MTKM.exe y la base
```

Doble clic en `dist\MTKM-v1.0.0\MTKM.exe`. El ejecutable busca la base a su lado, localiza
`MSACCESS.EXE` y arranca Access sobre ella. La primera vez, si la carpeta no es una ubicación de
confianza de Access, pregunta una sola vez si añadirla: solo escribe la entrada (en `HKCU`) si la
respuesta es Sí; con No no cambia nada y Access muestra su barra de seguridad, como antes. Si la
carpeta se mueve, hay que volver a responder (el nombre de la entrada incluye la ruta).

`MTKM.exe` acepta además:

| Opción | Efecto |
|---|---|
| `--check` | Informa de lo que haría (base, Access, confianza, línea de comando) y termina sin abrir Access |
| `--trust` | Añade la carpeta a las ubicaciones de confianza del usuario actual sin preguntar y termina |
| `--no-trust` | No consulta ni modifica las ubicaciones de confianza |
| `--runtime` | Pasa `/runtime` a Access |
| `--report <archivo>` | Escribe el informe en un archivo |

Códigos de salida: `0` correcto (o el de Access si llegó a abrirse), `2` línea de comandos inválida,
`3` base no encontrada, `4` Microsoft Access no instalado, `5` Access no se pudo iniciar,
`6` no se pudo añadir la ubicación de confianza.

Las dos formas de siempre siguen funcionando:

```powershell
.\scripts\Open-Database.ps1
```

O hacer doble clic en `build\<marca temporal>\MomentumTechnicalKnowledgeManager.accdb`. Con las
propiedades de arranque ya escritas, el archivo abre directamente en `frmDashboard`.

La primera vez, si la carpeta no es de confianza, aparece la barra de mensajes: **Habilitar
contenido** (paso 2.2). Sin ese clic las tarjetas muestran cero.

El uso de la aplicación —barra de navegación, apertura de detalles, filtros e informes— está
documentado en `docs/user/navegacion-y-uso-de-pantallas.md`.

---

## 6. Qué se ve

La aplicación abre en `frmDashboard`, con nueve tarjetas en tres filas, la fecha de la última
importación, una línea de estado y un botón **Refresh**:

| Tarjeta | Valor con los datos sintéticos |
|---|---|
| Documents | 30 |
| Published | 30 |
| Drafts | 1 |
| Awaiting review | 1 |
| Approved SOPs | 20 |
| Reference cases | 30 |
| Linked cases | 30 |
| Reviews due (30d) | 5 |
| Archived excluded (BR-18) | Yes |

Todos los números salen de `LoadCounters` en `modDashboard`, que lee `qryDashboardCounters` una sola
vez. Si la consulta falla, la pantalla **no** muestra ceros: escribe el motivo en la línea de estado,
porque unos ceros se leerían como "el repositorio está vacío".

El botón **Refresh** vuelve a leer la consulta. La captura de referencia está en
`screenshots\frmDashboard.png`.

---

## 7. Pantallas e informes nativos

El build construye el panel y las pantallas operativas:

| Script | Qué crea |
|---|---|
| `Build-Forms.ps1` | `frmDashboard`, con sus nueve tarjetas y la barra de navegación |
| `Build-OperationalForms.ps1` | `frmDocuments`, `frmDocumentDetails`, `frmDocumentReader`, `frmProcedures`, `frmProcedureDetails`, `frmKnowledgeBase`, `frmReferenceCases`, `frmVersionControl`, `frmReports` y `frmSettings` |
| `Build-Reports.ps1` | `rptDocumentCatalogue`, `rptSopRegister` y `rptReviewAgenda` |

Los formularios son no ligados: sus listas se rellenan desde consultas guardadas y las escrituras
pasan por DAO. La navegación entre pantallas usa los procedimientos `Open*` de `modNavigation`, que
delegan en `UiNavigate` de `modUi`.

`docs/generated/05-pantallas-preview.html` sigue existiendo como previsualización de la capa de
datos; no sustituye a los formularios de Access.

Procedimiento relacionado de operación de telefonía:
`docs/technical/polycom-restablecimiento-y-aprovisionamiento.md`.

---

## 8. Si algo falla

| Síntoma | Causa | Qué hacer |
|---|---|---|
| `Test-Environment.ps1` sale con `3` | Solo hay Access Runtime | Instalar Access de escritorio: el instalador de Office sustituye el Runtime sin desinstalarlo a mano |
| `The VBA project object model is not trusted on this machine` | La opción del Centro de confianza está apagada | Paso 2.1, y **cerrar Access** antes de reintentar |
| Las tarjetas muestran `0` y hay barra amarilla | Contenido activo bloqueado | **Habilitar contenido**, o confiar en `build\` (paso 2.2) |
| El ACCDB abre en el panel de navegación | La compilación se detuvo antes de la etapa Forms | Revisar `logs\build-forms-*.log`; `StartupForm` lo escribe esa etapa |
| `The VBA project did not compile` | Un `.bas` tiene un error | El log indica el módulo; la compilación forma parte de `Build-Modules.ps1` precisamente para que esto sea un fallo de compilación y no una sorpresa en el primer clic |
| `frmDashboard was not found after the build` | `CreateForm` falló | Revisar `logs\build-forms-*.log` |
| Un formulario nuevo no aparece | `Build-Forms.ps1` borra y recrea cada formulario en cada ejecución | Añadirlo a `$formNames`; el script no conserva cambios hechos a mano dentro del ACCDB |

---

## 9. Lo que queda verificado y lo que no

Verificado en el equipo de preparación, sobre el archivo construido:

* Las 16 tablas, 17 relaciones y 68 consultas guardadas existen y coinciden con la fuente.
* Los datos sembrados cargan con cero violaciones de integridad.
* Las comprobaciones de `Test-Database.ps1` pasan, incluidas las reglas de negocio BR-10, BR-31
  y BR-33.
* Los seis módulos VBA se importan y el proyecto compila.
* Los once formularios y los tres informes existen en el archivo construido.
* `frmDashboard` se abre como formulario de arranque y sus once etiquetas muestran los valores
  esperados, leídos del archivo construido.
* El recorrido registro → lector → volver y detalle → lector se ejecutó sobre el archivo construido,
  con las tres formas de contenido: `InlineText`, archivo local presente y archivo local ausente.

No verificado, y por tanto no afirmado:

* El comportamiento de los formularios bajo uso real —pulsaciones, validaciones de campo, creación o
  modificación de registros— no se ha ejercitado; las pruebas abren pantallas, leen controles y
  navegan entre ellas.
