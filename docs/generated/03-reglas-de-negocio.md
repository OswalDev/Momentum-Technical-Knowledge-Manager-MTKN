<!-- Documento generado por scripts/Build-Documentation.ps1.
     No editar a mano: los cambios se pierden en la siguiente generaciÃ³n. -->

# Reglas de negocio

Generado: 2026-12-11 03:54

Cada regla se identifica con un cÃ³digo estable que aparece en los comentarios del cÃ³digo y en los mensajes de error. La columna Â«DÃ³nde se aplicaÂ» indica quÃ© mecanismo la hace cumplir.

Una regla que solo se comprueba en la interfaz no estÃ¡ aplicada: una tabla vinculada o una consulta pueden saltÃ¡rsela. Por eso cada regla tiene, como mÃ­nimo, una defensa en el esquema o en una consulta guardada, ademÃ¡s del mensaje legible que produce el mÃ³dulo de reglas.

| CÃ³digo | Regla | DÃ³nde se aplica |
| --- | --- | --- |
| BR-01 | El cÃ³digo de documento es Ãºnico en todo el repositorio. | Ãndice Ãºnico sobre tblDocuments.DocumentCode; modBusinessRules.IsDocumentCodeAvailable. |
| BR-08 | El historial de versiones no se destruye nunca: una versiÃ³n antigua se archiva, no se borra. | Sin borrado en cascada en ninguna relaciÃ³n; VersionStatus incluye Â«ArchivedÂ». |
| BR-10 | Un documento tiene como mÃ¡ximo una versiÃ³n publicada vigente. | modBusinessRules.PromoteVersion, que degrada la anterior en la misma transacciÃ³n. |
| BR-13 | El cÃ³digo de procedimiento es Ãºnico. | Ãndice Ãºnico sobre tblProcedures.ProcedureCode; modBusinessRules.IsProcedureCodeAvailable. |
| BR-14 | Los pasos de un procedimiento se numeran de forma Ãºnica y ordenada. | Ãndice Ãºnico sobre (ProcedureVersionID, StepNumber); modBusinessRules.IsStepNumberAvailable. |
| BR-15 | Un procedimiento aprobado contiene al menos un paso. | modBusinessRules.CanApproveVersion, invocado antes de publicar. |
| BR-16 | Los registros de referencia inactivos no se ofrecen en las listas de selecciÃ³n. | Consultas qryLookup* con IncludeInactive; modBusinessRules.IsActiveReferenceSelectable. |
| BR-18 | Los documentos archivados quedan excluidos de la bÃºsqueda y de los recuentos. | Filtro IsArchived en las consultas de documentos y en qryDashboardCounters. |
| BR-26 | El nÃºmero de caso conserva los cuatro ceros iniciales y se almacena como texto. | tblReferenceCases.CaseNumber es TEXT(30); Seed-R13e lo comprueba. |
| BR-33 | Ninguna relaciÃ³n utiliza borrado ni actualizaciÃ³n en cascada. | Build-Relationships.ps1 rechaza los atributos de cascada al validar el fichero de definiciÃ³n. |

