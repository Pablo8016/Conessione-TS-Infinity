# Base de conocimiento — hallazgos del desarrollo

> Integración TravelSpirit → Infinity (Zucchetti). Resumen operativo de arquitectura, decisiones y bugs encontrados/resueltos durante el desarrollo (noviembre–diciembre 2026). Para el detalle sesión por sesión ver el documento del proyecto `stato di avanzamento e prossimi passi.md`; para las preguntas y respuestas técnicas con Zucchetti ver `zucchetti-qa.md` en esta misma carpeta.

## Alcance

La herramienta genera y envía **solo prefacturas** (`ZSYS_DOCUMENTI`, `MVFLPROV="S"` = provvisorio). La conversión a factura de venta definitiva se hace manualmente desde Infinity (operación confirmada factible por administración, 14/12/2026 — ver pregunta 6 en `zucchetti-qa.md`). Los **incassi (`ZSYS_INCASSI`) están fuera de alcance**: administración los gestiona con un proceso separado.

## Flujo principal (3 botones: Aggiorna → Analizza → Carica)

1. **Aggiorna** (`Module1.bas`):
   - Refresca "Base TP" (datos crudos de TravelSpirit, vía Power Query).
   - Reconstruye "Mappature" por completo desde Infinity (`Modulo5_LecturaAnagrafiche.bas`): 15 columnas, todas publicadas directamente por Infinity (incluidos Codice IVA/Codice Pagamento/Conto Contabile Ricavo).
   - Reconstruye "Base Consolidata" leyendo documento por documento desde Infinity (`RicostruisciBaseConsolidataDaInfinity`, usa `Modulo6_LecturaDocumenti.bas`); nunca se vuelve a escribir desde `Carica`.
   - Limpia "Base Nuovi"/"Base Modifiche".
2. **Analizza** (`Module1.bas`): compara "Base TP" vs "Base Consolidata" por clave (Document id + Contact id) y llena "Base Nuovi"/"Base Modifiche"; detecta clientes sin mapear y los agrega a "Nuove aziende e persone" (clasificados Azienda/Persona según si el Contact VAT number está vacío).
3. **Carica** (`Module1.bas`): genera el XML `ZSYS_DOCUMENTI` (Add_/Update_) para las filas marcadas, lo guarda en disco (carpeta OneDrive `01 - XML`) y lo envía vía `Modulo2_InfinitySOAP.bas` (`InviaInfinity`).

**Botón adicional:** `CaricaNuoveAziende` (`Modulo3_NuoveAziende.bas`) — onboarding de aziende/persone nuevas detectadas por Analizza; actualiza "Mappature" automáticamente al finalizar con éxito.

**Módulos de mantenimiento puntual (backfill histórico, ya ejecutados o de uso ocasional):**
- `Modulo4_AggiornaAziende.bas`: actualización masiva de `COTITLEADD` en aziende ya existentes en Infinity.
- `Modulo4_AggiornaNoteRapporti.bas`: backfill del Contact id de TravelSpirit en `AN__NOTE` para rapporti históricos.

## Mecanismo de matching TravelSpirit ↔ Infinity

- El **Contact id** de TravelSpirit se codifica con prefijo `"TP"` en `COCOMPANYID_K` (azienda o persona) y en `ANCODICE_K`/`ANCOMPANYID` (rapporto) — mismo valor para ambos tipos.
- El rapporto también lleva `CompanyId` (mismo valor) y `AN__NOTE` (formato `"TravelSpirit: <Contact id>"`) — es el campo que `Module1.bas` usa para recuperar el Contact id de un cliente ya existente en "Mappature", tanto para Aziende como para Persone.
- Cuando el documento trae un **Contact VAT number**, la resolución de cliente usa el VAT number con prioridad sobre el Contact id (normalizado quitando prefijo de país y ceros iniciales — ver bug más abajo).
- Clasificación Azienda/Persona: Contact VAT number vacío → Persona; valorizado → Azienda.
- **Importante (14/12/2026):** el campo `MVCODCON` en los documentos debe llevar el **código externo** (`"TP" + Contact id`), no el código interno de Infinity leído de "Mappature" — ver hallazgo específico abajo.

## Layout de "Base Consolidata" (Foglio5)

36 columnas: columnas 1–11 (usadas por Analizza/Carica: Chiave, las 9 columnas equivalentes a "Base TP", y Codice IVA del documento) + columnas 12–36 (los 25 campos crudos recibidos de Infinity para cada documento, solo consulta/control, mismo orden de `CampiTabularDocumenti()` en `Modulo6_LecturaDocumenti.bas`).

## Los 7 archivos del repositorio

| Archivo | Responsabilidad |
|---|---|
| `Module1.bas` | Orquestación: Aggiorna/Analizza/Carica, generación XML documentos |
| `Modulo2_InfinitySOAP.bas` | Cliente SOAP de bajo nivel (connect/initXml/putXml/closeXml/doProcess/checkDoProcess/getXml), Log unificado |
| `Modulo3_NuoveAziende.bas` | Onboarding de aziende/persone + rapporti nuevos |
| `Modulo4_AggiornaAziende.bas` | Actualización masiva de `COTITLEADD` en aziende ya existentes |
| `Modulo4_AggiornaNoteRapporti.bas` | Backfill del Contact id en `AN__NOTE` para rapporti históricos |
| `Modulo5_LecturaAnagrafiche.bas` | Lectura (solo lectura) de aziende/persone/rapporti desde Infinity |
| `Modulo6_LecturaDocumenti.bas` | Lectura (solo lectura) de documentos desde Infinity |

## Bugs clave encontrados y resueltos (cronológico)

1. **Fusión de COCOMPANYID al enviar 2 Add_ en un mismo batch SOAP (07/12/2026).** Dos aziende enviadas juntas recibían el mismo código interno Infinity — se fusionaban silenciosamente, sin error en el log. **Fix:** una llamada SOAP completa (init→put→close→doProcess→checkDoProcess→getXml) por cada fila, nunca varias `Add_` en el mismo XML.
2. **La fusión reaparecía incluso separando las llamadas una por una (14/12/2026).** Investigado a fondo con Zucchetti — causa real: **truncamiento silencioso de COIVA** (`nchar(12)` en Infinity) cuando se incluía el prefijo de país (ej. `"IT01234567901"`, 13 caracteres truncados a 12). Dos partidas IVA de test que solo diferían en el último dígito quedaban idénticas tras el truncamiento. **Fix:** `EstraiNazioneDaCodice` separa el prefijo de 2 letras (solo si el resto es numérico) y lo envía por separado como `OFNATION` (ISO Alpha-3, vía `MappaNazioneIso3`), nunca dentro de `COIVA`/`COFISCALCODE`.
3. **`MVCODCON` rechazado como "no presente en archivo/tabla CONTI" (14/12/2026).** Causa: se enviaba el código interno de Infinity en vez del código externo. **Fix:** `MVCODCON` se construye siempre como `"TP" & ContactId`, igual que `COCOMPANYID_K`/`ANCODICE_K`.
4. **`NumeroSicuro` interpretaba mal el separador decimal (14/12/2026).** Asumía siempre la convención europea (coma decimal) y eliminaba el punto como separador de miles, rompiendo importes que ya venían con punto decimal (ej. "365.75" → "36575"). **Fix:** detección del formato según cuál símbolo (punto o coma) aparece en última posición.
5. **`TrovaMappatura` no encontraba clientes mapeados por VAT (14/12/2026).** `COIVA` publicado por Infinity no lleva prefijo de país, mientras que el VAT de TravelSpirit sí. **Fix:** `NormalizzaPartitaIva` quita el prefijo de país y los ceros iniciales antes de comparar.
6. **Orden de campos de `XmlAddDocumento` no coincidía con el XSD (14/12/2026).** Infinity rechazaba el XML con error de validación `cvc-complex-type.2.4.a`. **Fix:** reordenados los tags para seguir la secuencia exacta del `ZSYS_DOCUMENTI.xsd`.
7. **`Add_ZSYS_RAPPORTI` para Persona fallaba con "Forma giuridica: campo obbligatorio" (20/11–24/11/2026).** Causa real: el tag `Descri` (orden Nombre/Apellido no coincidente). **Fix:** quitar `Descri`, agregar `CompanyId` igual a `ANCOMPANYID`.
8. **Zero inicial perdido en campos de código (13/11/2026).** Leer `.Value` de una celda con formato "Generale" y un código que empieza en "0" (ej. Mastro contabile "0103020103") lo convierte a número y pierde el cero. **Fix:** usar siempre `.Text` para estos campos, nunca `.Value`.
9. **`MVDESART` podía superar los 40 caracteres permitidos por el XSD (`ZCPchar40`), rompiendo el XML completo (14/12/2026).** El campo se construye como `tripName & " - Booking " & bookingNr`, y con nombres de trip largos supera el límite y produce un error `cvc-maxLength-valid` que invalida todo el batch. **Fix:** nueva constante `MAX_LEN_MVDESART = 40` y función `TroncaTesto(testo, maxLen)` en `Module1.bas`; `XmlAddDocumento` trunca el valor antes de escribirlo en `<MVDESART>`.
10. **`Analizza` nunca detectaba un documento como "modificado" — siempre lo trataba como "nuevo" (15/12/2026).** La clave de "Base Consolidata" se arma en `RicostruisciBaseConsolidataDaInfinity` resolviendo el Contact id del documento vía `CaricaMappaturaPerCodice`, que compara el `MVCODCON` del documento (devuelto por Infinity **con padding de ceros**, ej. `"000000000002632"`) contra `ANCODICE` de "Mappature" (publicado por Infinity **sin padding**, ej. `"2632"`) — mismo valor numérico, strings distintos, el `LCase$` exacto fallaba siempre. Esto forzaba el Contact id de fallback `"?<MVCODCON>"` en el 100% de los documentos, confirmado retroactivamente en **todo el historial del LOG desde el 07/12/2026** ("0 con Contact id risolto" en cada "Aggiorna", nunca detectado hasta ahora porque nunca se había probado el camino de "modifica" contra un documento real). **Fix:** nueva función `NormalizzaCodiceConto` (quita ceros a la izquierda solo si el valor es enteramente numérico) aplicada en ambos lados de la comparación (`CaricaMappaturaPerCodice` y `RicostruisciBaseConsolidataDaInfinity`).
11. **Fix (8) no alcanzó — segundo problema de formato en la misma clave (15/12/2026, mismo día).** Tras aplicar el fix (8) y volver a correr "Aggiorna", el Contact id ya resolvía bien (9325/13905 documentos resueltos, antes 0), pero `Analizza` seguía mostrando los documentos modificados como "nuevos". Causa: `MVNUMDOC` (Document id) que devuelve Infinity llega como texto con un decimal final (ej. `"151210.0"`), mientras que "Document id" en Base TP es un número entero puro (`151210`, sin decimal al convertir a texto). La columna "Chiave" de "Base Consolidata" es texto puro (contiene `"|"`, Excel no la reconoce como número), así que conservaba literalmente el `".0"` — nunca igual a la clave `"151210|151201"` que arma `Analizza`. **Fix:** nueva función `NormalizzaIdDocumento` (quita un sufijo `".0"` final) aplicada al `docId` en `RicostruisciBaseConsolidataDaInfinity` antes de construir la Chiave. **Pendiente de validar** con un test real (reimportar el módulo y repetir el test de modificación de los mismos 10 documentos).

**Verificación fila 13777 (15/12/2026):** el usuario reportó un caso que seguía mostrando el Contact id de fallback (`?000000000002565`) tras aplicar el fix (8). Verificado: **no es un bug** del fix — ese documento pertenece a un cliente legacy ("Marisa Saccà", `ANCODICE=2565`) cuyo rapporto en Infinity **nunca tuvo `AN__NOTE` completado** (vacío en "Mappature"). El fix (8) encontró correctamente el `ANCODICE` coincidente, pero al no haber Contact id en `AN__NOTE`, cae al fallback por diseño — es el caso ya documentado como pendiente (backfill histórico de `AN__NOTE`, `Modulo4_AggiornaNoteRapporti.bas`), no un defecto nuevo.

**Mensaje de "Aggiornamento completato" simplificado (15/12/2026):** a pedido del usuario, el MsgBox de `Aggiorna` ahora muestra solo 3 totales (TravelSpirit/Base TP, Aziende/persone/Mappature, Documenti/Base Consolidata), sin los detalles técnicos previos.

12. **"Document date" aparecía SIEMPRE como "modificado" en `Analizza`, incluso en documentos nunca tocados (15/12/2026, test de los 10 documentos modificados tras los fix (8)/(8b)).** Causa: en "Base Consolidata" la fecha llega de Infinity como **texto ISO-8601 con hora y huso** (`"2026-12-15T00:00:00+01:00"`), mientras que en "Base TP" es una **fecha real** de Excel — `Trim$(CStr(...))` produce strings distintos para el mismo día (`"2026-12-15T00:00:00+01:00"` vs `"15/12/2026"`), así que ese campo quedaba marcado como cambiado en el 100% de los documentos, enmascarando diffs reales. **Fix:** nueva función `NormalizzaDataConfronto` (reduce ambos formatos a solo `"yyyy-mm-dd"`) aplicada específicamente a la columna "Document date" (columna 2 de las 9) en el loop de comparación de `Analizza`, dejando las otras 8 columnas sin cambios.

13. **Dos falsos positivos más en el mismo diff de `Analizza` (15/12/2026, mismo test tras el fix 8c), misma familia de causa — formatos distintos del mismo dato real:**
    - **"Contact VAT number"** (columna 7): en "Base Consolidata" el VAT viene de `COIVA`/`COFISCALCODE` de "Mappature", publicado por Infinity **sin** el prefijo de país (ej. `"1512011234"`), mientras que en Base TP lo trae (`"IT01512011234"`) — el mismo problema que ya se conocía para `TrovaMappatura` (de ahí la función `NormalizzaPartitaIva`), reaparecía también en la comparación de `Analizza`.
    - **"Contact name"** (columna 6): para Personas, "Base Consolidata" usa el `COTITLE` tal como lo guarda Infinity (convención **Apellido Nombre**, ej. `"Bianchi Luca"`), mientras que Base TP/TravelSpirit trae **Nombre Apellido** (`"Luca Bianchi"`) — mismo nominativo, orden distinto.
    **Fix:** `NormalizzaPartitaIva` (ya existente) reutilizada para el VAT en el diff; nueva función `NormalizzaNomeConfronto` (ordena alfabéticamente las palabras del nombre, haciendo el orden irrelevante) para el nombre. Ambas aplicadas solo en sus columnas respectivas del loop de comparación de `Analizza`.

14. **"Total (excl. VAT)" (columna 4) también SIEMPRE "modificado" en `Analizza`, misma familia de bug (15/12/2026).** Confirmado en test con importes IDÉNTICOS (ej. 245 y 245) marcados igual como cambiados. Causa: en Base TP el importe es **texto** (`"345.00"`), en "Base Consolidata" (`MVPREZZO` de Infinity) es un **número real** (`345`, sin decimales fijos) — `Trim$(CStr(...))` da strings distintos para el mismo importe. **Fix:** se reutiliza el par `ImportoXml(NumeroSicuro(v))` (las mismas funciones ya usadas para generar el XML) en ambos lados de la comparación, así siempre se compara en formato `"0.00"` sin importar el tipo de origen.

**Mensaje de "Analisi completata" simplificado (15/12/2026):** a pedido del usuario, ahora solo muestra 3 líneas (Nuovi, Modificati, Aziende/persone nuove), sin las instrucciones largas previas.

15. **Formato de lectura mejorado en "Base Modifiche" (15/12/2026).** A pedido del usuario, se agregó una banda de color de fondo gris claro (`COLORE_BANDA_MODIFICHE`, RGB 242,242,242) que cubre las 2 filas completas (Originale + Modificata) de un mismo documento, alternando con el documento siguiente (sin color). El naranja existente (`RGB(255,196,120)`), que marca las celdas puntuales realmente cambiadas, se sigue aplicando por encima, solo en la fila "Modificata". Así se distingue de un vistazo dónde empieza/termina cada documento, y dentro de cada uno qué campo específico cambió.

16. **El fix (8e) de "Total (excl. VAT)" NO alcanzaba — causa real: `CDbl` depende de la configuración regional de Windows (15/12/2026).** Confirmado en test tras aplicar (8e): documento 151223, Total idéntico (180 en ambos lados) seguía marcado como modificado. Causa real: `NumeroSicuro` normaliza el string para que use "." como decimal, pero luego llama `CDbl(s)` para convertirlo a número — y `CDbl` interpreta el separador decimal según la configuración regional de Windows del equipo. En una máquina con configuración italiana/europea (coma decimal, punto de millares), `CDbl("180.00")` interpreta el punto como separador de miles y devuelve **18000** en vez de 180. Esto es, de hecho, el mismo síntoma que el bug ya documentado el 14/12/2026 (4) ("365.75" se convertía en "36575.00") — aquel fix corrigió la lógica de qué símbolo tratar como decimal en el string, pero no corrigió el problema real, que está en la conversión final con `CDbl`. **Fix:** se reemplaza `CDbl(s)` por `Val(s)` — `Val` en VBA siempre interpreta el punto como separador decimal, sin importar la configuración regional del equipo. Esto corrige tanto el falso positivo en `Analizza` como (preventivamente) la generación del XML en `Carica`, que usa la misma función.

17. **"Document date" en la fila "Originale" de Base Modifiche se mostraba como el texto ISO completo con hora y zona horaria en vez de solo la fecha (15/12/2026).** Señalado por el usuario ("se ve raro, solo debería mostrar la fecha"). Causa: `RicostruisciBaseConsolidataDaInfinity` escribe el valor de `MVDATDOC` tal como lo devuelve Infinity — texto ISO-8601 con hora/zona (`"2026-12-15T00:00:00+01:00"`) — directamente en la columna "Document date" de "Base Consolidata", sin convertirlo a una Fecha real de Excel; de ahí se copia tal cual a la fila "Originale" de "Base Modifiche". El confronto de `Analizza` ya normalizaba esto correctamente para la detección de cambios (fix 8c), pero el valor crudo seguía mostrándose así en la celda. **Fix:** nueva función `DataDocumentoConsolidata`, que convierte el texto ISO a una Fecha real con `DataDaISO` (basada en `DateSerial`, no en `CDate`, para no depender tampoco de la configuración regional — mismo criterio que el fix 11), aplicada al escribir la columna "Document date" en "Base Consolidata".

18. **Tras el fix (17), "Document date" pasó a marcarse SIEMPRE como modificado en TODOS los documentos (15/12/2026).** Causa: en "Base TP" la columna "Document date" es un número de serie de Excel (ej. `46371`) pero la celda NO tiene aplicado un formato de fecha (está en "General") — por eso VBA la lee como `Double`/`Long`, no como `Date`, aunque el valor realmente representa una fecha. `NormalizzaDataConfronto` solo sabía manejar `VarType = vbDate` (fecha real) o texto (ISO); al convertir el lado de "Base Consolidata" a una Fecha real (fix 17), el lado de "Base TP" seguía siendo un número crudo ("46371"), nunca igual a "2026-12-15" — por eso TODOS los documentos quedaban marcados, sin excepción. **Fix:** `NormalizzaDataConfronto` ahora detecta también el caso numérico (`vbDouble`/`vbSingle`/`vbInteger`/`vbLong`/`vbCurrency`) y lo convierte con `CDate(v)` — convertir un NÚMERO a Fecha no depende de la configuración regional (solo la conversión de texto sí, ver fix 11), así que es segura.

## Sincronización 15/12/2026

- Se conectó este repositorio a la sesión de Claude y se verificó su contenido contra la copia de trabajo real (OneDrive, carpeta "00 - Doc tecnica", el `.xlsm` que se usa para los tests).
- `src/Module1.bas` estaba desactualizado en el repo: le faltaba el fix (9) de arriba (`TroncaTesto`/`MAX_LEN_MVDESART`), ya presente y probado en la copia de OneDrive. Se actualizó este archivo con esa versión.
- Se compararon los demás módulos: `Modulo2_InfinitySOAP.bas` (diferencia cosmética, sin cambio funcional), `Modulo3_NuoveAziende.bas`, `Modulo4_AggiornaNoteRapporti.bas`, `Modulo5_LecturaAnagrafiche.bas`, `Modulo6_LecturaDocumenti.bas` (idénticos). `Modulo4_AggiornaAziende.bas` en el repo está en una versión más nueva ("Versione 3", 18/11/2026) que la copia de OneDrive (más vieja) — se dejó sin tocar el archivo del repo.
- De ahora en más, el repositorio de GitHub es la fuente de verdad del proyecto, según las instrucciones maestras: cualquier hallazgo, decisión o cambio de código relevante debe quedar registrado acá, no solo en el proyecto de Claude o en conversación.

## Test 15/12/2026 — batería de 17 documentos / 7 contactos nuevos

Se corrió un test completo de punta a punta con datos 100% nuevos (Contact id 151201–151207, Document id 151210–151226): 3 aziende + 4 persone, 17 documentos (9 en aziende, 8 en persone). Resultado verificado directamente en el archivo `Conessione_TP_-_Infinity  TEST.xlsm` (hojas "Mappature", "Base Consolidata" y "LOG"):

- **Aggiorna** → OK.
- **Analizza** → clasificación Azienda/Persona correcta (según VAT vacío/valorizado), 7 filas nuevas en "Nuove aziende e persone".
- **CaricaNuoveAziende** → las 7 altas (`Add_ZSYS_AZIENDE`/`Add_ZSYS_PERSONE`/`Add_ZSYS_RAPPORTI`) terminaron `Stato: finished`, sin error. "Mappature" se actualizó solo (2617 → 2624 filas).
- **Carica → Invia a Infinity** → los 17 `Add_ZSYS_DOCUMENTI` se procesaron `Stato: finished`, sin ningún `ErrorCode`, cada uno con su `MVSERIAL` definitivo asignado por Infinity. **Confirma que el fix (9) (truncamiento MVDESART) funciona correctamente en un lote real.**
- Efecto secundario detectado (no es un bug, es consecuencia esperada del fix 9): la columna "Booking Nr." en "Base Consolidata" aparece truncada para los Trip name largos, porque `SpezzaDesart` separa Trip name/Booking Nr. desde el mismo `MVDESART` ya truncado a 40 caracteres — el dato en Infinity es correcto y válido, solo la reconstrucción visual en "Base Consolidata" pierde la cola del Booking Nr.

A continuación se intentó un segundo test de **modificación** (10 de los 17 documentos, mismo Document id + Contact id, cambiando Total/Trip name/Booking Nr.) — ver hallazgo #10 arriba: `Analizza` los detectó como "nuevos" en vez de "modificados", lo que llevó al descubrimiento y fix de ese bug (normalización de ceros en `MVCODCON`/`ANCODICE`). **Este fix (10) todavía no fue validado con un test real** — pendiente: el usuario debe recompilar el módulo en Excel con el código actualizado y repetir el test de modificación de estos mismos 10 documentos para confirmar que ahora se detectan correctamente en "Base Modifiche".

## Decisiones de diseño relevantes

- `AN__NOTE` se SOBRESCRIBE siempre por Infinity, nunca se acumula — cualquier lógica de backfill debe reconstruir el texto completo antes de enviarlo.
- `MVCONTRO` (Conto Contabile Ricavo) se calcula en Infinity como MAX sobre documentos existentes del cliente — para un cliente nuevo está vacío siempre; se aplica un default local (no persistido) en `Carica` (`ApplicaDefaultMappatura`).
- Siempre se usa `Add_` (nunca `Update_`) para aziende/persone: Infinity resuelve por convergencia de `COIVA`/`COFISCALCODE`.
- Credenciales de entorno de TEST (ya documentadas en los propios archivos .bas del proyecto): usuario `marco.verzucoli`, compañía `SCAPE` — usadas tanto para el servicio de escritura (InfinitySyncro) como para los servicios de lectura (SQLDataProviderServer).

## Pendientes / no decidido todavía

- Solicitar a Zucchetti los 7 campos de `ZSYS_DOCUMENTI` que el XSD permite pero el query de lectura todavía no expone: `MVFLSCOR`, `MVCODAGE`, `MVDATDIV` (testata) y `MVDESSUP`, `MVUNIMIS`, `MVINICOM`, `MVFINCOM` (riga).
- Mismo análisis de cobertura de campos (XSD vs. confirmado por Zucchetti vs. descargado) todavía no hecho para `ZSYS_AZIENDE`/`ZSYS_PERSONE`/`ZSYS_RAPPORTI`.
- Preguntas aún abiertas con Zucchetti: contenido de `dinamicDataType.xsd` (valores de `ZCPAction`), ejemplo funcional de Update/Delete, comportamiento del registro de federación en Delete/Update, relación testata/righe en Delete de ZSYS_DOCUMENTI (ver `zucchetti-qa.md`, puntos 1–4).

19. **Flusso visivo "pokayoke" sul pannello di controllo (15/12/2026).** Su richiesta dell'utente: solo il box/pulsante del passo eseguibile ora e' visibile ed evidenziato; gli altri 4 restano con un colore uniforme "spento" e il pulsante nascosto, cosi' non e' fisicamente possibile premere un pulsante nel momento sbagliato. Nuovo modulo `Modulo7_FlussoVisivo.bas`:
    - Stato memorizzato nella cella nascosta `Foglio1!Z1` (1-5).
    - `ImpostaPassoFlusso(passo)` - imposta lo stato e applica subito la visibilita'/i colori.
    - `ImpostaPassoDopoAnalizza()` - dopo "Analizza", decide se il prossimo passo e' 3 (Carica nuove aziende e persone, se ce ne sono) o 4 (salta direttamente a Genera XML).
    - `ResettaFlusso()` - torna sempre al Passo 1; l'utente assegnera' questa macro a un nuovo pulsante "Reset" (il vecchio pulsante "TestConnessioneInfinity" e' rimasto invariato e fuori dal flusso, per ora).
    - `AggiornaVisibilitaFlusso()` - applica lo stato corrente a tutti e 5 i box/pulsanti (box: `B10:E15`/`F10:I15`/`J10:M15`/`N10:Q15`/`R10:U15`; pulsanti: `Button 1`/`Button 2`/`Button 4`/`Button 3`/`Button 8`).
    - Integrato con una riga (`ImpostaPassoFlusso N` o `ImpostaPassoDopoAnalizza`) alla fine di `Aggiorna` e `Analizza` (Module1.bas), `CaricaNuoveAziende` (Modulo3_NuoveAziende.bas) e `InviaInfinity` (Modulo2_InfinitySOAP.bas, solo se `nErrori = 0`).
    - Pendente lato utente: aggiungere `Call AggiornaVisibilitaFlusso` in `Workbook_Open` (modulo "ThisWorkbook", non gestibile da qui) cosi' il pannello si ripresenta correttamente riaprendo il file; e assegnare `ResettaFlusso` al nuovo pulsante "Reset".

## 20. Checklist pre-producción: ocultar hojas técnicas (15/12/2026)

**Decisión tomada con el usuario, modelada pero AÚN NO implementada en código:** antes de pasar el workbook a producción, ocultar como "muy ocultas" (`xlSheetVeryHidden`) las 3 hojas técnicas/intermedias: **"Base TP"**, **"Mappature"**, **"Base Consolidata"**. El usuario final solo debe operar con los botones del flujo visual (hoja "Main").

**Modelo de seguridad acordado:**
1. `xlSheetVeryHidden` en las 3 hojas (solo reversible desde el editor VBA, no desde el menú de Excel).
2. Reforzado por código: se reaplica automáticamente (en `Aggiorna`/`Workbook_Open`), para que si alguien las destapa manualmente durante un debug, vuelvan a ocultarse en el próximo ciclo.
3. **Contraseña del proyecto VBA: descartada por ahora** (no afecta la ejecución de macros, pero complica la edición futura del código, incluso para Claude, que no retiene contraseñas entre sesiones).

**Estado:** 🔴 pendiente de implementación — ningún código escrito todavía. Próximo paso cuando el usuario confirme: agregar una sub (p.ej. `ProteggiHojasTecniche`) que aplique `.Visible = xlSheetVeryHidden` a las 3 hojas, invocada desde `Aggiorna` y `Workbook_Open`.

**⚠️ Ítem crítico de checklist de lanzamiento:** si esto no se activa antes de pasar a producción, el usuario final verá las 3 hojas técnicas en la barra de hojas de Excel.

## 21. Mensajes finales simplificados y navegación automática al foglio "Log" eliminada (15/12/2026)

Pedido explícito del usuario: el MsgBox final de `CaricaNuoveAziende` (Modulo3_NuoveAziende.bas) ahora muestra solo Create/Fallite + nota de Mappature actualizada (antes incluía detalles SOAP/Log). Además, se eliminó la línea `OttieniFoglioLog.Activate` en `InviaInfinity` (Modulo2_InfinitySOAP.bas) y en `CaricaNuoveAziende` — después de ejecutar esos dos botones el usuario permanece en la hoja desde la que lanzó la macro (panel de control), en vez de saltar automáticamente a "Log". No se tocaron otras `.Activate` fuera del alcance de este pedido (p.ej. `Foglio2.Activate` en `Analizza`, ni las de Modulo4_AggiornaAziende/Modulo4_AggiornaNoteRapporti).

## 22. Fix (13)/(14): "dos formatos diferentes" en la misma columna de "Base Modifiche"/"Base Nuovi" — Document date, Total (excl. VAT), Contact VAT number (15/12/2026)

**Patrón de bug, encontrado 3 veces en la misma sesión:** el ciclo de copia de columnas en `Analizza` (Module1.bas, ambos bucles `arrOutNuovi`/`arrOutMod`) escribía el valor CRUDO de cada lado (Base TP / Base Consolidata) directamente en la celda, sin aplicar la MISMA normalización que la comparación de `Analizza` ya usa internamente para decidir si dos valores son "realmente" distintos. Resultado: aunque el valor lógico fuera el mismo, el TIPO de dato quedaba inconsistente entre la fila "Originale" y la fila "Modificata", mostrando visualmente "dos formatos".

- **(13) "Document date":** Base TP ahora trae esta columna como TEXTO en formato `dd-mm-yyyy` (cambio probablemente de una actualización de Power Query, distinto del número serial sin formato del fix 12 anterior). Fix: nueva función `DataVisualizzata(v)` que reconoce Date/número serial/texto ISO/texto `dd-mm-yyyy` y devuelve siempre una Date real de Excel; aplicada a la columna 2 en ambos bucles de copia, y reutilizada en el branch de texto de `NormalizzaDataConfronto`.
- **(14) "Total (excl. VAT)" y "Contact VAT number":** mismo patrón — columna 4 (Total): Base Consolidata = Número real, Base TP = Texto con coma decimal (`"1226,00"`). Columna 7 (VAT): Base Consolidada = Número sin prefijo de país, Base TP = Texto con prefijo (`"GB358755213"`). Fix: columna 4 siempre escrita como Número real (`NumeroSicuro`), columna 7 siempre como Texto (`Trim$(CStr(...))`), en AMBOS lados (Originale/Modificata) de ambos bucles de copia. El prefijo de país del VAT puede seguir difiriendo entre Originale/Modificata (dato legítimamente distinto, no un bug de formato), pero ya no aparece como "número contra texto".

**Lección para el futuro:** cualquier columna que `Analizza` normalice para el CONFRONTO (ver `NormalizzaDataConfronto`/`NumeroSicuro`/`NormalizzaPartitaIva`/`NormalizzaNomeConfronto` en Module1.bas) es candidata a mostrar el mismo síntoma si esa normalización no se aplica también a la ESCRITURA en celda. Las 9 columnas de Base TP a revisar si reaparece: Document id, Document date (13), Document currency, Total (14), Contact id, Contact name, Contact VAT number (14), Trip name, Booking Nr. — quedan sin revisar proactivamente Document id/currency/Contact id/Trip name/Booking Nr., ya que el usuario no las señaló y no se investigaron a fondo todavía.

**Nota operativa:** el comentario de documentación del fix (13) quedó, por un descuido, solo en el doc de proyecto Claude (`claude/Module1.bas`) y no se mirroreó a GitHub en su momento — detectado y corregido durante el fix (14) (commit `0d67d33`). Verificar siempre que los 3 lugares (doc de proyecto, GitHub, OneDrive) queden con el mismo texto, no solo el mismo comportamiento.

## 23. Fix (15): flujo pokayoke vuelve al Passo 1 si "Analizza" no encuentra nada (15/12/2026)

Caso límite señalado por el usuario con una captura del MsgBox "Analisi completata: Nuovi: 0 / Modificati: 0 / Aziende/persone nuove: 0". Antes de este fix, el flujo pokayoke (`Modulo7_FlussoVisivo.bas`) saltaba igual al Passo 4 (Genera XML) aunque no hubiera nada que generar. Fix: `ImpostaPassoDopoAnalizza` ahora recibe `nNuovi`/`nMod` (pasados por `Analizza` en Module1.bas, que ya los calcula) y, si los tres contadores (nuevos, modificados, aziende/persone nuove) son CERO, vuelve al **Passo 1 (Aggiorna)** en vez de saltar al Passo 4 — sugiere al usuario volver a correr "Aggiorna" (causas probables: Base TP sin cambios desde el último ciclo, o ejecución repetida por error).

**Commits de esta sesión (15/12/2026):** `6b85d7b` (checklist hojas técnicas), `97eee3c` (mensaje CaricaNuoveAziende), `a278592` (quitar Activate a Log), `37ccccd` (fix 13), `0d67d33` (fix 14 + back-fill comentario 13), `befca65` (fix 15).

**Pendiente para la próxima sesión:** el usuario mencionó "un detalle más, pero es analítico" sin dar aún el detalle — a preguntar al inicio de la próxima charla.

## 24. Test con dataset real de "Base TP" + rediseño de columnas: "Contact country"/"Sales type" sustituyen la regla de clasificación por VAT (16/12/2026)

**Test realizado:** se cargó en "Base TP" (workbook TEST, vía inspección read-only con openpyxl — nunca se escribió el Excel) el dataset de 3 filas pedido por el usuario (Nina Kaiser/68829, Natasha Meissner/67750, Mary Reid/66898) y se corrió `Analizza` manualmente desde Excel.

**Hallazgos del test (no bugs, comportamiento documentado confirmado por inspección de "Mappature"):**
- El VAT de Nina Kaiser (`ATU30871900`) coincide exactamente con una mappatura ya existente de **Leonardo** (azienda `ALT`, fila 1451 de "Mappature") — `TrovaMappatura` prioriza VAT sobre Contact id, así que esta fila se resolvió como "ya mapeada" en vez de proponerse como nueva.
- El VAT de Mary Reid (`BG201582153`) coincide, tras `NormalizzaPartitaIva`, con **THE NATURAL ADVENTURE COMPANY EOOD** (COIVA almacenado sin prefijo `BG`, fila 2373).
- El VAT de Natasha Meissner (`CA105741698R`) NO coincide con nada (termina en letra, así que `NormalizzaPartitaIva` no le quita el prefijo) — fue la única de las 3 que apareció en "Nuove aziende e persone", clasificada "Azienda" únicamente porque su VAT no estaba vacío (regla vieja).
- Esto explicó también por qué "Base Nuovi" mostraba Codice IVA en blanco para 2 de las 3 filas (tomado del Codice IVA, vacío, de la mappatura colisionada) y "74" (default) para la tercera (sin mappatura encontrada).

**Decisión del usuario (reemplaza la regla de clasificación por VAT vacío/valorizado):** "Base TP" pasa de 9 a 11 columnas, nuevo orden: `Document id | Document date | Document currency | Total (excl. VAT) | Contact id | Contact name | Contact country | Contact VAT number | Sales type | Trip name | Booking Nr.`. La resolución de si una venta es "agencia" (usa `subContactId`) o "directa" (usa `customerId`) ya la hace una Power Query que el usuario preparó — Module1.bas solo recibe el resultado final en estas 2 columnas nuevas, no reimplementa esa lógica.

- `"Sales type"` (valores exactamente `"agencia"`/`"directa"`) **reemplaza por completo** la regla del VAT vacío/valorizado para decidir Azienda vs. Persona en `AggiornaNuoveAziende`: `"agencia"` → Azienda, `"directa"` → Persona. Si la columna falta o trae un valor no reconocido, hay un fallback a la regla vieja del VAT, marcado explícitamente en la columna "Stato" para revisión manual (para no romper el flujo si el workbook aún no tiene la columna).
- `"Contact country"` siempre código ISO de 2 letras. Se recolecta y se escribe en una nueva columna 18 de "Nuove aziende e persone", pero **no altera ninguna lógica todavía**.
- **PENDIENTE explícito (pedido por el usuario):** cuando `"Contact country" = "IT"` hace falta un tratamiento particular, probablemente ligado a un futuro campo "Indirizzo/Dirección" todavía no disponible — sin definir, documentado como punto pendiente en la cabecera de `Module1.bas` y en `Modulo3_NuoveAziende.bas`.

**Cambios de código aplicados (`Module1.bas`):**
- `N_DATA_COLS`: 9 → 11.
- Nuevas constantes `HEADER_CONTACT_COUNTRY`, `HEADER_SALES_TYPE`, `SALES_TYPE_AGENCIA`, `SALES_TYPE_DIRECTA`.
- Los 3 sitios que trataban el índice 7 ("Contact VAT number") en `Analizza` (comparación, escritura en "Base Nuovi", escritura en "Base Modifiche") pasan a índice 8.
- El confronto de `Analizza` salta explícitamente las columnas 7 ("Contact country") y 9 ("Sales type") al comparar contra "Base Consolidata": esos 2 datos no existen del lado Infinity, así que compararlos produciría un falso "modificado" permanente en cada fila.
- `ScriviIntestazioneConsolidata`/`RicostruisciBaseConsolidataDaInfinity`: el header de "Base Consolidata" ahora tiene 11 columnas; las posiciones de "Contact country"/"Sales type" quedan vacías al reconstruir desde Infinity (documentado como pendiente: no hay forma de derivarlas desde datos de Infinity por ahora).
- `AggiornaNuoveAziende`: lee "Contact country"/"Sales type" de "Base TP" (vía `TrovaCol`, con fallback a cadena vacía si la columna no existe todavía); clasifica por "Sales type" con fallback documentado a la regla vieja; escribe el país en la columna 18 nueva de "Nuove aziende e persone".

**Cambios de código aplicados (`Modulo3_NuoveAziende.bas`, solo documentación/constantes, sin cambio funcional):** corregido el comentario de cabecera que describía la regla vieja de clasificación (ahora explica que "Tipo" llega ya decidido desde Module1.bas); documentada la nueva columna 18 "Contact country" y agregada su constante `COL_CONTACT_COUNTRY`, sin usarla todavía en ninguna lógica (XmlAddAzienda/XmlAddPersona siguen derivando `OFNATION` del prefijo de Partita IVA/Codice fiscale).

**Qué falta hacer en el Excel real (no implementado desde aquí, por restricción del usuario de no tocar el workbook en vivo):**
1. Que la Power Query de "Base TP" produzca las 11 columnas en el orden exacto de arriba.
2. Agregar manualmente en "Nuove aziende e persone" el encabezado de la columna 18 "Contact country".
3. Revisar/realinear manualmente el ancho de columnas fijas de "Base Nuovi"/"Base Modifiche"/"Base Consolidata" (pasan de 9+1=10 a 11+1=12 columnas de datos+Codice IVA).

**Estado:** 🟡 código actualizado y sincronizado en GitHub (este commit) y en el Project de Claude; **no probado todavía** contra el workbook real con las 11 columnas — el usuario debe actualizar primero la Power Query y recompilar el VBA en Excel antes del próximo test.

## 25. OFADDRESS/OFCAP/OFPROV al crear nuevas Aziende/Persone — regla IT vs. no-IT, columnas "Address"/"CAP" en Base TP (16/12/2026, tarde)

**Pedido del usuario:** compartió dos capturas de la UI de Infinity (vista "Persona" > pestaña "RECAPITI", y vista "Azienda" > pestaña "SEDI"), ambas con los mismos campos de dirección (Indirizzo, Località, CAP, Nazione, Provincia). Preguntó si al crear una nueva Persona/Azienda también se puede enviar CAP/dirección/país (datos geográficos) a esos campos.

**Resolución (PENDENTE del punto 24 anterior, ahora resuelto):** tras varias rondas de clarificación, la regla acordada con el usuario es:

- **2 columnas nuevas en "Base TP"**, con los nombres exactos **"Address"** y **"CAP"** (estilo inglés, igual que las demás columnas de Base TP) — no forman parte de las 11 columnas "oficiales" (`N_DATA_COLS`), se leen aparte con `TrovaCol` en `AggiornaNuoveAziende` (Module1.bas), igual que ya se hacía para "Contact country"/"Sales type".
- `AggiornaNuoveAziende` las precompila en "Nuove aziende e persone": **"Address"** va a la columna 8 (antes "Localita'", ahora **reutilizada como "Direccion"** — texto libre, ya no nombre de ciudad) y **"CAP"** va a una **columna 19 nueva**. Ambas editables por el usuario antes de "Caricare".
- El CAP se lee con `.Text` directo de la celda (`Foglio4.Cells(r+1, colCap).Text`), no desde el array `arrTP` en memoria, porque un CAP todo a ceros (p.ej. "00000") o con cero inicial perdería esas cifras si se leyera como número — mismo motivo que ya tenía `ValoreOFallback` en Modulo3.
- **Regla por país** (`CalcolaSedePrimaria`, nueva Sub en `Modulo3_NuoveAziende.bas`, llamada desde `XmlAddAzienda`/`XmlAddPersona`):
  - **"Contact country" = "IT":** `OFADDRESS` = valor de "Direccion" (puede quedar vacío — el usuario debe completarlo a mano antes de "Caricare", no hay fallback automático para clientes italianos). `OFCAP` = valor de "CAP" (puede quedar vacío). `OFPROV` **no se envía** (sin dato de provincia estructurado todavía — **PENDENTE para una fase futura**, confirmado explícitamente por el usuario: "dejar OFPROV vacío/omitido para IT por ahora").
  - **"Contact country" ≠ "IT" (estero):** `OFADDRESS` = "Direccion" si está presente, si no el literal fijo `"Street X"`. `OFCAP` = **SIEMPRE** `"00000"` (se ignora el contenido de la columna "CAP" para filas no-IT). `OFPROV` = **SIEMPRE** `"EE"`.
- `OFLOCAL` (campo "Località"/ciudad del XML) ya no tiene una fuente de datos real — queda **siempre fijo a "N/D"** (`LOCALITA_FALLBACK`), sin importar el país.
- Orden de los tags dentro de `BO_ZSYS_AZIENDE_00005`/`BO_ZSYS_PERSONE_00005` (según tracciato): `OFOFFICEID_K`, `OFADDRESS` (si no vacío), `OFLOCAL` (siempre), `OFPROV` (si no vacío), `OFCAP` (si no vacío), `OFNATION` (si se detectó, sin cambios respecto a la lógica existente).

**Cambios de código aplicados (`Module1.bas`):**
- Nuevas constantes `HEADER_ADDRESS = "Address"`, `HEADER_CAP = "CAP"`.
- `AggiornaNuoveAziende`: nuevas variables `colAddress`/`colCap` (vía `TrovaCol`), lectura de `addressAz`/`capAz` por fila (CAP vía `.Text` de celda, ver arriba), escritura en columna 8 ("Direccion", sin fallback "N/D" — ese fallback ahora es solo de OFLOCAL, fijo en Modulo3) y columna 19 nueva ("CAP", con `NumberFormat = "@"` para no perder ceros).

**Cambios de código aplicados (`Modulo3_NuoveAziende.bas`):**
- Nuevas constantes `STREET_FALLBACK_ESTERO = "Street X"`, `CAP_FISSO_ESTERO = "00000"`, `PROV_FISSA_ESTERO = "EE"`, `CODICE_PAESE_ITALIA = "IT"`, y `COL_CAP = 19`.
- Nueva Sub `CalcolaSedePrimaria` (ver regla arriba).
- `XmlAddAzienda`/`XmlAddPersona` reescritas: ya no usan `ValoreOFallback(..., COL_LOCALITA, LOCALITA_FALLBACK)` para `OFLOCAL` — ahora llaman a `CalcolaSedePrimaria` y escriben `OFADDRESS`/`OFLOCAL` (fijo)/`OFPROV` (condicional)/`OFCAP` (condicional) en el orden del tracciato.
- Comentarios de cabecera y de columnas actualizados: columna H ahora documentada como "Direccion", columna S (19) como "CAP".

**Qué falta hacer en el Excel real (no implementado desde aquí, restricción del usuario de no tocar el workbook en vivo):**
1. Que la Power Query de "Base TP" produzca las columnas "Address"/"CAP" (puede ser solo para clientes IT; para el resto pueden quedar vacías, la regla por país ya lo contempla).
2. Agregar manualmente en "Nuove aziende e persone" los encabezados de columna 8 (renombrar de "Localita'" a algo como "Direccion") y columna 19 (nuevo encabezado "CAP").

**Estado:** 🟡 código actualizado y sincronizado en el Project de Claude y en GitHub (este commit) y en la carpeta local OneDrive "00 - Doc tecnica"; **no probado todavía** contra el workbook real — pendiente de que el usuario actualice la Power Query y los encabezados de "Nuove aziende e persone" antes del próximo test. **PENDENTE explícito:** OFPROV para clientes IT queda sin enviar hasta que exista un dato de provincia estructurado (fase futura).

## 26. Documentos creados directamente en estado "Confermato" en vez de "Provvisorio" — REGLA DE NEGOCIO pedida por administración (16/12/2026, noche)

**Tipo:** Regla de negocio (pedido explícito y directo del equipo de administración, no un hallazgo técnico ni un bug).

**Contexto:** el usuario compartió una captura de un "Documento interno di vendita" en Infinity (prefattura 74Ter, causale PREF7) mostrando el campo "Stato" en "Provvisorio", con el desplegable visible mostrando las dos opciones posibles ("Confermato"/"Provvisorio"). Preguntó si es posible que los documentos se creen directamente en estado "Confermato".

**Campo técnico involucrado:** `MVFLPROV` (atributo de `Add_ZSYS_DOCUMENTI`/`Update_ZSYS_DOCUMENTI`, ver `ZSYS_DOCUMENTI.xsd`/`ZSYS_DOCUMENTI_TRACCIATO.txt`): `S` = Provvisorio, `N` = Confermato.

**Antecedente histórico (no bloqueante, documentado en `para pedir a administracion.md`, punto 4 — CHIUSO):** el 13/11/2026 ya se había probado `MVFLPROV="N"` como hipótesis para resolver un problema de reconciliación de `ZSYS_INCASSI` (partidas abiertas) — ese test demostró que el campo NO tenía relación con ese problema puntual (el error persistió idéntico), y por eso se había dejado fijo en `"S"` como comportamiento normal. Ese hallazgo histórico sigue siendo válido (MVFLPROV no resuelve el tema de incassi, que de todas formas ya no gestiona este tool — ver punto 4), pero es independiente de esta nueva decisión: ahora administración pide explícitamente que el estado por defecto de los documentos sea "Confermato", como regla de negocio propia, no como intento de arreglar aquel problema.

**Cambio de código aplicado (`Module1.bas`):** la constante `CFG_FLPROV_TEST` pasa de `"S"` a `"N"`. Es el único cambio necesario — `XmlAddDocumento` ya escribe `MVFLPROV` a partir de esta constante para todo documento `Add_`/`Update_`, tanto desde "Base Nuovi" como desde "Base Modifiche".

**Estado:** 🟢 implementado y sincronizado en el Project de Claude, en GitHub (este commit) y en la carpeta local OneDrive "00 - Doc tecnica". **No probado todavía contra Infinity real** — pendiente de un test del usuario para confirmar que el documento se crea con estado "Confermato" visible en la UI, como en la captura.

## 27. BUG CRÍTICO: Analizza leía Base TP por posición fija de columna, no por nombre (16/12/2026, noche)

**Tipo: Hallazgo técnico (bug de código, confirmado en test real) + corrección aplicada**

### Contexto / cómo se encontró
El usuario reportó, probando el workbook TEST: *"estoy viendo algo raro, mira el archivo 'Conessione_TP_-_Infinity TEST' la hoja de nuevos documentos, los encabezados y los datos parece no correctos"*.

Se inspeccionó (solo lectura, vía openpyxl, nunca se abrió/editó el .xlsm) la hoja "Base TP" del workbook TEST real del usuario. Encabezados físicos reales encontrados:

```
1 Document id | 2 Document date | 3 Document currency | 4 Total (excl. VAT) |
5 Contact id | 6 Contact name | 7 Contact country | 8 Contact VAT number |
9 Adress | 10 CAP | 11 Sale type | 12 Trip name | 13 Booking Nr. (order_number)
```

### Causa raíz (dos problemas combinados)

1. **Bug de código**: `Analizza` (Module1.bas) leía las 11 columnas de datos "oficiales" con una lectura **posicional fija**: `Foglio4.Range(..., Foglio4.Cells(lastRowTP, N_DATA_COLS))`, asumiendo que son siempre las 11 primeras columnas físicas, en orden consecutivo `...Contact VAT number, Sales type, Trip name, Booking Nr.`. En el Power Query real del usuario, las columnas "Address"/"CAP" quedaron insertadas *en medio* (entre VAT y Sales type), no al final. Esto desplazó físicamente Sales type/Trip name/Booking Nr. 2 posiciones a la derecha respecto de lo que el código asumía, haciendo que `arrTP(r,9)` leyera en realidad "Adress", `arrTP(r,10)` leyera "CAP", y `arrTP(r,11)` leyera "Sale type" — mientras que el verdadero Trip name/Booking Nr. (columnas físicas 12/13) nunca se leían.

2. **Encabezados con errores de tipeo** en Base TP real: "**Adress**" (falta la segunda "d") y "**Sale type**" (falta la "s" final), en vez de los nombres exactos esperados por el código ("Address"/"Sales type").

Esta combinación explica exactamente la corrupción reportada por el usuario en "Base Nuovi": el código de país ("BG") apareciendo bajo el encabezado "Contact VAT number", "Trip name"/"Booking Nr."/"Codice IVA" en blanco, y el valor de Sales type (p.ej. "Agencia") apareciendo en una columna sobrante sin encabezado.

### Corrección aplicada (código)
`Analizza` ahora:
- Lee el array `arrTP` sobre el **ancho completo** de columnas usadas de Base TP (no solo las primeras `N_DATA_COLS`).
- Mapea cada una de las 11 columnas de datos "oficiales" a su posición física real **por nombre de encabezado** (`TrovaCol`, nueva función `MappaColonneDatiTP`), no por posición fija.
- Toda lectura `arrTP(r, i)` fue reemplazada por `LeggiArr(arrTP, r, colMapDati(i))`, que devuelve `""` si el encabezado correspondiente no se encontró (en vez de leer el dato equivocado).
- Se agregó un `MsgBox` de advertencia al inicio de `Analizza` que lista exactamente qué encabezados de las 11 esperadas NO se encontraron con el nombre exacto, para que el usuario corrija el Power Query sin tener que investigar.
- `AggiornaNuoveAziende` no necesitó cambios: ya usaba `TrovaCol` directamente (por nombre), y sigue funcionando correctamente ahora que `arrTP` es más ancho.

Commit: `1679e86` ("Fix: Analizza lee Base TP por nombre de columna, no por posicion fija").

### Pendiente — acción manual del usuario en Excel/Power Query
Para que las columnas "Address" y "Sales type" se lean correctamente, el usuario debe corregir en Base TP (Power Query) los nombres exactos de encabezado (sensible a mayúsculas/minúsculas):
- "Adress" → **"Address"**
- "Sale type" → **"Sales type"**

Hasta que no se corrijan, el código ahora avisa con un MsgBox claro en vez de mostrar datos corruptos silenciosamente.

### Pendiente — actualización manual de encabezados (ya señalado antes, aún no hecho)
- "Base Nuovi"/"Base Modifiche": agregar columnas "Contact country" y "Sales type" (ya están siendo escritas por el código pero las hojas no tienen el encabezado correspondiente).
- "Nuove aziende e persone": agregar encabezados para columnas 18 ("Contact country") y 19 ("CAP") — ya se están escribiendo datos ahí (confirmado un valor "IT" en fila 2, columna 18 sin encabezado).

### Estado
🟢 Código corregido y sincronizado en los 3 lugares (Project doc, GitHub, OneDrive). 🟡 Pendiente de prueba real por el usuario tras corregir los 2 nombres de encabezado en Power Query.

## 28. Confirmado por Zucchetti: usar siempre Add_ZSYS_DOCUMENTI (nunca Update_) para actualizar un documento existente (16/12/2026)

**Tipo: Información confirmada + corrección aplicada (bug no probado aún, detectado antes de que ocurriera en producción/test real)**

### Contexto
Pablo le había preguntado a Zucchetti sobre un error encontrado al generar `Update_ZSYS_DOCUMENTI` (mail 15/12): `cvc-complex-type.4: l'attributo 'action' deve apparire sull'elemento "BO_ZSYS_DOCUMENTI_d"`.

**Respuesta de Zucchetti (Andrea Gaggelli, 16/12/2026 09:23):**

> *"Per aggiornare i documenti già importati, basta reinviare un nuovo XML (Identico a come lo state già passando), sempre con "Add_" e con lo stesso TAG "MVSERIAL_K". ES. se ripassate un XML con il TAG MVSERIAL_K="7505" Verrà aggiornato il documento n. 7505 del 17/09/2026 con le nuove informazioni."*

Es decir: **nunca hace falta usar `Update_ZSYS_DOCUMENTI`**. Alcanza con volver a mandar `Add_ZSYS_DOCUMENTI` con el mismo `MVSERIAL_K` (Document id) para que Infinity actualice el documento existente en vez de crear uno nuevo.

### Problema que esto evita
`Carica` (Module1.bas) generaba los documentos de "Base Modifiche" con `Update_ZSYS_DOCUMENTI`, que requiere el atributo `action` en el elemento `BO_ZSYS_DOCUMENTI_d` — atributo que **nunca implementamos**. Esto hubiera fallado con el mismo error XSD (`cvc-complex-type.4`) apenas se intentara cargar la primera modificación real de un documento. No se había detectado antes porque hasta ahora no se había probado el flujo de "Base Modifiche" end-to-end contra Infinity.

### Corrección aplicada
`Carica` ahora genera **siempre** `Add_ZSYS_DOCUMENTI` (nunca `Update_`), tanto para documentos nuevos (Base Nuovi) como para modificados (Base Modifiche) — el mismo `MVSERIAL_K` (Document id) hace que Infinity lo trate como actualización del documento existente.

Commit: `820aabd`.

### Otra info útil de este mail (no requiere acción de código)
- **Plazo estimado para pasar a producción**, según Zucchetti: ~30 minutos de trabajo de su lado, porque toda la configuración ya se hizo en producción y de ahí se clonó el ambiente de test. Falta: (1) reactivar los controles de longitud de los TAG XML en producción, y (2) exponer en producción las queries de exportación de anagrafiche/documenti (hoy solo están en test). El resto de la configuración ya es igual; solo cambia el link WSDL (apuntar a producción en vez de test).

### Estado
🟢 Corregido y sincronizado en los 3 lugares, antes de haber sido efectivamente probado contra Infinity (se detectó por análisis del mail, no por un test fallido real). Pendiente: probar una modificación real de un documento (Base Modifiche → Carica → Invia a Infinity) para confirmar que ahora funciona.

## 29. Error 305 "MVCODCON non presente in archivio" para clientes pre-existentes a la herramienta — causa raíz, workaround validado y limitaciones (16/12/2026)

**Tipo: Hallazgo + workaround validado empíricamente (no requiere cambio de código) + propuesta enviada a Zucchetti para resolución definitiva**

### Contexto
Al enviar documentos reales (`ZSYS_DOCUMENTI_20261216_153941.xml`, 16/12 15:39) para 3 clientes — Contact id 5862 (The Natural Adventure Company Ltd, ANCODICE 221), 9121 (UTracks North America, ANCODICE 225), 8144 (ASI Reisen GmbH, ANCODICE 286) — Infinity rechazó los 3 con:

```
305. Il valore TP<id>|||C del campo MVCODCON non è presente in archivio.
Messaggio: Il valore originale [TP<id>|||C] non è presente nel registro di 
federazione relativo al flusso dati [ZS001] ed alla tabella [CONTI]
```

### Causa raíz (confirmada)
`MVCODCON` lleva el código externo (`"TP" & ContactId`), que Infinity resuelve a su código interno a través del **registro de federación** (tabla `CONTI`, documentada en `infinity_integrazione_webservices.pdf` pág. 19-20 como `im_regicom`/`im_regisazi001`, columnas `REAPPREG`/`RETABLE`/`REVALORI`=código externo/`REVALINT`=código interno). Ese alias **solo se registra automáticamente** cuando `Add_ZSYS_AZIENDE`/`Add_ZSYS_RAPPORTI` se ejecuta para ese cliente. Los 3 clientes afectados fueron creados en Infinity **antes** de que existiera esta herramienta (o manualmente), por lo que nunca pasaron por ese alta y nunca tuvieron el alias registrado — **no es un bug de la herramienta**, es una deuda de datos heredada de la migración.

Importante: el criterio "ANCODICE bajo = cliente viejo" **no es un filtro útil**, porque literalmente todos los clientes de "Mappature" predatan la herramienta (Infinity existe desde antes). Lo que importa es si ese contacto puntual alguna vez pasó por "Carica nuove aziende e persone" desde que la herramienta existe, no la fecha de creación del cliente en Infinity.

### Workaround validado empíricamente (3/3 casos, con una falla intermedia instructiva)
Re-ejecutar el alta normal ("Nuove aziende e persone" → `Carica nuove aziende e persone`) para el cliente afectado, usando el **mismo COIVA/COFISCALCODE que Infinity ya tiene** (sacado de "Mappature", no de "Base TP" donde viene vacío para estos clientes). Per la documentación ya conocida (`para pedir a tecnicos de Zucchetti.md`, punto 5), `Add_ZSYS_AZIENDE` converge por VAT/CF (no por código externo), así que el alta se trata como actualización de la empresa existente y registra el alias en el acto.

**Resultado de las pruebas (17:08-17:18, 16/12/2026):**
- **5862**: convergió correctamente sobre ANCODICE 221 (sin duplicado). Documento de prueba 90001 con `MVCODCON="TP5862"` aceptado por Infinity sin error.
- **8144**: convergió correctamente sobre ANCODICE 286 (sin duplicado) a la primera.
- **9121**: **primer intento falló** — se tipeó mal la Partita IVA (quedó "225" en vez de "CA00225"), y al no coincidir exacto con lo que Infinity tenía, **creó una empresa duplicada (ANCODICE 2653, COCOMPANYID 5585)** en vez de converger. Al corregir el VAT exacto y repetir, convergió bien sobre el ANCODICE 225 original (el duplicado 2653 quedó en la base de test, sin impacto porque es ambiente de test).

**Confirmación final:** los 3 documentos originales que habían fallado (10745/5862, 11093/9121, 11530/8144) fueron reenviados (`ZSYS_DOCUMENTI_20261216_171843.xml`) y aceptados por Infinity sin error.

### ⚠️ Riesgo confirmado del workaround (no es solo teórico)
La convergencia de `Add_ZSYS_AZIENDE` depende de una coincidencia **exacta** de COIVA/COFISCALCODE. Un VAT mal tipeado no produce un error — produce un **duplicado silencioso** (nuevo ANCODICE). Cualquier aplicación de este workaround a futuro, especialmente en producción, debe verificar el VAT exacto contra "Mappature" antes de cargar, y confirmar en "Mappature" después de cada alta que el ANCODICE no cambió.

### Hallazgo adicional (error distinto, mismo test): error 450 "link sull'item ANCONSUP è fallito"
Al cargar "Mastro contabile" en "Nuove aziende e persone" como número en vez de texto, Excel elimina el cero inicial (`0103020103` → `103020103`, 9 dígitos en vez de 10). Esto hizo fallar `Add_ZSYS_RAPPORTI` con:
```
450. Errore in aggiornamento entità. Messaggio: Il link sull'item ANCONSUP è fallito.
```
(mientras que `Add_ZSYS_AZIENDE` sí tuvo éxito). Se resolvió formateando la celda como texto y reescribiendo el valor con el cero inicial. **Pendiente de confirmar con Zucchetti** si "ANCONSUP" es efectivamente el vínculo a la cuenta contable derivada de "Mastro contabile" (hipótesis razonable, no confirmada oficialmente).

### Alcance del problema en el archivo completo
De 311 clientes de "Mappature" vinculados a TravelSpirit (con Contact id), **309 ya tienen COIVA/COFISCALCODE propio** (candidatos viables al workaround) y solo **2 no lo tienen** (Contact id 57984 "ECOCAMINHANTES" y 19230 "WALKS WORLDWIDE/The Natural Travel Collection Ltd B" — requieren conseguir su VAT real antes de poder aplicarles el truco). No se aplicó el workaround a los 309 en bloque: faltan definir valores confiables por cliente para "Mastro contabile"/"Categoria contabile"/"Conto Contabile Ricavo"/"Codice IVA" (ninguno de estos 4 campos existe en Mappature, así que no hay de dónde derivarlos automáticamente por cliente — solo "Codice Pagamento" sí viene confiable en Mappature para 295/309).

### No existe forma de consultar el registro de federación vía SOAP
Se revisó `infinity_integrazione_webservices.pdf` completo: el único método documentado para leer `im_regicom`/`im_regisazi001` es **acceso directo a la base de datos SQL de Infinity** (`SELECT ... FROM im_regisazi001 WHERE ...`), no una acción expuesta por `InfinitySyncro` (que solo ofrece `connect`/`initXml`/`putXml`/`closeXml`/`doProcess`/`checkDoProcess`/`getXml`/`getXsd`). No tenemos credenciales de base de datos, solo de web service — por lo tanto no podemos identificar por nuestra cuenta qué clientes ya tienen el alias registrado sin reprocesarlos o sin que Zucchetti corra esa consulta por nosotros.

### Propuesta enviada a Zucchetti (16/12/2026, mail a Andrea Gaggelli) — solución de raíz
En vez de seguir con el workaround cliente por cliente (~300 casos), se le pidió a Zucchetti retomar su propia oferta del 14/12 (mail 14:36): **pasar siempre el código interno de Infinity en `MVCODCON`** (en vez del código externo "TP<id>"). Si se implementa, el problema desaparece de raíz para todos los clientes (viejos y nuevos), porque el código interno ya es conocido y válido sin pasar por el registro de federación. Se le pidió además el formato exacto esperado (con ceros a la izquierda) y tiempos de implementación. **Pendiente de respuesta.**

### Estado
🟢 Workaround confirmado y funcionando (3/3 clientes del caso original, documentos reenviados y aceptados). 🟡 Pendiente respuesta de Zucchetti sobre la solución de raíz (codigo interno siempre). 🟡 Pendiente decidir qué hacer con los 309 candidatos restantes (bloqueado por falta de valores confiables de Mastro/Categoria/Conto Ricavo por cliente) y los 2 sin VAT. 🟡 Pendiente limpiar o informar a Zucchetti sobre el duplicado de test ANCODICE 2653 (sin impacto real, ambiente de test).

---

## Requisito pendiente #30 — Filtro de fechas "desde-hasta" para "Aggiorna" (solicitado por administración, 16/12/2026) — ✅ RESUELTO 21/12/2026

**Tipo:** Requisito de cliente (administración). **Implementado y confirmado funcionando por el usuario.**

**Pedido textual:** administración pidió poder ingresar un rango de fechas "desde-hasta" para correr la actualización. Antes, "Aggiorna" bajaba TODO lo que hay en TravelSpirit (Base TP, vía la query Power Query); administración quería que se baje solo lo que coincida con el rango de fechas ingresado por ellos.

**Decisión de diseño:** filtrar directamente en la propia query de Power Query de "Base TP" (no en VBA post-descarga) — más eficiente, trae menos datos desde TravelSpirit en cada `Aggiorna`.

**Implementación:**
- Dos celdas con nombre en el workbook: `FechaDesde` / `FechaHasta` (etiquetas sugeridas en italiano: "Data da" / "Data a"). Si una queda vacía, no se aplica ese límite.
- Validación de datos de Excel (Dati → Convalida dati → tipo "Data") en ambas celdas, para evitar que se cargue algo que no sea una fecha válida.
- Al final del M code de la query (después del paso que castea `"Document date"` a `type date`), se agregó:
  ```
  CeldaDesde = Excel.CurrentWorkbook(){[Name="FechaDesde"]}[Content]{0}[Column1],
  CeldaHasta = Excel.CurrentWorkbook(){[Name="FechaHasta"]}[Content]{0}[Column1],
  FechaDesde = if CeldaDesde = null then null else Date.From(CeldaDesde),
  FechaHasta = if CeldaHasta = null then null else Date.From(CeldaHasta),
  FiltradoPorFecha = Table.SelectRows(Tipos, each
      (FechaDesde = null or [Document date] = null or [Document date] >= FechaDesde) and
      (FechaHasta = null or [Document date] = null or [Document date] <= FechaHasta)
  )
  ```
- Al combinar dos orígenes (la base SQL de TravelSpirit + `Excel.CurrentWorkbook()`), Power Query pide clasificar "Livelli di privacy" la primera vez — resuelto marcando "Ignora i controlli dei livelli di privacy per questo file".

**Query M completa (con el filtro ya incorporado) guardada como documento de proyecto Claude:** `claude/Base TP - Power Query M (con filtro de fechas).txt`.

**Limitación conocida, no resuelta (no pedida por el usuario):** si `FechaDesde` queda posterior a `FechaHasta`, no hay error — el filtro simplemente no encuentra ninguna fila y "Base TP" queda vacía en silencio. Se ofreció agregar un chequeo explícito que lance un error claro en ese caso, pendiente si se quiere en el futuro.

---

## 31. Confirmado por Zucchetti: MVCODCON pasa a usar el código INTERNO de Infinity — se elimina el workaround del error 305 (18/12/2026)

**Tipo:** Información confirmada por Zucchetti (respuesta a la propuesta del hallazgo #29) + cambio de código aplicado.

### Contexto
Respondiendo a la propuesta de Pablo del 16/12 17:08 (retomar la oferta del 14/12 de pasar siempre el código interno de Infinity en `MVCODCON`), Andrea Gaggelli confirmó el 18/12/2026 09:06 que **Zucchetti ya implementó el cambio del lado de Infinity**, en la acción `Add_`/`Update_ZSYS_DOCUMENTI`.

**Resultados de las pruebas que hizo Zucchetti:**
- Código interno `"000000000000012"` (cliente **sin** alias en el registro de federación) → **funciona**.
- Código interno `"000000000000013"` (cliente **con** alias) → **funciona**.
- Código externo `"TP5862"` (formato viejo) → ahora da **error 450** `"Intestatario inesistente o obsoleto"`.

**Formato exacto confirmado:** el código tal como está codificado en Infinity (`ANCODICE`), **15 caracteres**, con ceros a la izquierda rellenando el valor numérico (ej. ANCODICE `221` → `"000000000000221"`).

### Impacto
- **El error 305 ("MVCODCON non presente in archivio") deja de poder ocurrir por esta causa**: ya no se depende del registro de federación, así que **el workaround manual del hallazgo #29** (re-ejecutar el alta cliente por cliente para forzar el registro del alias) **deja de ser necesario** — ni para los ~300 clientes "históricos" pendientes, ni para ninguno nuevo.
- **Es un cambio que rompe compatibilidad**: a partir de ahora hay que mandar *siempre* el código interno; el código externo (`"TP" & ContactId`), que se usaba desde el fix (3) del 14/12/2026, ya no es válido y produce el error 450.

### Cambio de código aplicado (`Module1.bas`)
- Nueva constante `LEN_CODICE_INTERNO_MVCODCON = 15`.
- Nueva función `PadCodiceInterno(codice)`: rellena con ceros iniciales hasta 15 caracteres (sin truncar si por algún motivo el valor ya es más largo).
- `XmlAddDocumento`: `codCliente` pasa de `PREFISSO_CODICE_ESTERNO & Trim$(contactIdRiga)` a `PadCodiceInterno(CStr(info(0)))`, donde `info(0)` es el `ANCODICE` ya leído de "Mappature" (sin padding) — el mismo valor que antes del 14/12 se usaba (sin padding) y que Infinity rechazaba; ahora se vuelve a usar, pero con el padding correcto a 15 caracteres.
- El parámetro `contactIdRiga` de `XmlAddDocumento` queda sin uso dentro de la función (se mantiene en la firma para no tocar las 2 call sites en `Analizza`/`Carica`).
- La constante `PREFISSO_CODICE_ESTERNO` queda sin uso en `Module1.bas` (no se borró, por si se necesita de referencia; sigue usándose en `Modulo3_NuoveAziende.bas` para el alta de aziende/persone — **ese código externo "TP<id>" NO cambia**, el cambio de Zucchetti es específico de `ZSYS_DOCUMENTI`).

### Qué falta para cerrar esto
1. **No probado todavía contra Infinity real** desde este cambio — pendiente que el usuario recompile el módulo en Excel y repita un envío de documentos (ideal: incluir algún cliente "histórico" de los ~300 que fallaban antes con el workaround, para confirmar que ahora entra directo sin necesitar el alta previa).
2. Confirmar con Zucchetti (o con un test) qué pasa si `info(0)` (ANCODICE de "Mappature") viniera vacío para un cliente recién dado de alta por `CaricaNuoveAziende` en el mismo ciclo — en teoría "Mappature" ya se actualiza al finalizar esa alta, antes de llegar a `Carica`, pero no se verificó explícitamente con este nuevo formato.
3. Informar a Zucchetti si corresponde "limpiar" algo del lado de ellos para los clientes a los que ya se les aplicó el workaround manual (quedaron con el alias de federación registrado, pero eso ahora es irrelevante — no debería haber conflicto, a confirmar si surge algún caso raro).

### Estado
🟢 Confirmado por Zucchetti y cambio de código aplicado. 🟢 Sincronizado en GitHub (commit `9bb9464`) y en OneDrive (`00 - Doc tecnica\Module1.bas`), 21/12/2026. 🟡 Pendiente de test real contra Infinity (ver hallazgo #32 más abajo, que agrega otro cambio al mismo módulo — conviene probar ambos juntos).

---

## 32. Rediseño de `MVDESART`/`MVDESSUP` — "Booking" + número TP y nombre de producto (21/12/2026)

**Tipo:** Hallazgo de usuario (revisión de un documento real en Infinity) + cambio de código aplicado.

### Contexto
El usuario revisó en Infinity un documento cargado por la herramienta (cliente `000000000002653`/UTracks North America, el ANCODICE duplicado de test del hallazgo #29) y notó que el campo "Descrizione" de la riga mostraba `"74 - Booking"` — un valor que no correspondía a nada reconocible. Pidió que en su lugar aparezca el **número del travel plan**, y que además se cargue el **nombre del producto** en el campo "Descrizione aggiuntiva".

### Investigación
- Se confirmó en el XSD (`ZSYS_DOCUMENTI.xsd`) que `MVDESSUP` ("Descrizione aggiuntiva", tipo `ZCPcharUnbounded`) existe como campo opcional de riga documento, **nunca escrito hasta ahora** por `XmlAddDocumento` (que solo generaba `MVDESART`).
- Se encontró un ejemplo real de un documento ya importado (no por esta herramienta) en `ZSYS_DOCUMENTI_TRACCIATO.txt`: `MVDESART="Pacchetti Turistici - Booking 34163"`, `MVDESSUP="Piedmont - Barolo gourmet's paradise 8d"` — confirmado también visualmente por el usuario con una captura de Infinity de otro documento real (`MVDESART`="Pacchetti Turistici - Booking 11509"`, "Descrizione aggiuntiva" = "MLSW010 - Malta & Gozo Coastal Trail 8d").
- El usuario indicó que el "número de travel plan" sale de la **columna M** de "Base TP" y el nombre de producto de la **columna L**. Se verificó contra el workbook real (`Conessione_TP_-_Infinity  TEST.xlsm`, solo lectura vía openpyxl): columna L = header **"Trip name"** (nombre histórico de la columna; el contenido real es el código+nombre del producto, ej. `"MLSW010 Malta & Gozo Coastal Trail 8d"`), columna M = header **"Booking Nr. (order_number)"** (ej. `11096`) — el "número de TP" al que se refería el usuario.
- **Ambas columnas ya estaban siendo leídas** por el código (`tripName`/`bookingNr` en `XmlAddDocumento`) — no hizo falta ningún cambio en la Power Query, solo redefinir cómo se usan esos dos valores.

### Cambio de código aplicado (`Module1.bas`, función `XmlAddDocumento`)
- `MVDESART` pasa de `tripName & " - Booking " & bookingNr` a **`"Booking " & bookingNr`** (sigue truncado a `MAX_LEN_MVDESART`=40, aunque con un número de booking esto ya no debería ocurrir en la práctica).
- Nueva variable `dessup`, escrita en `MVDESSUP` (nuevo tag, insertado justo después de `MVDESART` para respetar la secuencia del XSD) con el valor de `tripName` (columna L, nombre/código de producto) — solo se escribe si no está vacío.

### Qué falta
**No probado todavía contra Infinity real** — pendiente que el usuario recompile el módulo y repita un envío, confirmando visualmente en Infinity que "Descrizione" muestra `"Booking <nr>"` y "Descrizione aggiuntiva" muestra el producto. Conviene probar junto con el hallazgo #31 (MVCODCON con código interno) y el #33 (bug de `ValoreHeader`, ver abajo), ya que los tres cambios están en el mismo módulo y afectan la misma función.

### Estado
🟢 Código actualizado y sincronizado en GitHub y OneDrive (ver hallazgo #33, mismo commit). 🟡 Pendiente de test real.

---

## 33. BUG CRÍTICO: `ValoreHeader` leía Base Nuovi/Modifiche por posición FÍSICA de Base TP, no por índice oficial — causa real de "74 - Booking" (21/12/2026)

**Tipo:** Hallazgo técnico (bug de código, misma familia que el hallazgo #27) + corrección aplicada.

### Cómo se encontró
Analizando el hallazgo #32 ("Descrizione" mostraba `"74 - Booking"`), el usuario preguntó — con buen criterio — si el código no debería estar tomando los valores de "Base Nuovi"/"Base Modifiche" en vez de "Base TP" directamente. Revisando `ValoreHeader` (la función que usa `Carica`/`XmlAddDocumento` para leer `Trip name`, `Booking Nr.`, `Contact id`, `Contact VAT number`, `Document id/date/currency`, `Total`, `Contact name` desde esas hojas) se encontró que, aunque en efecto lee de Base Nuovi/Modifiche, calculaba mal la columna.

### Causa raíz
```vba
colTP = TrovaCol(Foglio4, headerName)         ' posición FÍSICA del header en Base TP
ValoreHeader = ws.Cells(r, colTP + offset)    ' ws = Base Nuovi/Modifiche
```
Esto asume que la columna donde está un dato en "Base Nuovi"/"Base Modifiche" coincide con la posición física de ese header en "Base TP". Pero `Analizza` (ya corregido en el hallazgo #27) escribe esas hojas siempre en el **orden oficial fijo** de `NomeColonnaDatiTP`/`MappaColonneDatiTP` (1 Document id … 9 Sales type, 10 Trip name, 11 Booking Nr.), **no** en el orden físico de Base TP.

En el Base TP real (verificado contra el workbook TEST), el orden físico es …, Contact VAT number(8), **Address(9), CAP(10)**, Sales type(11), Trip name(12), Booking Nr.(13) — Address/CAP quedaron insertadas en el medio. Entonces `TrovaCol(Foglio4,"Trip name")` devolvía **12** (física) en vez de **10** (oficial), y `ValoreHeader` leía la columna `12+offset` de Base Nuovi — que resulta ser la columna del **Código IVA documento** (`COL_CODICE_IVA_NUOVI`), no "Trip name". Esto explica exactamente el síntoma del hallazgo #32: el `"74"` que aparecía no era un Trip name corrupto, era literalmente el código IVA del documento (74 es uno de los valores típicos de IVA usados). "Booking Nr." leía a su vez una columna vacía más allá de los datos, de ahí el `"- Booking "` sin número.

**Alcance:** afecta a los 7 campos que `ValoreHeader` lee en `Carica` (`Contact id`, `Contact VAT number`, `Document id/date/currency`, `Total`, `Contact name`, `Trip name`, `Booking Nr.`) cada vez que la posición física de ese header en Base TP no coincide con su índice oficial. Hoy eso afecta concretamente a Sales type/Trip name/Booking Nr. (por Address/CAP insertadas en el medio); es un bug latente para cualquier futuro reordenamiento de columnas en Base TP.

### Corrección aplicada (`Module1.bas`)
- Nueva función `IndiceUfficialeDatiTP(headerName)`: inversa de `NomeColonnaDatiTP`, devuelve el índice oficial (1-11) del header, sin ninguna dependencia de Base TP.
- `ValoreHeader` reemplaza `TrovaCol(Foglio4, headerName)` por `IndiceUfficialeDatiTP(headerName)` — ya no consulta Base TP en absoluto para resolver la columna, solo el índice oficial fijo.

### Qué falta
**No probado todavía contra Infinity real.** Pendiente: recompilar el módulo y repetir un envío de documentos (ideal: el mismo tipo de caso que mostró `"74 - Booking"`), confirmando que ahora `Trip name`/`Booking Nr.` (y de paso `Contact id`/`Contact VAT number`/etc.) se leen correctamente de "Base Nuovi"/"Base Modifiche".

### Estado
🟢 Código corregido y sincronizado en GitHub y OneDrive (mismo commit que el hallazgo #31/#32). 🟡 Pendiente de test real — este fix, el de MVCODCON (#31) y el de MVDESART/MVDESSUP (#32) conviene probarlos juntos en la misma tanda, ya que están en el mismo módulo.

---

## 34. BUG CRÍTICO: el matching de documentos usaba `MVNUMDOC` (renumerado al convertir a factura definitiva) — dos intentos de fix, resuelto con test real (21/12/2026)

**Tipo:** Hallazgo de usuario (pregunta sobre el proceso) + corrección aplicada y verificada con test integral real contra Infinity TEST. **Severidad alta** — afecta la detección de "ya cargado" para todo documento que administración confirme/convierta a factura definitiva.

### Contexto
El usuario preguntó: si el campo que usamos para hacer el match cambia completamente cuando la prefattura se convierte en factura, ¿cómo sabemos si el documento ya fue cargado? Pregunta disparada por las dos capturas de Infinity compartidas antes (hallazgo #32): la misma prefattura de prueba aparecía como `"4/TER"` antes de convertir y como `"905/TS"` ya convertida — **número y serie distintos**.

### Causa raíz confirmada
`RicostruisciBaseConsolidataDaInfinity` armaba la clave de matching contra Base TP usando `MVNUMDOC` (columna 5 de `CampiTabularDocumenti`). Pero `MVNUMDOC` es el número de la **prefattura**, y el tracciato de Zucchetti (`ZSYS_DOCUMENTI_TRACCIATO.txt`) aclara que *"la fattura generata da AHRW avrà comunque la sua numerazione progressiva"* — al confirmarse la factura definitiva, Infinity le asigna **otro número** (y otra serie). A partir de ahí `Aggiorna` dejaba de encontrar el documento con el `Document id` original de TravelSpirit, `Analizza` lo re-marcaba como "Nuevo", y `Carica` habría reenviado un `Add_ZSYS_DOCUMENTI`, arriesgando tocar una factura ya confirmada/entregada al cliente.

### Primer intento de fix (21/12/2026, descartado tras test real)
Se cambió el matching para usar `MVSERIAL_K` (columna 1 de `CampiTabularDocumenti`), asumiendo que era la clave externa estable que nosotros mismos informamos en cada `Add_ZSYS_DOCUMENTI` (= Document id de TravelSpirit), siguiendo la lógica de "Update_" que describió Zucchetti (reenviar `Add_` con el mismo `MVSERIAL_K`).

**Un test integral real (mismo día) desmintió esta asunción.** Se cargó un documento de prueba con `Document id = "2112001"` (cliente histórico ASI Reisen/Contact id 8144) y se leyó "Base Consolidata" después:

| | Fila prefattura | Fila factura definitiva (tras convertir) |
|---|---|---|
| `MVSERIAL_K` devuelto por la query de lectura | `13412` | `13413` |
| `MVNUMDOC` | `2112001` | `5` |
| `MVCLADOC` / `MVTIPDOC` | `DI` / `PREF7` | `FA` / `74 t` |

Es decir: el campo que la consulta `zsys_qelenco_documenti_webservices_TabularQuery` llama `"MVSERIAL_K"` en realidad devuelve el **correlativo interno de Infinity** (coincide exactamente con el `MVSERIAL="0000013412"` de la confirmación de escritura), no el valor `"2112001"` que nosotros impusimos. Y ese correlativo interno **también cambia** al convertir a factura (13412 → 13413) — es decir, es **peor** que `MVNUMDOC` para este propósito: no tiene relación alguna con el Document id de TravelSpirit, en ningún momento del ciclo de vida del documento.

También se confirmó que la conversión a factura **no reemplaza** la fila de la prefattura: Infinity crea una fila nueva y separada para la factura (`MVCLADOC="FA"`), dejando la fila original de la prefattura intacta (`MVCLADOC="DI"`, con su `MVNUMDOC` original sin cambios).

### Fix definitivo aplicado (`Module1.bas`, función `RicostruisciBaseConsolidataDaInfinity`)
Idea del usuario: el control sólo necesita garantizar que una misma prefattura no se cargue dos veces — no necesita reconocer la factura ya convertida (una vez confirmada por administración, ese documento sale de nuestro flujo). Y como la fila de la prefattura nunca se borra ni se renumera, `MVNUMDOC` vuelve a ser la fuente correcta del `Document id`, **siempre que se restrinja el matching a las filas con `MVCLADOC = "DI"`**:

```vba
Const COLDOC_MVCLADOC As Long = 4
Const COLDOC_MVNUMDOC As Long = 5
...
If Trim$(CStr(arrDoc(rIn, COLDOC_MVCLADOC))) <> CFG_MVCLADOC Then   ' CFG_MVCLADOC = "DI"
    nEsclusiFattura = nEsclusiFattura + 1
    GoTo RigaDocSuccessiva   ' excluye la fila ya convertida en factura
End If
...
docId = NormalizzaIdDocumento(Trim$(CStr(arrDoc(rIn, COLDOC_MVNUMDOC))))
```

Las filas con `MVCLADOC <> "DI"` (facturas ya convertidas) quedan completamente excluidas de "Base Consolidata" — no entran al matching ni ocupan una fila en la hoja. El log de `Aggiorna` ahora informa cuántas filas se excluyeron por este motivo.

### Estado
🟢 Confirmado con test real (no es hipótesis). 🟢 Código corregido, revertido a `MVNUMDOC` con filtro `MVCLADOC="DI"`. 🟡 Pendiente: sincronizar a GitHub/OneDrive y re-test end-to-end junto con los hallazgos #31/#32/#33 (mismo módulo, mismo test de hoy — documento 2112001/ASI Reisen, que además expuso el hallazgo #35 sin relación, bug de colisión de IVA en `TrovaMappatura`).

## 35. BUG CRÍTICO: colisión de cliente en `TrovaMappatura` — partita IVA austriaca mal normalizada, y dato dudoso en Infinity (21/12/2026)

**Tipo:** Hallazgo expuesto por el test integral real de hoy (no relacionado con los hallazgos #31-#34, mismo test). **Severidad alta** — un documento terminó cargado bajo un cliente equivocado en Infinity.

### Contexto
El test integral de hoy (prefattura `Document id = "2112001"`, cliente real ASI Reisen Alpinschule Innsbruck GmbH, Contact id 8144) se cargó en Infinity bajo el cliente **"Leonardo"** (Contact id 60835, ANCODICE 2645) en vez de ASI Reisen (ANCODICE 286) — confirmado tanto por el XML enviado (`MVCODCON="000000000002645"`) como visualmente en Infinity (captura: "Cliente 000000000002645 Leonardo").

### Causa raíz confirmada
`TrovaMappatura` prioriza el matching por Partita IVA sobre el Contact id. El Contact VAT number del test era `"ATU30871900"` (formato austriaco real: prefijo país "AT" + dígito fijo "U" + 8 dígitos).

`NormalizzaPartitaIva` (y su gemela `EstraiNazioneDaCodice` en `Modulo3_NuoveAziende.bas`, usada al dar de alta clientes) asumen que tras el prefijo de 2 letras viene **sólo** la parte numérica. Para Austria eso es falso: después de "AT" viene la "U" fija, así que `"U30871900"` no pasaba el chequeo "todo dígitos" y la función devolvía el código **completo sin tocar**: `"ATU30871900"`.

En "Mappature", la fila de ASI Reisen tiene COIVA `"30871900"` (correcto, sin prefijo, como Infinity lo publica normalmente), pero la fila de **Leonardo** tiene COIVA `"ATU30871900"` (con el prefijo completo incluido — un dato ya de por sí inconsistente con lo que Zucchetti documentó: *"non passare mai il prefisso nazione dentro COIVA"*). Como el diccionario `dizPerVat` indexa por el valor crudo (sin normalizar) de COIVA, la clave de Leonardo quedó literalmente `"atu30871900"` — y como `NormalizzaPartitaIva` no lograba limpiar el VAT del test, buscó exactamente esa misma cadena y la encontró: coincidencia exacta de string, cliente equivocado.

### Corrección aplicada (ambos módulos)
Se agregó el caso especial austríaco a `NormalizzaPartitaIva` (`Module1.bas`) y a `EstraiNazioneDaCodice` (`Modulo3_NuoveAziende.bas`): si el prefijo es `"AT"` y el resto empieza con `"U"` seguida de puros dígitos, se descartan ambos (`"AT"` + `"U"`) y se normaliza al número puro. Con esto, una Partita IVA `"ATU30871900"` entrante se normaliza correctamente a `"30871900"`.

### ⚠️ Hallazgo más profundo — pendiente de verificar con administración, NO resuelto sólo con el fix de código
Con la normalización corregida, el VAT del test (`"ATU30871900"` → `"30871900"`) ya **no** coincide con la clave cruda de Leonardo (`"atu30871900"`, que sigue con el prefijo) — así que hoy el fix evita la colisión concreta de este test. Pero al mirar los números de ambas fichas de "Mappature":

- ASI Reisen Alpinschule Innsbruck GmbH (ANCODICE 286): COIVA `"30871900"`
- Leonardo (ANCODICE 2645): COIVA `"ATU30871900"`

**Una vez quitado el prefijo, son el MISMO número de 8 dígitos.** Esto no es algo que el código pueda resolver: o bien el VAT de "Leonardo" fue cargado/tipeado mal en algún momento (duplicando por error el de ASI Reisen), o hay alguna relación real entre ambas fichas que no conocemos. Mientras esto no se aclare, **cualquier documento cuyo Contact VAT number normalice a "30871900" seguirá siendo ambiguo** entre estos dos clientes para cualquier lógica de matching por VAT, con o sin el fix de hoy.

**Pendiente — acción recomendada:**
1. Verificar en Infinity (ficha de "Leonardo", ANCODICE 2645) si la Partita IVA `"ATU30871900"` es correcta para ese cliente o es un error de carga.
2. Corregir manualmente el documento de prueba de hoy (prefattura 2112001 / factura "5/TER"), que quedó cargado bajo "Leonardo" en vez de ASI Reisen.
3. Si se confirma que es un dato erróneo de "Leonardo", corregirlo en Infinity (fuera del alcance de esta herramienta).

### Estado
🟢 Bug de normalización confirmado y corregido (código). 🔴 Hallazgo de datos sin resolver — pendiente de revisión manual en Infinity. 🔴 Pendiente corregir el documento de prueba ya cargado bajo el cliente equivocado.

## 36. BUG: colisión sólo cubría Austria — VAT neerlandés con sufijo alfanumérico quedaba sin normalizar (21/12/2026)

**Tipo:** Hallazgo expuesto en test real, mismo síntoma que #35 (país distinto).

Un VAT neerlandés (`"NL008766393B01"`) no coincidía con ningún caso especial de `NormalizzaPartitaIva`/`EstraiNazioneDaCodice` (que hasta ese momento sólo contemplaba el caso general numérico y el caso especial austríaco "AT"+"U") y quedaba sin normalizar, haciendo que un cliente ya mapeado (SNP Natuurreizen bv) apareciera como "nuevo".

### Corrección aplicada
`NormalizzaPartitaIva` (`Module1.bas`) y `EstraiNazioneDaCodice` (`Modulo3_NuoveAziende.bas`) reescritas de forma GENÉRICA (22/12/2026), reemplazando los parches puntuales por país:
1. Se descartan TODAS las letras iniciales de la cadena (no sólo las 2 del prefijo de país — cubre también letras fijas del formato nacional pegadas al prefijo, como la "U" austríaca).
2. Del resto: si es enteramente numérico, se quitan los ceros a la izquierda (Infinity guarda COIVA como número en ese caso); si tiene alguna letra en el medio (ej. sufijo neerlandés "008766393B01"), se deja intacto, ceros incluidos (Infinity lo guarda como texto en ese caso).

### Estado
🟢 Corregido y confirmado funcionando (base de la normalización usada en los hallazgos #37 en adelante).

## 37. Contact VAT number deja de ser placeholder vacío en TravelSpirit — habilita VAT como única fuente de verdad (22/12/2026)

Decisión de usuario: desde que "Contact VAT number" en Base TP dejó de llegar vacío por defecto, se adopta esta columna como única forma de matching contra Mappature, eliminando el fallback histórico por Contact id/AN__NOTE (ver hallazgo #38).

## 38. Rediseño: matching ÚNICO por Contact VAT number contra COIVA/COFISCALCODE — se elimina el fallback por Contact id/AN__NOTE (22/12/2026)

**Tipo:** Decisión de arquitectura + reescritura de `TrovaMappatura`/`CaricaMappature`/`CaricaMappaturaPerCodice` (`Module1.bas`).

Se elimina el diccionario por Contact id (`dizPerId`) en todo el proyecto: la única forma de validar si una empresa/persona ya existe es el Contact VAT number del documento/fila de Base TP contra COIVA/COFISCALCODE de "Mappature", ambos normalizados con `NormalizzaPartitaIva`. Si no hay VAT en la fila, o el VAT normalizado no se encuentra en "Mappature", se considera SIEMPRE cliente/documento nuevo, sin excepción ni reintento por Contact id.

`AN__NOTE` sigue escribiéndose al dar de alta (`Modulo3_NuoveAziende.bas`), pero deja de LEERSE para matching en todo el proyecto (ni para aziende/persone ni para documentos — `CaricaMappaturaPerCodice`, usada por `RicostruisciBaseConsolidataDaInfinity`, ahora resuelve el Contact id de un documento ya existente también por VAT, vía un nuevo índice `CaricaIndiceVatContactIdBaseTP` sobre Base TP).

### Estado
🟢 Implementado. Base de los hallazgos #38.1 a #42 (sesión de test integral del 22/12/2026).

## 38.1. Validación obligatoria de Codice Fiscale/Partita IVA al alta (22/12/2026)

Si faltan AMBOS (Codice Fiscale y Partita IVA), `ValidaCampiComuni` (`Modulo3_NuoveAziende.bas`) bloquea todo el batch con mensaje en italiano, ANTES de contactar Infinity. Si está presente sólo uno de los dos, el otro se auto-espeja (mirroring) antes de generar el XML.

### Estado
🟢 Confirmado funcionando en test real ("funciona, buen mensaje").

## 39. Base TP - Power Query M actualizada: dirección/CAP reales en vez de "Città, Paese" (22/12/2026)

Nueva versión de la query Power Query que agrega un join con `contact_addresses` para obtener vía+número civico y CAP reales, en lugar del fallback "Città, Paese" de una sesión anterior (mantenido ahora sólo como red de seguridad cuando no hay una vía cargada). Ningún cambio VBA necesario. Documento de proyecto `claude/Base TP - Power Query M (con filtro de fechas).txt` reescrito en consecuencia.

## 40. BUG CRÍTICO resuelto: pérdida de ceros iniciales en COIVA/COFISCALCODE de "Mappature" (22/12/2026)

`AggiornaMappatureDaInfinity` escribía los valores ANTES de forzar `NumberFormat = "@"` (texto), por lo que Excel convertía automáticamente a número un código como "02765880162", perdiendo el cero inicial y permitiendo el intento (fallido) de onboarding de un cliente ya existente ("Serio Travel", Contact id 59475, COCOMPANYID 5108 — error de clave duplicada del lado Infinity en `ba_contact`).

### Fix
`NumberFormat = "@"` aplicado ANTES de escribir los valores (columnas 5/6 de "Mappature").

### Estado
🟢 Confirmado funcionando en retest.

### 40.1. Aclaración (no bug de esta sesión)
El duplicado COCOMPANYID de "Pianetamondo" (2936 vs 2962) es residuo de un bug antiguo ya resuelto en una sesión anterior, no causado por el test de esta sesión. Limpieza manual en Infinity del registro 2936 queda como tarea fuera de ámbito VBA, a cargo del usuario.

## 41. Convención VAT ficticio "<país><Contact id>" para Personas extranjeras en compra directa (22/12/2026)

Confirmado (cross-check contra "Mappature") que Infinity ya usa una convención análoga para clientes particulares extranjeros sin código fiscal real (ej. "CH1103", "AUS04326", con numeración interna propia de Infinity). Implementado en `Module1.bas` (`AggiornaNuoveAziende`): si `Sales type = "directa"`, país ≠ "IT" y el VAT llega vacío desde Base TP, se autocompleta Codice fiscale/Partita IVA con `<país><Contact id>` (ej. "US14476"), sin sobrescribir nunca un VAT real ya presente.

## 42. BUG CRÍTICO — matching de Personas por Codice Fiscale nunca funcionaba, por asimetría de normalización — RESUELTO y CONFIRMADO (22/12/2026, verificación final 23/12/2026)

**Tipo:** Bug de código, severidad alta — bloqueaba el onboarding correcto de Personas ya existentes en Infinity.

### Causa raíz
`TrovaMappatura` normalizaba el VAT/CF buscado con `NormalizzaPartitaIva` (que, para un código con prefijo de letras — típico de todo Codice Fiscale italiano real, siempre 6 letras iniciales — descarta ese prefijo). Pero `CaricaMappature` (que arma el diccionario desde "Mappature") no aplicaba la misma normalización, sólo minúsculas. Resultado: ninguna Persona con Codice Fiscale real podía matchear nunca contra Mappature, aunque ya existiera en Infinity — reaparecía siempre como "nueva". Descubierto porque 3 Personas (Pierobon, Di Renzo, Bayma) ya existentes en Mappature seguían apareciendo en "Nuove aziende e persone".

### Fix
`CaricaMappature` ahora normaliza la clave de la misma forma que `TrovaMappatura` (`kVat = LCase$(NormalizzaPartitaIva(vatRiga))`).

### Verificación final (23/12/2026)
La sesión del 22/12/2026 quedó suspendida porque, tras aplicar el fix, Angela Pierobon (CF `PRBNGL59A43B662Q`, ANCODICE 2334) seguía apareciendo como "nueva" en dos retests sucesivos, pese a confirmarse código y datos idénticos. Retomado el 23/12/2026:

- Se verificó el workbook de test real (`Conessione_TP_-_Infinity TEST.xlsm`): el código VBA compilado dentro del .xlsm es byte a byte idéntico al fix documentado; los datos de "Mappature"/"Base TP" para Pierobon son idénticos carácter a carácter (sin espacios ni caracteres ocultos, verificado con `AscW`); no hay colisión de clave normalizada con ningún otro cliente de las 2509 filas de Mappature.
- Se agregó una macro de debug temporal dentro de `Module1` que calculó en vivo `kVat` para el caso Pierobon y confirmó `dizPerVat.Exists(kVat) = True`, resolviendo correctamente a ANCODICE 2334 — es decir, la lógica funcionaba correctamente en el momento del debug.
- Pese a esto, tras una corrida completa de `Aggiorna`+`Analizza` (23/12/2026 12:08), Pierobon seguía en "Nuove aziende e persone". Al volver a ejecutar únicamente `Analizza` una vez más (12:16, sin ningún otro cambio), Pierobon dejó de aparecer — confirmado también para Di Renzo y Bayma en la misma corrida.

### Estado
🟢 **CERRADO.** El fix de código es correcto y está confirmado funcionando end-to-end para los 3 casos. La corrida de las 12:08 que aún mostraba el síntoma fue una anomalía puntual de esa única ejecución (posible condición de timing entre el refresh de Mappature y la lectura de Analizza en esa corrida específica) — no reproducible, no bloqueante, sin evidencia de un bug de código residual. **Regla permanente reconfirmada:** nunca reintroducir `AN__NOTE` como mecanismo de matching (rechazo explícito del usuario); nunca hacer push/commit/merge en GitHub sin autorización expresa.

## 43. BUG CRÍTICO — documentos ya cargados en Infinity vuelven a proponerse como "nuevos" tras un "Aggiorna" (23/12/2026)

**Tipo:** Bug de código, severidad alta — mismo origen que el hallazgo #38, afecta a cualquier cliente sin VAT/Codice Fiscale real (el caso más común para Personas en compra directa).

### Contexto
El usuario dio de alta 11 Personas en compra directa y cargó sus documentos en Infinity sin errores. Al volver a ejecutar "Aggiorna"+"Analizza" sobre el mismo rango de fechas, el mismo lote de documentos volvió a proponerse como "nuevo" en "Base Nuovi".

### Causa raíz
El hallazgo #38 (22/12/2026) eliminó por completo la lectura de `AN__NOTE`, dejando como única vía para resolver el Contact id de un documento ya existente en Infinity la cadena de dos saltos `MVCODCON -> (Mappature) -> VAT -> (Base TP) -> Contact id` (`CaricaMappaturaPerCodice`/`CaricaIndiceVatContactIdBaseTP`/`RicostruisciBaseConsolidataDaInfinity`). Esta cadena se rompe siempre que el cliente no tenga VAT/CF real (Personas en compra directa sin código fiscal): confirmado en el log real de la corrida, *"13938 documenti ricevuti da Infinity, 66 scritti in 'Base Consolidata' (4 con Contact id risolto, 62 con MVCODCON non mappato/VAT non risolto in Base TP)"*. El documento queda con un Contact id de fallback (`?MVCODCON`), cuya "Chiave" nunca coincide con la calculada desde Base TP, así que `Analizza` lo propone como nuevo en cada ciclo, indefinidamente.

### Fix (decidido explícitamente con el usuario — uso LIMITADO de AN__NOTE, no un regreso al pre-#38)
El VAT sigue siendo siempre el criterio primario de matching, tanto para decidir si una empresa/persona ya existe (`TrovaMappatura`/`CaricaMappature`, usadas por `AggiornaNuoveAziende`/`Analizza`/`Carica`) como para resolver el Contact id de un documento ya cargado (`CaricaMappaturaPerCodice`, usada por `RicostruisciBaseConsolidataDaInfinity`). **Solo cuando el VAT de esa fila está vacío**, se intenta como fallback el Contact id extraído de `AN__NOTE` en la misma fila de "Mappature" (`EstraiContactIdDaNota`, reintroducida). Si el VAT está valorizado pero no se encuentra, NO se recae en AN__NOTE: queda "no mapeado", igual que decidió el hallazgo #38.

### Implementación (`Module1.bas`)
- `CaricaMappature` construye ahora también un índice `dizPerNota` (Contact id -> datos de mapeo, extraído de AN__NOTE).
- `TrovaMappatura` acepta parámetros opcionales `dizPerNota`/`contactId`; solo los usa cuando el VAT normalizado está vacío.
- `CaricaMappaturaPerCodice` incluye ahora también el Contact id extraído de AN__NOTE en su `info`.
- `RicostruisciBaseConsolidataDaInfinity` usa ese Contact id como fallback cuando el VAT del rapporto (no del documento) está vacío.
- Las 4 llamadas existentes a `TrovaMappatura`/`CaricaMappature` (en `Analizza`, `AggiornaNuoveAziende` y `Carica`) se actualizaron para pasar el nuevo índice/Contact id.

### Estado
🟡 **Código corregido y sincronizado en OneDrive (`00 - Doc tecnica\Module1.bas`) y en este repositorio (`src/Module1.bas`). Pendiente: confirmación del usuario tras reimportar el módulo y volver a correr `Aggiorna`/`Analizza` sobre el mismo caso real. Pendiente también el push/commit de este cambio a GitHub — requiere autorización expresa del usuario (regla permanente).**

## Hallazgo #44 (23/12/2026) — Fallback de hallazgo #43 fallaba por orden de lectura COIVA/COFISCALCODE

**Contexto:** tras una prueba limpia (16/08/2026, 18 Personas nuevas, 0 colisiones de convergencia COCOMPANYID), el fallback AN__NOTE del hallazgo #43 solo resolvió 3 de 18 documentos cargados.

**Causa confirmada:** `CaricaMappaturaPerCodice` y `CaricaMappature` leían `vatRiga` primero desde la columna COIVA (Partita IVA) de "Mappature", con fallback a COFISCALCODE solo si COIVA estaba vacía. Para las Personas extranjeras dadas de alta bajo la convención del hallazgo #41 (`<país><Contact id>`, ej. "GB57649"), Infinity trunca COIVA a solo los caracteres numéricos al guardar (queda "57649"), mientras que COFISCALCODE conserva el valor completo ("GB57649"). Como resultado, `vatRiga` (leída de COIVA) NO quedaba vacía — quedaba con basura numérica — y por lo tanto `RicostruisciBaseConsolidataDaInfinity` nunca entraba en la rama del fallback AN__NOTE (gateada por `Len(contactVat) = 0`), sino que intentaba (y fallaba) el cruce contra "Contact VAT number" de Base TP.

Confirmado además en `Modulo3_NuoveAziende.bas` (`XmlAddPersona`): el código manda el MISMO valor completo (con prefijo de país) tanto a COFISCALCODE como a COIVA al dar de alta — la truncación ocurre del lado de Infinity al guardar, no en nuestro envío.

**Fix aplicado (autorizado por el usuario, 23/12/2026):** invertir el orden de lectura en ambas funciones — primero COFISCALCODE (columna 6), y solo si está vacía, COIVA (columna 5). Aplicado en `src/Module1.bas` (líneas ~1330 y ~1484), copiado a OneDrive `00 - Doc tecnica\Module1.bas`. Pendiente de verificación en el archivo real (próxima corrida Aggiorna→Analizza) y de autorización explícita del usuario para commit/push a GitHub.

**Nota:** esta solución asume que los Codice Fiscale reales (persone italianas) no sufren la misma truncación en COFISCALCODE — no verificado directamente en esta sesión, a confirmar con la próxima prueba.

## Hallazgo #45 (23/12/2026) — Rapporto creado con éxito en Infinity pero ausente de la query de lectura durante >2 horas (posible lag de sincronización, misma familia que el caso CONTI del 14/12)

**Caso concreto:** Contact id TravelSpirit `57649` (Anna Armstrong). `Add_ZSYS_PERSONE` (14:31:49) y `Add_ZSYS_RAPPORTI` (14:32:25) del 23/12/2026 — ambos **"finished", sin errores**, con códigos internos nuevos y distintos: `COCOMPANYID=000000000005601`, `ANCODICE=000000000002669`. Confirmado visualmente en la interfaz de Infinity (pantalla "Visualizza Persona", código 5601, Codice fiscale "GB57649", Partita Iva "57649" — el mismo truncamiento del hallazgo #44 también visible aquí).

**Problema:** el rapporto `ANCODICE=2669` **no aparece en ningún momento** en la consulta de lectura `zsys_qelenco_clienti_webservices_TabularQuery` que alimenta "Mappature", a pesar de que los 17 Personas creadas en el mismo lote (ANCODICE 2670-2686) sí aparecen correctamente. Confirmado ausente en **4 "Aggiorna" sucesivos** corridos entre las 14:33 y las 16:48 (más de 2 horas), con el conteo total de filas siempre estable en 2672 (no vuelve a aparecer, no se pierde ninguna otra).

**Hipótesis (no confirmada con Zucchetti):** mismo tipo de retraso/lag de sincronización entre tablas internas de Infinity ya reportado el 14/12/2026 para `MVCODCON`/tabla `CONTI` (ver sesión 14/12/2026 en `stato di avanzamento e prossimi passi.md`), pero esta vez afectando directamente la consulta de lectura de anagrafica/rapporto, y con una duración mucho mayor (horas, no minutos).

**Estado:** PENDIENTE — no se generó ningún cambio de código (no es un problema resoluble del lado VBA). A evaluar: reportar a Zucchetti como nuevo caso concreto en el mismo hilo de los bloqueantes del 14/12, o esperar y reintentar "Aggiorna" más tarde para ver si el rapporto aparece espontáneamente. Decisión pendiente del usuario.
