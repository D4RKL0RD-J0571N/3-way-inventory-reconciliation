using Acr.Core.Models;
using Acr.Core.SapKnowledge;

namespace Acr.Infrastructure.SapKnowledge;

/// <summary>
/// Offline catalog containing validated SAP S/4HANA + Embedded EWM encyclopedia entries
/// and diagnostic guides aligned with the C001 Operations Manual (v1.6).
/// </summary>
public static class DefaultSapCatalog
{
    private static readonly Lazy<IReadOnlyList<TransactionEntry>> LazyTransactions = new(BuildTransactions);
    private static readonly Lazy<IReadOnlyList<DiagnosticGuide>> LazyGuides = new(BuildGuides);

    /// <summary>Default list of initial SAP transaction and table encyclopedia entries.</summary>
    public static IReadOnlyList<TransactionEntry> Transactions => LazyTransactions.Value;

    /// <summary>Default list of guided troubleshooting procedures.</summary>
    public static IReadOnlyList<DiagnosticGuide> DiagnosticGuides => LazyGuides.Value;

    private static IReadOnlyList<TransactionEntry> BuildTransactions()
    {
        return new List<TransactionEntry>
        {
            new()
            {
                Code = "ME80FN",
                Title = "Evaluaciones Generales de Pedidos (43 / 41 / 45)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Extracción masiva de PO 43..., Pedidos de Nacionalización 41... (ingresos, 9 cols hasta UMP, Alm. A001) y consulta de Pedidos de Traslado 45... para eliminación de posiciones.",
                WhenToUse = "Pre-recepción (solo 41... en ingresos; 43... para compras) y borrado de posiciones en lotes de pedidos 45... (Ctd.máx. y Tipo doc. vacíos, doble clic -> F7 -> Basurero).",
                NavigationPath = "SAP Menu -> Logística -> Gestión de materiales -> Compras -> Pedido -> Evaluaciones -> ME80FN",
                Inputs = ["PO 43... / Ped. Nac. 41... / Ped. Traslado 45...", "Material (opcional)", "Tipo doc. F (compras) o vacío (45...)"],
                Outputs = ["Grilla ALV de 9 cols hasta UMP", "Centro C001 / Alm. A001", "Acceso a ME23N/F7"],
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "SE16N",
                Title = "Visualizador General de Tablas (EINA, MAST, STPO)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Consulta de solo lectura en tablas SAP: EINA (código proveedor IDNLF y UM base LMEIN), MAST (enlace PRK -> STLNR) y STPO (componentes hijos y curva MENGE).",
                WhenToUse = "Cruzar MAT. PROVEEDOR en EINA (pegar solo MATNR sin LIFNR y BORRAR el límite Ctd.máx.aciertos 500) o reconstruir curvas BOM en MAST/STPO.",
                NavigationPath = "Transacción directa /nSE16N",
                Inputs = ["Tabla EINA / MAST / STPO", "Lista masiva en MATNR o STLNR", "Ctd.máx.aciertos vacío"],
                Outputs = ["MATNR, IDNLF, LMEIN (EINA)", "STLNR, IDNRK, MENGE (MAST/STPO)"],
                OperationalRisks = ["Dejar Ctd.máx.aciertos=500 trunca resultados silenciosamente en EINA."],
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "MB51",
                Title = "Listado de Documentos de Material (101–102 / 641–642)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Auditar movimientos contabilizados en Centro C001: ingresos 101–102 (neto 101 − 102) y despachos a tiendas 641–642.",
                WhenToUse = "Confirmar ingreso contable del Pedido 41 (Doc. #5 del expediente físico) o respaldo de facturación a tiendas en Cierre de Despacho.",
                NavigationPath = "Logística -> Gestión de materiales -> Gestión de stocks -> Entorno -> Información de stocks -> Documentos de material",
                Inputs = ["Lista masiva de materiales", "Centro C001", "Clases 101–102 o 641–642"],
                Outputs = ["Balance neto Mov 101 − 102", "Respaldo de despacho 641"],
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "VL31N",
                Title = "Crear Entrega Entrante (18...)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Genera la Entrega Entrante (prefijo 18..., 9 dígitos) a partir del Pedido de Nacionalización 41..., registrando IMP-XXX en Gestión 2 -> Ident. ext.",
                WhenToUse = "Al dar de alta un contenedor en SAP/EWM después de validar el Pedido 41... y atributos en /SCWM/MON.",
                NavigationPath = "Logística -> Logistics Execution -> Entrada de mercancías -> Para entrega entrante -> Crear -> Documento individual",
                Inputs = ["Pedido 41...", "Gestión 2 -> Ident. ext. = IMP-XXX"],
                Outputs = ["Número de Entrega Entrante (18...)"],
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "/SCWM/MON",
                Title = "Monitor de Gestión de Almacén EWM (C001 / SAP)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Atributos masivos (Z1/C001/ZALB/PICK/Z001), confirmación en fondo (doble Status C), Stock Físico (9 cols para Esquemas), Cola de mensajes y cambio de stock NCR (F1->Q3 o F2->F1->Q3).",
                WhenToUse = "Ingreso de contenedores, validación en ubicación IMP-XXX, destrabe de BTS/Outlet, exportación de Stock Físico y transición a Q3 para NCR.",
                NavigationPath = "Transacción /n/SCWM/MON (Almacén C001, Monitor SAP)",
                Inputs = ["Almacén C001", "Monitor SAP", "Productos / Ubicación / Entrega"],
                Outputs = ["Doble Status C", "Stock Físico 9 columnas", "Clase de stock Q3 en NOTAS DE CREDITO"],
                OperationalRisks = ["En NCR con stock F2, pasar obligatoriamente F2 -> F1 -> Q3 (prohibido F2 -> Q3 directo)."],
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "/SCWM/PRDI",
                Title = "Actualizar Entrega Entrante EWM (Embalar 8000018)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Embalaje de entrega 18... (Ctrl+F3 con Mat. embalaje 8000018 -> HU de 18 dígitos) y creación de Tarea de Almacén hacia CLARIFICACION.",
                WhenToUse = "Después de VL31N: embalar en cero, salir y reentrar a la entrega antes de crear la tarea hacia CLARIFICACION.",
                NavigationPath = "Transacción /n/SCWM/PRDI -> Buscar entrega 18... -> Embalar (Ctrl+F3)",
                Inputs = ["Entrega 18...", "Mat. embalaje 8000018", "Destino CLARIFICACION"],
                Outputs = ["HU 18 dígitos (112345678...)", "Documento/Tarea EWM"],
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "/SCWM/PACK",
                Title = "Embalar General EWM (Puesto AC03 · HU 8000021)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Creación de HU de 18 dígitos con Material de Embalaje 8000021 en ubicación AJUSTES <USUARIO> para segregación de NCR, ajustes y salidas.",
                WhenToUse = "Paso 1 de SOP-NCR-01 antes de extraer unidades con /SCWM/RFUI 427.",
                NavigationPath = "Transacción /n/SCWM/PACK (Almacén C001, Puesto AC03, UM 1 -> F8)",
                Inputs = ["Almacén C001", "Puesto AC03", "Mat. embalaje 8000021", "Ubicación AJUSTES <USUARIO>"],
                Outputs = ["HU destino de 18 dígitos para NCR/ajustes"],
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "RFUI",
                Title = "/SCWM/RFUI — Radiofrecuencia EWM (Atajos 427 y 522)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Terminal RF en C001 / TermEstán. YE00: atajo 427 (extracción parcial desde HU origen del IMP hacia HU 8000021) y atajo 522 (traslado Ad Hoc 05-02-02 ClProc Y999 / TipUMp Z002 hacia IMP-XXX o NOTAS DE CREDITO).",
                WhenToUse = "Ingresos (solo 522: CLARIFICACION -> IMP-XXX) y Notas de Crédito (1° 427 extracción -> 2° 522 a NOTAS DE CREDITO).",
                NavigationPath = "Transacción /n/SCWM/RFUI (C001, TermEstán. YE00, menú 427 o 522)",
                Inputs = ["HU 18 dígitos", "ClProc Y999 (en 522)", "UbicDest IMP-XXX o NOTAS DE CREDITO"],
                Outputs = ["Traslado HU confirmado (casilla gris automática)"],
                OperationalRisks = ["522 en RFUI es atajo de menú 05-02-02, no la clase de movimiento MM-IM 522."],
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "MIGO",
                Title = "Movimiento de Mercancías (S/4HANA)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Contabilización y visualización de documentos de material en S/4HANA (reemplaza MB1A/MB03 obsoletas según Nota SAP 2210569).",
                WhenToUse = "Consultar o contabilizar movimientos de almacén cuando aplique fuera del flujo automático EWM.",
                NavigationPath = "Logística -> Gestión de materiales -> Gestión de stocks -> Movimiento de mercancías -> MIGO",
                Inputs = ["Operación (A01/A04)", "Referencia de pedido o entrega"],
                Outputs = ["Documento de material MATDOC"],
                EpistemicTier = EpistemicTier.OfficialSapDoc
            },
            new()
            {
                Code = "MM60",
                Title = "Índice de Materiales (GCP, Descripciones y Costo Base)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Consulta masiva de textos breves (Control de Calidad) y obtención de Grupo de Compras (GCP) + Precio base CRC en C001 para cálculo USD de Notas de Crédito.",
                WhenToUse = "Poblar BASE DE DATOS (paso 4) y valorar ítems en SOP-NCR-01 (Importe USD = Precio MM60 ÷ TC compra más bajo BCCR).",
                NavigationPath = "Transacción directa /nMM60",
                Inputs = ["Material(es) SAP", "Centro C001"],
                Outputs = ["Descripción breve", "Grupo de compras (GCP)", "Precio base CRC"],
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "VKP2",
                Title = "Visualizar Precios de Venta al Público (Solo Control de Calidad)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Consulta de precios retail (PVP en colones CRC) para verificación de etiquetado en muelle.",
                WhenToUse = "Exclusivamente en paso 6 de BASE DE DATOS para Control de Calidad.",
                NavigationPath = "Transacción directa /nVKP2",
                Inputs = ["Lista consolidada de materiales"],
                Outputs = ["Precio de venta retail en CRC"],
                OperationalRisks = ["VKP2 muestra precio de venta retail en CRC; PROHIBIDO usarlo como costo de importación (EKPO-NETPR) o en Notas de Crédito."],
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "ME21N",
                Title = "Crear Devolución de Proveedor Importaciones (NCR 40...)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Emisión oficial de Nota de Crédito 40... (Devol. prov. Importac., Org. CIMP, GCP de MM60, Sociedad 1000, Almacén A001, Centro C001, texto bilingüe + INVOICE).",
                WhenToUse = "Fase final de SOP-NCR-01 tras segregar stock en Q3 (NOTAS DE CREDITO) y calcular importe = MM60 ÷ TC compra más bajo BCCR.",
                NavigationPath = "Compras -> Pedido -> Crear -> ME21N (selector: Devol. prov. Importac.)",
                Inputs = ["Proveedor", "Org. CIMP / GCP / Soc. 1000", "Material, Ctd, A001/C001, Importe USD (2 dec.)"],
                Outputs = ["Documento NCR 400000XXXX + PDF oficial"],
                OperationalRisks = ["Grabar UNA sola vez (evita duplicar 40...). Si falla formato decimal, cambiar punto por coma."],
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "ME22N",
                Title = "Modificar Pedido / Borrado de Posiciones en Pedidos 45...",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Ampliación de PO por sobrantes autorizados o eliminación controlada de posiciones en Pedidos de Traslado 45... (F7 desde vista -> marcar filas -> Basurero Borrar -> Sí -> Grabar).",
                WhenToUse = "Gestión de sobrantes aprobados por Compras y limpieza de posiciones en pedidos 45... (SOP-IMP-06B).",
                NavigationPath = "Compras -> Pedido -> Modificar -> ME22N (o F7 desde consulta de pedido)",
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "ME23N",
                Title = "Visualizar Pedido de Compra / Traslado (43... / 45...)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Inspección de posiciones, tolerancias de entrega y acceso mediante F7 (Visualizar/Modificar) para borrar posiciones autorizadas en pedidos 45...",
                WhenToUse = "Revisar tolerancias de sobrantes, detalle de PO 43 y abrir pedidos 45... desde la lista ALV.",
                NavigationPath = "Compras -> Pedido -> Visualizar -> ME23N",
                Inputs = ["Número de pedido (43... o 45...)"],
                Outputs = ["Posiciones, tolerancias, acceso F7 a edición"],
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "/SCWM/ERP_STOCKCHECK",
                Title = "Comparación Niveles Stock ERP (Destrabe BTS/Outlet)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Verificación masiva de consistencia ERP vs. EWM para destrabar pedidos 45 hacia Outlet / tareas 8000 y respaldo de Despacho.",
                WhenToUse = "Gestión de BTS/Outlet (SOP-IMP-05B) y Checklist de Despacho (#11).",
                NavigationPath = "Transacción /n/SCWM/ERP_STOCKCHECK",
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "/SCWM/DIFF_ANALYZER",
                Title = "Analizador de Diferencias de Almacén (Mov 711 / 712)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Liquidación de diferencias de inventario EWM hacia ERP: 711 = BAJA (− stock, faltante) y 712 = ALZA (+ stock, sobrante).",
                WhenToUse = "Al cerrar ajustes de inventario físico (/SCWM/PI_CREATE / PI_COUNT) según aprobación de Jefatura.",
                NavigationPath = "Transacción /n/SCWM/DIFF_ANALYZER",
                OperationalRisks = ["Sentido 711 (Baja) / 712 (Alza) en EWM es inverso al par MM-IM clásico 701 (Alza) / 702 (Baja)."],
                EpistemicTier = EpistemicTier.CompanyVerified
            },
            new()
            {
                Code = "MB52",
                Title = "Stock en Almacén (Cuadro Blanco Despacho)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Consulta de existencias por almacén (libre utilización, inspección de calidad y stock bloqueado) para CIERRE DESP y Checklist #9.",
                WhenToUse = "Validación de remanentes tras despacho Mov 641 (doble clic al layout para totalizar Inspección y Bloqueado).",
                NavigationPath = "Transacción directa /nMB52",
                EpistemicTier = EpistemicTier.CompanyVerified
            },
            new()
            {
                Code = "MB5T",
                Title = "Stock en Tránsito (Pedidos 45 / 8000)",
                ObjectKind = SapObjectKind.StandardTransaction,
                Purpose = "Control de mercadería en tránsito entre C001 y tiendas, y revisión individual (uno por uno) para ajustes de pedido 8000.",
                WhenToUse = "Destrabe de pedidos 8000 en BTS (uno por uno) y respaldo #7 del Checklist de Despacho.",
                NavigationPath = "Transacción directa /nMB5T",
                EpistemicTier = EpistemicTier.CompanyVerified
            },
            new()
            {
                Code = "ZDescarga",
                Title = "ZDescarga — Término Operativo Excel (Muelle AS:AT)",
                ObjectKind = SapObjectKind.ZTransaction,
                Purpose = "Etiqueta operativa en Excel (CIERRE RECEP cols AS:AT y hoja Bultos) para consolidar los bultos y unidades contados en muelle. No corresponde a una transacción /nZDescarga en SAP productivo.",
                WhenToUse = "Al poblar las tiras AS:AT en el Cierre de Recepción con los totales de CONTROL DATA.",
                NavigationPath = "Plantilla CIERRE RECEP (Cols AS:AT) / Hoja Bultos",
                Inputs = ["Archivo CONTROL DATA aprobado (TOTAL DE BULTOS y TOTAL DE UNIDADES)"],
                Outputs = ["Tira 1 AS:AT cuadrada contra Col H"],
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "EINA",
                Title = "Tabla EINA — Registro Info de Compras (IDNLF / LMEIN)",
                ObjectKind = SapObjectKind.SapTable,
                Purpose = "Tabla maestra que vincula el material SAP (MATNR) con el código del proveedor (IDNLF) y su unidad de medida base (LMEIN).",
                WhenToUse = "Paso 5 de BASE DE DATOS en SE16N (filtrar solo MATNR sin LIFNR; borrar límite 500).",
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "MAST",
                Title = "Tabla MAST — Enlace Material a Lista BOM (STLNR)",
                ObjectKind = SapObjectKind.SapTable,
                Purpose = "Vincula códigos padre de Prepack (PRK) con su número de lista de materiales (STLNR) para explosión de curvas y Esquemas.",
                WhenToUse = "Paso 2 de BASE DE DATOS y cruce de padres en SOP-IMP-05C (Esquemas).",
                EpistemicTier = EpistemicTier.EnvironmentValidated
            },
            new()
            {
                Code = "STPO",
                Title = "Tabla STPO — Posiciones de Lista BOM (IDNRK / MENGE)",
                ObjectKind = SapObjectKind.SapTable,
                Purpose = "Detalle de materiales hijos (tallas/colores) de un Prepack y su proporción exacta en la curva (MENGE).",
                WhenToUse = "Validar curvas padre-hijo en prepacks y desglose de tallas.",
                EpistemicTier = EpistemicTier.EnvironmentValidated
            }
        };
    }

    private static IReadOnlyList<DiagnosticGuide> BuildGuides()
    {
        return new List<DiagnosticGuide>
        {
            new()
            {
                GuideId = "DIAG-01-FALTANTE",
                Title = "Árbol de 5 Compuertas y Flujo NCR (Faltante / Dañado)",
                ProblemSummaryAndAffectedObjects = new DiagnosticProblemSummary(
                    "Diferencia negativa entre unidades físicas de muelle y Pedido 41 (o daño físico confirmado).",
                    ["PO_43", "PEDIDO_41", "MATERIAL", "CONTAINER"]),
                TargetDiscrepancyTypes = [DiscrepancyType.Shortage],
                TransactionCodes = ["MB51", "SE16N", "/SCWM/PACK", "RFUI", "/SCWM/MON", "MM60", "ME21N"],
                InvestigationSteps =
                [
                    "1. Compuerta 1 (Control de Calidad): Verificar archivo CONTROL DATA aprobado (en Montaje a Ciegas, pausar y mantener NCR = $0.00).",
                    "2. Compuerta 2 (4 Destinos): Confirmar que TOTAL DE UNIDADES sume ALISTO + A001 + A004 + Especial (nunca solo ALISTO).",
                    "3. Compuerta 3 (RADAR Parte B): Descartar que el faltante venga embarcado en otro contenedor (Parte B/C -> Bulto Cero, sin NCR).",
                    "4. Compuerta 4 (Revuelto / BTS): Descartar cruce con sobrante equivalente en otro código del mismo MAT. PROVEEDOR (EINA/STPO).",
                    "5. Compuerta 5 (MB51 + SOP-NCR-01): Cuadrar neto 101−102 en C001. Si persiste faltante/daño real: /SCWM/PACK (C001/AC03, 8000021 en AJUSTES) -> /SCWM/RFUI 427 -> /SCWM/RFUI 522 (Y999 a NOTAS DE CREDITO) -> /SCWM/MON (F1->Q3 o F2->F1->Q3) -> MM60 ÷ TC compra más bajo BCCR -> ME21N (Devol. prov. Importac., CIMP, GCP, 1000, grabar 1 vez -> 40...)."
                ]
            },
            new()
            {
                GuideId = "DIAG-02-SOBRANTE",
                Title = "Investigación de Sobrante y Gestión BTS -> Outlet",
                ProblemSummaryAndAffectedObjects = new DiagnosticProblemSummary(
                    "Unidades físicas mayores al Pedido 41 o saldos de Prepack (PRK) sin salida.",
                    ["PO_43", "MATERIAL", "CONTAINER"]),
                TargetDiscrepancyTypes = [DiscrepancyType.Overage],
                TransactionCodes = ["ME23N", "ME22N", "/SCWM/ERP_STOCKCHECK", "MB5T", "/SCWM/MON"],
                InvestigationSteps =
                [
                    "1. Descartar Revuelto contra otro material faltante del mismo proveedor y revisar si existe PO de EXCEDENTES en el Pedido 41.",
                    "2. Revisar tolerancias de sobreentrega en ME23N o escalar a Compras para ampliación (ME22N). Nunca incluir sobrantes en NCR 40....",
                    "3. Para saldos BTS (sobrantes, revueltos o saldos de PRK): levantar listado y fotos -> Distribución asigna tienda o Outlet (el cierre no sale hasta despachar el último BTS).",
                    "4. Si un pedido 45 Outlet (8000) queda trabado (línea amarilla sin C): confirmar tarea en Monitor, pasar materiales en /SCWM/ERP_STOCKCHECK, revisar Cola de mensajes y ajustar MB5T uno por uno."
                ]
            },
            new()
            {
                GuideId = "DIAG-03-REVUELTO",
                Title = "Investigación y Confirmación de Material Revuelto (Cross-Pack)",
                ProblemSummaryAndAffectedObjects = new DiagnosticProblemSummary(
                    "Par compensatorio donde un material falta y otro del mismo MAT. PROVEEDOR/categoría sobra en magnitud equivalente.",
                    ["PO_43", "MATERIAL", "CONTAINER"]),
                TargetDiscrepancyTypes = [DiscrepancyType.RevueltoCandidate],
                TransactionCodes = ["SE16N", "ME23N", "/SCWM/PACK", "RFUI"],
                InvestigationSteps =
                [
                    "1. Verificar que el par tenga deltas opuestos equivalentes y confirmar físicamente en muelle (etiqueta/color/talla).",
                    "2. Consultar EINA (MATNR/IDNLF/LMEIN sin límite 500) y MAST/STPO para validar relación de proveedor y curva.",
                    "3. Registrar el cruce en CIERRE RECEP (Cols J/K y L/M) sin compensar algebraicamente en los totales (Regla Cardinal) y gestionar el saldo físico como BTS si no existe código SAP (creación de código)."
                ]
            }
        };
    }
}
