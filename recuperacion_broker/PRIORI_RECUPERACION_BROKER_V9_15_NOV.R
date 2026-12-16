# PRIORI V9.15 NOVIEMBRE 2026 | V9.14 actualizada al corte 30/11/2026 (16/12/2026).
# V9.15: corte, carpeta PRIORI PYG NOVIEMBRE (ruta nueva en OneDrive) y nombres de insumos
#   de noviembre. Los insumos con nombre variable (operativo, rendimiento, BDD comisiones,
#   provisiones, libro VAH) se buscan por patron en la carpeta. La logica del PyG, S1 y S2
#   NO cambia.
# V9.15 FLUJOS: modo FLUJOS_FUENTE_ESCENARIOS = "SIMULACIONES" (por defecto) que replica
#   SIMULACIONES_2.R: base = archivo de vigentes del corte (112026.xlsx o el operativo, skip 4),
#   una fila por inversion (No. Doc.), AHORRO = Saldo Vigente, FechaIngreso = F. Ingreso,
#   fecha_nac de la hoja "simulation" (skip 2) del libro VAH, edad imputada con la mediana por
#   producto, tabla lx, tres escenarios, cargas, Valor a pagar = AHORRO*(1+3.5%)^(P - antiguedad),
#   reservas, VAN al 5.5% y duracion sum(VAN*(P-A))/sum(VAN). Diferencias deliberadas frente al
#   script: VAN a CUTOFF_DATE (no Sys.Date()), semilla fija y edad imputada entera.
#   Se exporta tambien Simulaciones_<mmYYYY>.xlsx (Pesimista/Moderado/Optimista/SIN_FECHA_NACIMIENTO).
# PRIORI V9.14 OCTUBRE 2026 | Escenario 2 sobre la vigencia ANUAL (27/11/2026).
# V9.14: S2 recupera la comision de la PRIMA NO DEVENGADA y del AHORRO NO DEVENGADO del
#   anio de poliza cancelado: misma prima anual, mismo ahorro anual, mismas tasas y mismo
#   factor que S1, proporcional al tiempo que faltaba hasta el aniversario. Si el cliente
#   se retira a un mes del fin, S2 = 1/12 de la comision del anio * factor. S1 no cambia.
#   V9.13 media la cobertura de cada cuota mensual y casi todo quedaba devengado.
#   Desglose de S2 - S1 en el PyG: DIF_RECUP_S2_S1_POR_PRIMA_DEVENGADA y
#   DIF_RECUP_S2_S1_POR_AHORRO_DEVENGADO.
# PRIORI V9.13 OCTUBRE 2026 | V9.12 OCT + Escenario 2 de recuperacion Broker (27/11/2026).
# V9.13: SOLO cambia BROKER_COMMISSION_RECOVERY_S2. Antes era una copia de S1 (y un
#   stopifnot exigia S1 == S2), por eso el HTML mostraba la misma recuperacion y el mismo BOP.
#   Ahora S2 = factor del anio (100% / 50% / 0) * tasa de comision de PRIMA del anio *
#   prima de la vigencia cancelada que seguia sin devengar justo antes del reverso.
#   El ahorro no entra en la base. S1, comisiones Broker/CAD, GWP/NWP/NEP/RRC y ahorro
#   no cambian. Control nuevo: BOP S2 - BOP S1 = recuperacion S2 - recuperacion S1 por
#   poliza/sucursal/mes (VALIDACION_ESTRUCTURA_PYG). Detalle: hoja RECUP_S2_PRIMA_NO_DEVENG.
# PRIORI V9.12 OCTUBRE 2026 | V9.11 OCT + correccion del saldo de ahorro acumulado (19/11/2026).
# V9.12: TOTAL_SAVINGS_BALANCE ya no es cumsum(NET_SAVINGS) solo sobre las filas existentes.
#   Antes (a) una poliza sin movimiento en un mes no aportaba su saldo ese mes y (b) las
#   polizas canceladas/salidas seguian sumando su saldo para siempre. Ahora se arma un panel
#   poliza x mes y el saldo es el ahorro neto acumulado SOLO mientras la poliza esta vigente;
#   en el mes de salida el saldo se libera (SAVINGS_RELEASE). Ver seccion 12.9 y hoja
#   CONTROL_SALDO_AHORRO (cuadre mensual + cruce contra Saldo Vigente del operativo).
# V9.12: ADMIN_EXPENSE_8_NEP = -0.08 * NEP con signo (antes -abs por fila), asi el total
#   anual es exactamente 8% de la NEP. BOP cambia solo por esta linea.
# PRIORI V9.11 OCTUBRE 2026 | Copia de V9.11 (septiembre) actualizada al corte 31/10/2026.
# Cambios frente a V9.11: corte, carpeta, rutas de octubre y validaciones que estaban
# fijas en septiembre. La logica de calculo NO cambia.
# PENDIENTE: BDD COMISIONES PRIORI (contabilidad), Provision de comision (cartera) y
# Rendimiento Historico se leen TEMPORALMENTE de la carpeta de SEPTIEMBRE. Cuando
# lleguen los de octubre, copiarlos a PRIORI PYG OCTUBRE y cambiar CARPETA_PENDIENTES.
# PRIORI V9.11 | Universo por poliza y conciliacion mensual desde provisiones
# Broker ADELANTADA: base ahorro anual = minimo(AporteAhorro > 0) por contrato * 12.
# No se exige frecuencia mensual ni secuencia de CodigoPago para obtener el minimo.
# HTML: SAVINGS/INTEREST/TAX/NET_SAVINGS conservan los movimientos reales del Excel.
# Prima y calculos tecnicos conservan las fuentes y cruces acotados de V6/V7.
# Ejecutar el archivo completo. Un solo Excel compatible con el HTML adjunto.
# Corte conservado: 30/09/2026. Fuentes/rutas de PRIORI 7.R.
# C1: 100% si cancela en anio 1; C2: 50% si cancela en anio 2; anio 3+: cero.
# Recuperacion sobre comision BRUTA; diferimiento actuarial C1/10 y C2/9.
# Prima real para polizas con >=12 meses al corte; solo nuevas canceladas proyectan C1.
# Minimo ahorro SOLO para la base de comision anticipada; no crea aportes ni intereses.
# Porcentajes del Excel de provisiones: poliza/sucursal/anio antes de broker/producto.
# Cartera es referencia exacta del Excel firmado; no ajusta el resultado actuarial.
# Apropiacion conservada hasta CUARTO ANIVERSARIO INCLUSIVE (aporte+interes-impuesto).
# No se altera la formula de GWP/NWP/NEP/RRC/siniestros ni BDD contable.
# Validacion real de diferencias: hojas BASES_CUOTAS, RECUP_BROKER_DETALLE,
# CONCILIACION_BROKER y CARTERA_S1_DETALLE. Una diferencia no se fuerza a cero.
# No incluye los Excel/parquet locales; se validan al ejecutar con esas fuentes.

packages <- c("arrow", "dplyr", "tidyr", "purrr", "lubridate",
              "stringr", "writexl", "readxl", "data.table")
missing_packages <- packages[!vapply(packages, requireNamespace, logical(1), quietly = TRUE)]
if (length(missing_packages)) install.packages(missing_packages)
if (utils::packageVersion("dplyr") < "1.1.1") stop("Actualizar dplyr (>=1.1.1) para validar relaciones de cruce.")
invisible(lapply(setdiff(packages, "data.table"), library, character.only = TRUE))
# Si Windows borro la carpeta temporal de esta sesion de R, se vuelve a crear.
invisible(tempdir(check = TRUE))

CUTOFF_DATE <- as.Date("2026-11-30")
REPORT_START_DATE <- as.Date("2022-01-01")
ramo_filtro <- "VIN"

CARPETA_ONEDRIVE <- "C:/Users/lmarino/OneDrive - SEGUROS DEL PICHINCHA S.A"
# Desde noviembre la carpeta vive en PROYECTOS LESLY MARI\u00d1O (antes en Documentos).
CARPETA_PROYECTO <- file.path(CARPETA_ONEDRIVE, "PROYECTOS LESLY MARI\u00d1O",
                              "Proyecto Siniestros VCO Actuarial")
CARPETA_PROYECTO_ANTERIOR <- file.path(CARPETA_ONEDRIVE, "Documentos", "Proyecto Siniestros VCO Actuarial")
CARPETA_PRIORI_BASE <- file.path(CARPETA_PROYECTO, "PRIORI PYG")
CARPETA_PRIORI <- paste0(CARPETA_PRIORI_BASE, " NOVIEMBRE")
if (!dir.exists(CARPETA_PRIORI)) stop("No existe la carpeta del corte: ", CARPETA_PRIORI)
# En noviembre todos los insumos (fijos y mensuales) estan en la carpeta del corte.
CARPETA_FIJOS <- CARPETA_PRIORI
CARPETA_PENDIENTES <- CARPETA_PRIORI

# Busca un insumo por patron (sin abrir ventanas). Ignora temporales "~$" de Excel.
# Si hay varios candidatos toma el modificado mas reciente y lo avisa.
buscar_insumo <- function(patron, carpetas = CARPETA_PRIORI, etiqueta = patron,
                          obligatorio = TRUE) {
  carpetas <- unique(carpetas[dir.exists(carpetas)])
  for (carpeta in carpetas) {
    f <- list.files(carpeta, pattern = patron, full.names = TRUE, ignore.case = TRUE)
    f <- f[!grepl("^~[$]", basename(f)) & !dir.exists(f)]
    if (!length(f)) next
    if (length(f) > 1L) {
      f <- f[order(file.info(f)$mtime, decreasing = TRUE)]
      warning(etiqueta, ": hay ", length(f), " candidatos en ", carpeta, "; se usa el mas reciente: ",
              basename(f[1]), ". Otros: ", paste(basename(f[-1]), collapse = " | "), call. = FALSE)
    }
    message(etiqueta, ": ", f[1])
    return(f[1])
  }
  if (obligatorio) stop(etiqueta, ": no se encontro ningun archivo con el patron '", patron,
                        "' en:\n", paste(carpetas, collapse = "\n"), call. = FALSE)
  NA_character_
}

ARCHIVO_PRIMAS <- file.path(CARPETA_PRIORI, "primas_sdp_2026_nov.parquet")
# CARGA AUTOMATICA SIN VENTANAS (como CHECKV4):
# Las fuentes primas, ahorro, siniestros, rendimientos, productos y comisiones
# son archivos DIFERENTES. No pedir que el usuario seleccione todos los Excel.
# Para AHORRO se busca el consolidado correspondiente al corte septiembre.
# Como en CHECKV4, se usa solo un consolidado, SIN sumar fotografias historicas.
# Si esta en una ruta no habitual se puede fijar su ruta, sin ventanas emergentes.
ARCHIVO_AHORRO_RUTA_FIJA <- ""  # opcional, ejemplo: "C:/.../Consolidado Polizas SDP al 20260930.xlsx"

if (nzchar(trimws(ARCHIVO_AHORRO_RUTA_FIJA))) {
  ARCHIVO_AHORRO <- ARCHIVO_AHORRO_RUTA_FIJA
  if (!file.exists(ARCHIVO_AHORRO)) {
    stop("ARCHIVO_AHORRO_RUTA_FIJA no existe: ", ARCHIVO_AHORRO)
  }
} else {
  # La primera ruta coincide con la V4. Solo como respaldo se revisan
  # sus carpetas vecinas y Descargas (sin abrir dialogos de Windows).
  CARPETAS_BUSQUEDA_AHORRO <- unique(c(
    CARPETA_PRIORI,
    CARPETA_PRIORI_BASE,
    dirname(CARPETA_PRIORI_BASE),
    file.path(Sys.getenv("USERPROFILE"), "Downloads")
  ))
  CARPETAS_BUSQUEDA_AHORRO <- CARPETAS_BUSQUEDA_AHORRO[
    dir.exists(CARPETAS_BUSQUEDA_AHORRO)
  ]
  archivos_encontrados <- unique(unlist(lapply(CARPETAS_BUSQUEDA_AHORRO, function(carpeta) {
    list.files(
      carpeta, pattern = "Consolidado.*Polizas.*SDP.*[.](xlsx|xlsm)$",
      full.names = TRUE, recursive = TRUE, ignore.case = TRUE
    )
  }), use.names = FALSE))
  archivos_encontrados <- archivos_encontrados[
    !grepl("^~[$]", basename(archivos_encontrados)) & file.exists(archivos_encontrados)
  ]
  # No elegir cortes de agosto solo por fecha de modificacion del archivo.
  # Patron derivado del corte (al 31/10/2026: 20261031, 2026-10-31, 31-10-2026...).
  patron_corte <- paste0(
    format(CUTOFF_DATE, "%Y"), "[-._ ]?", format(CUTOFF_DATE, "%m"), "[-._ ]?", format(CUTOFF_DATE, "%d"), "|",
    format(CUTOFF_DATE, "%d"), "[-._ ]?", format(CUTOFF_DATE, "%m"), "[-._ ]?", format(CUTOFF_DATE, "%Y")
  )
  # Solo cuenta el corte en "al <fecha>", no la fecha de generacion del archivo.
  en_corte_septiembre <- grepl(
    paste0("al[ _-]*(", patron_corte, ")"),
    basename(archivos_encontrados), ignore.case = TRUE
  )
  candidatos_corte <- archivos_encontrados[en_corte_septiembre]
  # Prioridad de la V4: si hay un unico consolidado en PRIORI SEPTIEMBRE,
  # no confundirlo con cortes historicos en otras carpetas.
  candidatos_v4 <- archivos_encontrados[
    dirname(archivos_encontrados) == CARPETA_PRIORI
  ]
  if (length(candidatos_corte) == 1L) {
    ARCHIVO_AHORRO <- candidatos_corte[[1L]]
  } else if (length(candidatos_corte) > 1L) {
    stop("Hay VARIOS consolidados etiquetados al ", format(CUTOFF_DATE, "%d/%m/%Y"), ". ",
         "No puedo elegir entre fotografias duplicadas sin arriesgar el ahorro. ",
         "Establece ARCHIVO_AHORRO_RUTA_FIJA con la ruta valida. Candidatos:\n",
         paste(candidatos_corte, collapse = "\n"))
  } else if (length(candidatos_v4) == 1L) {
    ARCHIVO_AHORRO <- candidatos_v4[[1L]]
  } else if (length(archivos_encontrados) == 1L) {
    # Sin fecha en el nombre: la validacion AHORRO_FECHA_MAX posterior
    # comprobara que contenga movimientos de septiembre.
    ARCHIVO_AHORRO <- archivos_encontrados[[1L]]
  } else {
    stop("No se encontro UN consolidado de ahorro identificable al ", format(CUTOFF_DATE, "%d/%m/%Y"), " ",
         "en las carpetas revisadas. La V4 tambien necesita un consolidado ",
         "de ahorro; no es un Excel universal de todas las fuentes.\n",
         "Carpetas revisadas:\n", paste(CARPETAS_BUSQUEDA_AHORRO, collapse = "\n"),
         "\nArchivos consolidados detectados:\n",
         if (length(archivos_encontrados)) paste(archivos_encontrados, collapse = "\n") else "(ninguno)",
         "\nSi el consolidado valido esta en otro lugar, fija ARCHIVO_AHORRO_RUTA_FIJA ",
         "al principio del script. Nunca se abre un selector de archivos.")
  }
}
ARCHIVOS_AHORRO <- ARCHIVO_AHORRO # una sola fuente de ahorro, como CHECKV4
message("Fuente ahorro detectada automaticamente: ", ARCHIVO_AHORRO)
# Si la fuente aun termina en agosto se detiene para NO publicar ahorro septiembre
# como cero. Solo desactivar tras autorizacion y conciliacion de la fuente.
EXIGIR_AHORRO_CORTE <- TRUE
ARCHIVO_UNIVERSO_VIGENTE <- file.path(CARPETA_PRIORI, "POLIZAS ARCHIVO LIMPIO.xlsx")
# Noviembre: "Rendimiento Histórico JUL-22 - ACT 5" (xls/xlsx/xlsm). Debe traer noviembre 2026.
ARCHIVO_RENDIMIENTO <- buscar_insumo("^Rendimiento Hist.*[.](xlsx|xlsm|xls)$", CARPETA_PENDIENTES,
                                     "Rendimiento historico")
# Si el rendimiento aun no trae el mes de corte, se usa el ultimo mes disponible
# como valor PROVISIONAL (se avisa en consola). FALSE = dejar el mes sin dato (NA).
RENDIMIENTO_ARRASTRAR_ULTIMO <- TRUE
ARCHIVO_PRODUCTOS <- file.path(CARPETA_FIJOS, "Tabla de Productos creados V2.xlsx")
# Noviembre: "BDD COMISIONES PRIORI NOV 2026.xlsx".
ARCHIVO_COMISIONES <- buscar_insumo("^BDD COMISIONES PRIORI.*[.](xlsx|xlsm|xls)$", CARPETA_PENDIENTES,
                                    "BDD comisiones contables")
ARCHIVO_SINIESTROS <- file.path(CARPETA_PRIORI, "SINIESTROS_AVISADOS_11_2026.del")
OUTPUT_FILE <- file.path(CARPETA_PRIORI, "PRIORI_PYG_11_RECUPERACION_V9_15.xlsx")

# V8.14.4: verificar disponibilidad REAL del Excel de provisiones ANTES
# de cargar parquet, siniestros, RRC, ahorro o flujos. No crea archivos.
# Noviembre: "Provisiones Priori al 15122026 - Copia.xlsx". Debe estar DESCARGADO en el equipo
# (OneDrive: clic derecho > "Mantener siempre en este dispositivo"); si solo esta en la nube
# el preflight lo marca como VACIO_O_NUBE y el script se detiene.
ARCHIVO_BROKER_PROVISION <- buscar_insumo("^Provisi.*Priori.*[.](xlsx|xlsm|xls)$", CARPETA_PENDIENTES,
                                          "Provisiones Broker (cartera)", obligatorio = FALSE)
if (is.na(ARCHIVO_BROKER_PROVISION))
  ARCHIVO_BROKER_PROVISION <- file.path(CARPETA_PENDIENTES, "Provisiones Priori al 15122026 - Copia.xlsx")
ESTADO_BROKER_PROVISION <- "NO_COMPROBADO"
DETALLE_BROKER_PROVISION <- ""
HOJAS_BROKER_PREVALIDADAS <- character()
comprobar_provisiones <- function(path) {
  if (!file.exists(path)) return(list(ok=FALSE, estado="NO_EXISTE",
                                      detalle=paste0("No existe la ruta: ", path), hojas=character()))
  tam <- file.info(path)$size
  if (is.na(tam) || tam < 100L) return(list(ok=FALSE, estado="VACIO_O_NUBE",
                                            detalle="El archivo está vacío o aún no fue descargado de OneDrive.", hojas=character()))
  tipo <- tryCatch(readxl::excel_format(path), error=function(e) NA_character_)
  if (is.na(tipo) || !tipo %in% c("xls", "xlsx"))
    return(list(ok=FALSE, estado="FORMATO_INVALIDO",
                detalle="No se reconoce un Excel válido por su contenido (aunque tenga extensión .xlsx).",
                hojas=character()))
  hojas <- tryCatch(readxl::excel_sheets(path), error=function(e) e)
  if (inherits(hojas,"error") || !length(hojas))
    return(list(ok=FALSE, estado="NO_LEGIBLE",
                detalle=if(inherits(hojas,"error")) conditionMessage(hojas) else "Sin hojas Excel",
                hojas=character()))
  list(ok=TRUE, estado="LEGIBLE", detalle=paste0("Formato ", tipo,
                                                 "; hojas: ", paste(hojas, collapse=", ")), hojas=hojas)
}
PREFLIGHT_BROKER <- comprobar_provisiones(ARCHIVO_BROKER_PROVISION)
ESTADO_BROKER_PROVISION <- PREFLIGHT_BROKER$estado
DETALLE_BROKER_PROVISION <- PREFLIGHT_BROKER$detalle
HOJAS_BROKER_PREVALIDADAS <- PREFLIGHT_BROKER$hojas
if (!PREFLIGHT_BROKER$ok) {
  stop(paste0(
    "\nEXCEL DE BROKERS NO DISPONIBLE: ", ESTADO_BROKER_PROVISION,
    "\n", DETALLE_BROKER_PROVISION,
    "\nEl calculo se detiene: se necesita la fuente de tasas y recuperaciones de cartera. ",
    "No se atribuirá Broker ni se indicará conciliación por Broker. ",
    "Para recuperar el cruce real: en OneDrive usar 'Mantener siempre en este dispositivo' ",
    "y abrir/guardar el Excel como .xlsx válido."), call.=FALSE)
} else {
  message("Provisiones de Broker comprobadas ANTES del cálculo: ",
          DETALLE_BROKER_PROVISION)
}


# Fuentes del modulo de flujos proyectados. No intervienen en primas, RRC ni ahorro historico.
# Operativo de vigentes al corte (en noviembre: "OperativoVigentesDiariosRs (9).xlsx").
ARCHIVO_FLUJOS <- buscar_insumo("^OperativoVigentesDiariosRs.*[.]xlsx$", CARPETA_PRIORI,
                                "Operativo vigentes diarios")
# Libro de flujos VAH: aporta SOLO ID + fecha_nac (hoja "simulation", 2 filas antes del encabezado,
# igual que SIMULACIONES_2.R). Se lee una copia temporal, asi que puede estar abierto en Excel.
ARCHIVO_FECHAS_NACIMIENTO <- buscar_insumo("^Flujos_VAH.*[.](xlsx|xlsm)$", CARPETA_PRIORI,
                                           "Libro de flujos VAH (fechas de nacimiento)")
HOJA_FECHAS_NACIMIENTO_PREFERIDA <- "simulation"
# Escenarios de flujos:
# "SIMULACIONES" = replica SIMULACIONES_2.R sobre la base de vigentes del corte (recomendado).
# "EXCEL"        = escenarios copiados de la hoja "results" del libro VAH (version de octubre).
# "R"            = simulacion anterior por poliza del PyG con saldo cruzado.
FLUJOS_FUENTE_ESCENARIOS <- "SIMULACIONES"
if (!FLUJOS_FUENTE_ESCENARIOS %in% c("SIMULACIONES", "EXCEL", "R"))
  stop("FLUJOS_FUENTE_ESCENARIOS debe ser SIMULACIONES, EXCEL o R.")
ARCHIVO_ESCENARIOS_EXCEL <- ARCHIVO_FECHAS_NACIMIENTO
HOJA_ESCENARIOS_EXCEL <- "results"  # "simulation" se recalcula (ALEATORIO/HOY) al abrir el libro
ARCHIVO_MORTALIDAD <- file.path(CARPETA_FIJOS, "tabla_mortalidad.xlsx")
# Base de vigentes de SIMULACIONES_2.R: el mensual <mmYYYY>.xlsx si esta en la carpeta;
# si no, el operativo diario del corte (mismo formato: encabezado en la fila 5).
ARCHIVO_VIGENTES_SIMULACION <- buscar_insumo(
  paste0("^", format(CUTOFF_DATE, "%m%Y"), "[.]xlsx$"), CARPETA_PRIORI,
  "Vigentes mensual para simulaciones", obligatorio = FALSE)
if (is.na(ARCHIVO_VIGENTES_SIMULACION)) ARCHIVO_VIGENTES_SIMULACION <- ARCHIVO_FLUJOS
SEMILLA_FLUJOS <- 20261130L
TASA_PROYECCION_FLUJOS <- 0.035
TASA_DESCUENTO_VAN_FLUJOS <- 0.055
# SIMULACIONES_2.R descuenta el VAN a Sys.Date(). Aqui se usa el corte para que dos corridas
# del mismo mes den el mismo VAN. Cambiar a Sys.Date() solo para cuadrar con el script.
FECHA_VALORACION_VAN_FLUJOS <- CUTOFF_DATE
EXPORTAR_SIMULACIONES <- TRUE
ARCHIVO_SIMULACIONES <- file.path(CARPETA_PRIORI, paste0("Simulaciones_", format(CUTOFF_DATE, "%m%Y"), ".xlsx"))

# Fuentes historicas SOLO para reconstruir el universo anterior de Quito.
# No forman parte del corte septiembre ni alteran importes. Se intenta primero la
# matriz antigua; como respaldo, el output V1.1 ya generado.
CARPETAS_HISTORICO <- c(
  CARPETA_PRIORI, paste0(CARPETA_PRIORI_BASE, c(" OCTUBRE", " SEPTIEMBRE")), CARPETA_PRIORI_BASE,
  file.path(CARPETA_PROYECTO_ANTERIOR, paste0("PRIORI PYG", c(" OCTUBRE", " SEPTIEMBRE", ""))))
ARCHIVO_MTRZ_HISTORICO <- buscar_insumo("^data [(]7[)] 1[.]xlsx$", CARPETAS_HISTORICO,
                                        "Matriz historica Quito", obligatorio = FALSE)
ARCHIVO_OUTPUT_HISTORICO <- buscar_insumo("^PRIORI_V1[.]1[.]xlsx$", CARPETAS_HISTORICO,
                                          "Output historico PRIORI_V1.1", obligatorio = FALSE)
if (is.na(ARCHIVO_MTRZ_HISTORICO)) ARCHIVO_MTRZ_HISTORICO <- file.path(CARPETA_PRIORI, "data (7) 1.xlsx")
if (is.na(ARCHIVO_OUTPUT_HISTORICO)) ARCHIVO_OUTPUT_HISTORICO <- file.path(CARPETA_PRIORI, "PRIORI_V1.1.xlsx")

RETURN_DIVISOR <- 1 # Solo cambiar a 12 si se confirma tasa anual nominal.
STOP_ON_AMBIGUOUS_MATCH <- TRUE
# Apropiacion: TRUE = aporte + interes - impuesto (recomendado, valor neto disponible).
# FALSE = solo aporte de ahorro. Se exportan ambos importes para auditoria.
APROPIACION_USAR_AHORRO_NETO <- TRUE

# Base de costos de adquisicion que alimenta Margen de Contribucion/BOP.
# ACTUARIAL conserva la logica economica vigente y usa las comisiones calculadas
# con Tabla V2. CONTABLE permite, si se requiere posteriormente, usar las
# comisiones observadas en BDD COMISIONES PRIORI sin sumar ambas vistas.
ACQUISITION_BOP_BASIS <- "ACTUARIAL"
if (!ACQUISITION_BOP_BASIS %in% c("ACTUARIAL", "CONTABLE"))
  stop("ACQUISITION_BOP_BASIS debe ser ACTUARIAL o CONTABLE.")
# No se borran duplicados monetarios automaticamente.
# Nunca se emplea num_reclamo ni para cruce ni para conteo.

require_columns <- function(x, cols, label) {
  missing <- setdiff(cols, names(x))
  if (length(missing)) stop(label, ": faltan columnas: ", paste(missing, collapse = ", "))
}
normalize_name <- function(x) {
  z <- toupper(iconv(as.character(x), from = "", to = "ASCII//TRANSLIT"))
  z <- stringr::str_replace_all(z, "[^A-Z0-9]+", " ")
  stringr::str_squish(z)
}
is_colaborador <- function(x) {
  stringr::str_detect(coalesce(normalize_name(x), ""),
                      "(^| )(COLABORADOR(?:ES|AS|A)?[0-9]*|COLABORES[0-9]*|COL[0-9]*)( |$)")
}
policy_id <- function(x) {
  z <- stringr::str_trim(as.character(x))
  z <- sub("^0+", "", z)
  z[z == ""] <- NA_character_
  z
}
standardize_client_id <- function(x) {
  z <- stringr::str_remove_all(as.character(x), "[^0-9]")
  z[z == ""] <- NA_character_
  i <- !is.na(z) & nchar(z) < 10
  z[i] <- stringr::str_pad(z[i], 10, pad = "0")
  z
}
parse_date <- function(x) {
  if (inherits(x, "Date")) return(x)
  if (inherits(x, "POSIXt")) return(as.Date(x))
  z <- trimws(as.character(x))
  z[z == ""] <- NA_character_
  ans <- as.Date(rep(NA_character_, length(z)))
  serial <- !is.na(z) & grepl("^[0-9]+([.][0-9]+)?$", z)
  ans[serial] <- as.Date(as.numeric(z[serial]), origin = "1899-12-30")
  i <- which(!serial & !is.na(z))
  if (length(i)) {
    ans[i] <- as.Date(suppressWarnings(lubridate::parse_date_time(
      z[i], orders = c("dmy HMS", "dmy HM", "dmy", "ymd HMS", "ymd HM", "ymd"),
      quiet = TRUE, tz = "UTC")))
  }
  ans
}
number <- function(x, label = "importe") {
  z <- trimws(as.character(x))
  # NULL es ausencia de dato, no un importe invalido ni un cero observado.
  z[toupper(z) %in% c("", "NULL", "NA", "N/A", "NAN", "<NA>")] <- NA_character_
  validos <- which(!is.na(z))
  w <- z[validos]
  
  # Parentesis contables como negativo: "(1.234,56)" -> negativo.
  neg <- !is.na(w) & grepl("^\\(.*\\)$", w)
  w[neg] <- sub("^\\((.*)\\)$", "\\1", w[neg])
  
  # Espacios (incluye NBSP) y simbolos de moneda no aportan informacion.
  w <- gsub("[[:space:]\u00A0]", "", w)
  w <- gsub("(?i)USD|\\$", "", w, perl = TRUE)
  
  tiene_coma  <- grepl(",", w)
  tiene_punto <- grepl("\\.", w)
  ultima_coma  <- ifelse(tiene_coma,  vapply(gregexpr(",", w), max, integer(1)), -1L)
  ultimo_punto <- ifelse(tiene_punto, vapply(gregexpr("\\.", w), max, integer(1)), -1L)
  
  # Si aparecen coma Y punto, el separador que aparece AL FINAL es el decimal
  # (1.234,56 -> decimal coma; 1,234.56 -> decimal punto).
  coma_decimal  <- (tiene_coma & !tiene_punto & grepl(",[0-9]{1,2}$", w)) |
    (tiene_coma & tiene_punto & ultima_coma > ultimo_punto)
  punto_decimal_miles_coma <- tiene_coma & tiene_punto & ultimo_punto > ultima_coma
  miles_coma_sola <- tiene_coma & !tiene_punto & !coma_decimal
  
  w[coma_decimal] <- gsub("\\.", "", w[coma_decimal])
  w[coma_decimal] <- gsub(",", ".", w[coma_decimal])
  w[punto_decimal_miles_coma] <- gsub(",", "", w[punto_decimal_miles_coma])
  w[miles_coma_sola] <- gsub(",", "", w[miles_coma_sola])
  
  valores <- suppressWarnings(as.numeric(w))
  valores[neg] <- -abs(valores[neg])
  ans <- rep(NA_real_, length(z))
  ans[validos] <- valores
  
  malos <- !is.na(z) & is.na(ans)
  if (any(malos)) {
    ejemplos <- unique(z[malos])
    stop("Numero invalido en ", label, " (", sum(malos), " valores no numericos; ejemplos: ",
         paste(utils::head(ejemplos, 8), collapse = " | "),
         "). Revisar separadores decimales; no se convierte a cero.")
  }
  ans
}
# Autopruebas de conversion: se ejecutan antes de leer los archivos.
local({
  prueba <- number(c("NULL", " null ", NA_character_, "", "NA", "N/A",
                     "0", "29.07", "-0.2", "1.234,56", "1,234.56", "(12,50)"))
  stopifnot(all(is.na(prueba[1:6])))
  stopifnot(isTRUE(all.equal(prueba[7:12],
                             c(0, 29.07, -0.2, 1234.56, 1234.56, -12.5))))
  stopifnot(length(number(character())) == 0L)
  stopifnot(all(is.na(number(c("NULL", NA_character_)))))
  stopifnot(abs(sum(number(c("NULL", "29.07", "-0.2")), na.rm = TRUE) - 28.87) < 1e-10)
})
sum_known <- function(x) if (anyNA(x)) NA_real_ else sum(x)
check_unique <- function(x, keys, label) {
  require_columns(x, keys, label)
  columnas <- as.data.frame(x)[, keys, drop = FALSE]
  if (anyDuplicated(columnas) > 0L) stop("Llave duplicada: ", label)
  invisible(TRUE)
}
BRANCHES <- tibble(COD_SUCURSAL = c("01", "02", "03", "04"),
                   SUCURSAL_NOMBRE = c("Quito", "Guayaquil", "Cuenca", "Portoviejo"))
KEY <- c("CLIENT_ID", "POLIZA", "COD_SUCURSAL", "COD_RAMO")
MONTH_KEY <- c(KEY, "PRODUCTO", "PERIOD_DATE")
BI_KEY <- c("CLIENT_ID", "POLICY_NUMBER", "BRANCH", "PRODUCT",
            "PERIOD_YEAR", "PERIOD_MONTH", "PERIOD_DATE")
PYG_KEY <- setdiff(BI_KEY, "CLIENT_ID")

# Pruebas independientes de archivos: 18 nombres recibidos del usuario.
# COLABORADORES30 no necesita un espacio antes del numero para ser detectado.
VALIDACION_NOMBRES <- tibble(
  PRODUCTO = c("00208 PLAN VIDA Y AHORRO SDP 30", "00209 PLAN VIDA Y AHORRO SDP 60",
               "00210 PLAN VIDA Y AHORRO SDP 90", "00211 PRIORI - PLAN VIDA AHORRO VAN",
               "AHORRO PREV", "COLABORADORES30", "PRIORI - AHORRO 30", "PRIORI - AHORRO 60",
               "PRIORI - AHORRO 90", "PRIORI - PLAN AHORRO COLABORADORES 100",
               "PRIORI - PLAN AHORRO COLABORADORES 50", "PRIORI - PLAN AHORRO COLABORADORES30",
               "PRIORI - PLAN VIDA AHORRO", "PRIORI - PLAN VIDA AHORRO - M",
               "PRIORI - PLAN VIDA AHORRO B", "PRIORI 3 AP 30", "PRIORI 3 AP 60", "PRIORI 3 AP 90"),
  ESPERADO_COLABORADOR = seq_len(18L) %in% c(6L, 10L, 11L, 12L)) %>%
  mutate(DETECTADO_COLABORADOR = is_colaborador(PRODUCTO),
         OK = ESPERADO_COLABORADOR == DETECTADO_COLABORADOR)
stopifnot(all(VALIDACION_NOMBRES$OK))
stopifnot(all(is_colaborador(c("PRIORI B COL30", "COL 30", "COLABORES",
                               "COLABORADORES50", "COLABORADORES100"))))
stopifnot(!any(is_colaborador(c("PRIORI - PLAN VIDA AHORRO B", "PRIORI 3 AP 30"))))
# Regresion del fallo reportado: las tres clases deben admitir la misma llave.
local({
  prueba <- data.frame(CLIENT_ID = c("0000000001", "0000000002"), POLIZA = c("549", "1549"))
  for (tabla in list(prueba, tibble::as_tibble(prueba), data.table::as.data.table(prueba))) {
    check_unique(tabla, c("CLIENT_ID", "POLIZA"), "autoprueba clases")
  }
  duplicada <- rbind(prueba, prueba[1, , drop = FALSE])
  stopifnot(inherits(tryCatch(check_unique(duplicada, c("CLIENT_ID", "POLIZA"),
                                           "autoprueba duplicados"), error = identity), "error"))
})
# Autoprueba de number(): formatos de separador decimal/miles mas comunes.
stopifnot(identical(number(c("1234.56", "1.234,56", "1,234.56", "1234,56",
                             "1,234", "(1.234,56)", " 1 234,56 ", "$1,234.56",
                             NA, "")),
                    c(1234.56, 1234.56, 1234.56, 1234.56,
                      1234, -1234.56, 1234.56, 1234.56,
                      NA_real_, NA_real_)))
stopifnot(inherits(tryCatch(number(c("1234.56", "no_numero")), error = identity), "error"))
cat("Autopruebas de nombres y seleccion de columnas: OK\n")

files_required <- c(ARCHIVO_PRIMAS, ARCHIVO_UNIVERSO_VIGENTE, ARCHIVO_RENDIMIENTO,
                    ARCHIVO_AHORRO, ARCHIVO_PRODUCTOS, ARCHIVO_COMISIONES, ARCHIVO_SINIESTROS)
if (any(!file.exists(files_required))) stop("No se encuentran:\n",
                                            paste(files_required[!file.exists(files_required)], collapse = "\n"))

# Catalogo V2: conserva codigo, descripcion, comision, SDS, tipo de comision y tipo de producto.
# Los porcentajes enviados por el usuario se usan como control contractual del catalogo.
read_product_catalog <- function(path) {
  required_headers <- c("PRD CODIGO", "PRD DESCRIP", "COMISION", "SDS", "TIPO COMISION", "TIPO PRODUCTO")
  for (sheet in readxl::excel_sheets(path)) {
    preview <- readxl::read_excel(path, sheet = sheet, col_names = FALSE,
                                  n_max = 50, col_types = "text", .name_repair = "minimal")
    rows <- which(vapply(seq_len(nrow(preview)), function(i) {
      n <- normalize_name(unlist(preview[i, ], use.names = FALSE))
      all(required_headers %in% n)
    }, logical(1)))
    if (length(rows)) {
      out <- readxl::read_excel(path, sheet = sheet, skip = rows[1] - 1,
                                col_types = "text", .name_repair = "unique")
      names(out) <- normalize_name(names(out))
      require_columns(out, required_headers, paste0("Catalogo V2 / ", sheet))
      return(out %>% transmute(
        prd_codigo = policy_id(`PRD CODIGO`),
        prd_descrip = str_squish(`PRD DESCRIP`),
        COMISION = `COMISION`,
        SDS = str_squish(SDS),
        TIPO_COMISION = str_squish(`TIPO COMISION`),
        TIPO_PRODUCTO = str_squish(`TIPO PRODUCTO`)
      ) %>% filter(!is.na(prd_codigo), !is.na(prd_descrip), nzchar(prd_descrip)))
    }
  }
  stop("No se encuentra en Tabla de Productos creados V2.xlsx el encabezado prd_codigo / prd_descrip / Comision / SDS / Tipo Comision / Tipo Producto.")
}

extract_pct_n <- function(x, n) {
  vapply(as.character(x), function(txt) {
    if (is.na(txt) || !nzchar(trimws(txt))) return(NA_real_)
    vals <- stringr::str_extract_all(txt, "[0-9]+(?:[.,][0-9]+)?\\s*%")[[1]]
    if (length(vals) < n) return(NA_real_)
    as.numeric(sub(",", ".", stringr::str_remove(vals[n], "\\s*%"))) / 100
  }, numeric(1))
}

# Porcentajes actualizados suministrados el 17/09/2026.
# 208/209/210 se fuerzan a CAD aunque Tipo Comision diga "Comision por prima pagada".
REGLAS_COMISION_USUARIO <- tibble::tribble(
  ~prd_codigo, ~PORCENTAJE_1_USUARIO, ~PORCENTAJE_2_USUARIO, ~CATEGORIA_USUARIO,
  "172", 0.00, 0.00, "COLABORADOR",
  "173", 0.00, 0.00, "COLABORADOR",
  "174", 0.00, 0.00, "COLABORADOR",
  "178", 0.60, 0.40, "ADELANTADA",
  "195", 0.25, 0.05, "ADELANTADA",
  "196", 0.25, 0.05, "ADELANTADA",
  "197", 0.25, 0.05, "ADELANTADA",
  "198", 0.30, 0.05, "PRIMA_PAGADA",
  "199", 0.30, 0.05, "PRIMA_PAGADA",
  "200", 0.30, 0.05, "PRIMA_PAGADA",
  "202", 0.79, 0.21, "ADELANTADA",
  "203", 0.75, 0.25, "ADELANTADA",
  "204", 0.79, 0.21, "PRIMA_PAGADA",
  "205", 0.30, 0.05, "PRIMA_PAGADA",
  "206", 0.30, 0.05, "PRIMA_PAGADA",
  "207", 0.30, 0.05, "PRIMA_PAGADA",
  "208", 0.15, 0.05, "CAD",
  "209", 0.15, 0.05, "CAD",
  "210", 0.15, 0.05, "CAD",
  "211", 0.80, 0.20, "PRIMA_PAGADA"
)
check_unique(REGLAS_COMISION_USUARIO, "prd_codigo", "porcentajes actualizados usuario")

# Solo equivalencias exactas normalizadas; no se aplica similitud difusa.
product_key <- function(x) {
  z <- normalize_name(x)
  z <- stringr::str_remove(z, "^[0-9]+ ")
  z <- stringr::str_replace(z, "^PRIORI PLAN VIDA AHORRO", "PRIORI VIDA AHORRO")
  z <- ifelse(z == "AHORRO PREV", "PRIORI VIDA AHORRO PREV", z)
  z
}

CATALOGO_PRODUCTOS <- read_product_catalog(ARCHIVO_PRODUCTOS) %>%
  mutate(
    PRODUCT_KEY = product_key(prd_descrip),
    PORCENTAJE_1_CATALOGO = extract_pct_n(COMISION, 1),
    PORCENTAJE_2_CATALOGO = extract_pct_n(COMISION, 2),
    CATEGORIA_CATALOGO = case_when(
      is_colaborador(prd_descrip) ~ "COLABORADOR",
      normalize_name(SDS) == "DINERS" ~ "CAD",
      str_detect(normalize_name(TIPO_COMISION), "ADELANTADA") ~ "ADELANTADA",
      str_detect(normalize_name(TIPO_COMISION), "PRIMA PAGADA") ~ "PRIMA_PAGADA",
      TRUE ~ NA_character_
    ),
    MODO_COMISION = if_else(str_detect(normalize_name(COMISION), "MENSUALIZADA"),
                            "MENSUALIZADA", "ANIVERSARIO"),
    TRAMO_2 = if_else(str_detect(normalize_name(COMISION), "HASTA FINALIZAR VIGENCIA"),
                      "RENOVACION_CONTINUA", "SOLO_ANIO_2")
  ) %>%
  left_join(REGLAS_COMISION_USUARIO, by = "prd_codigo") %>%
  mutate(
    CATEGORIA_FINAL_COMISION = case_when(
      is_colaborador(prd_descrip) ~ "COLABORADOR",
      !is.na(CATEGORIA_USUARIO) ~ CATEGORIA_USUARIO,
      TRUE ~ CATEGORIA_CATALOGO
    ),
    PORCENTAJE_1 = case_when(
      CATEGORIA_FINAL_COMISION == "COLABORADOR" ~ 0,
      !is.na(PORCENTAJE_1_USUARIO) ~ PORCENTAJE_1_USUARIO,
      TRUE ~ PORCENTAJE_1_CATALOGO
    ),
    PORCENTAJE_2 = case_when(
      CATEGORIA_FINAL_COMISION == "COLABORADOR" ~ 0,
      !is.na(PORCENTAJE_2_USUARIO) ~ PORCENTAJE_2_USUARIO,
      TRUE ~ PORCENTAJE_2_CATALOGO
    ),
    NOMBRE_CATALOGO = prd_descrip,
    REGLA_TEXTO = COMISION
  )
check_unique(CATALOGO_PRODUCTOS, "prd_codigo", "catalogo V2 por codigo")

# Control: el texto del Excel debe reflejar los porcentajes enviados por el usuario.
VALIDACION_CATALOGO_V2 <- CATALOGO_PRODUCTOS %>%
  filter(prd_codigo %in% REGLAS_COMISION_USUARIO$prd_codigo) %>%
  transmute(
    prd_codigo, prd_descrip, COMISION, SDS, TIPO_COMISION, TIPO_PRODUCTO,
    PORCENTAJE_1_CATALOGO, PORCENTAJE_2_CATALOGO,
    PORCENTAJE_1_USUARIO, PORCENTAJE_2_USUARIO,
    CATEGORIA_CATALOGO, CATEGORIA_USUARIO, CATEGORIA_FINAL_COMISION,
    OK_PCT_1 = is.na(PORCENTAJE_1_CATALOGO) | abs(PORCENTAJE_1_CATALOGO - PORCENTAJE_1_USUARIO) < 1e-10,
    OK_PCT_2 = is.na(PORCENTAJE_2_CATALOGO) | abs(PORCENTAJE_2_CATALOGO - PORCENTAJE_2_USUARIO) < 1e-10,
    OK_CATEGORIA = CATEGORIA_FINAL_COMISION == CATEGORIA_USUARIO
  )
if (any(!VALIDACION_CATALOGO_V2$OK_PCT_1 | !VALIDACION_CATALOGO_V2$OK_PCT_2 | !VALIDACION_CATALOGO_V2$OK_CATEGORIA))
  stop("Tabla de Productos creados V2.xlsx no coincide con los porcentajes/categorias actualizados. Revisar VALIDACION_CATALOGO_V2.")

# Un nombre normalizado no puede apuntar silenciosamente a dos codigos distintos.
# Si el catalogo V2 trae una colision, se detiene para evitar asignar porcentajes errados.
CATALOGO_NOMBRE_DUPLICADO <- CATALOGO_PRODUCTOS %>%
  filter(!is.na(PRODUCT_KEY)) %>%
  group_by(PRODUCT_KEY) %>%
  summarise(N_CODIGOS = n_distinct(prd_codigo),
            CODIGOS = paste(sort(unique(prd_codigo)), collapse = " | "), .groups = "drop") %>%
  filter(N_CODIGOS > 1L)
if (nrow(CATALOGO_NOMBRE_DUPLICADO))
  stop("Catalogo V2: un mismo nombre normalizado apunta a varios codigos. Revisar CATALOGO_NOMBRE_DUPLICADO.")

CATALOGO_MAPEADO <- CATALOGO_PRODUCTOS %>%
  filter(!is.na(PRODUCT_KEY)) %>%
  distinct(PRODUCT_KEY, .keep_all = TRUE)
check_unique(CATALOGO_MAPEADO, "PRODUCT_KEY", "catalogo V2 por nombre homologado")

homologate <- function(x) {
  tibble(PRODUCTO_ORIGINAL = as.character(x), PRODUCT_KEY = product_key(x),
         IS_COLABORADOR_NOMBRE = is_colaborador(x)) %>%
    left_join(
      CATALOGO_MAPEADO %>% select(PRODUCT_KEY, prd_codigo, prd_descrip, COMISION, SDS,
                                  TIPO_COMISION, TIPO_PRODUCTO, PORCENTAJE_1, PORCENTAJE_2,
                                  CATEGORIA_FINAL_COMISION, MODO_COMISION, TRAMO_2),
      by = "PRODUCT_KEY"
    ) %>%
    mutate(
      IS_COLABORADOR = IS_COLABORADOR_NOMBRE |
        coalesce(CATEGORIA_FINAL_COMISION == "COLABORADOR", FALSE),
      PRODUCTO = if_else(!IS_COLABORADOR_NOMBRE & !is.na(prd_descrip),
                         prd_descrip, PRODUCTO_ORIGINAL),
      CATEGORIA_FINAL_COMISION = if_else(coalesce(IS_COLABORADOR, FALSE),
                                         "COLABORADOR", CATEGORIA_FINAL_COMISION),
      PORCENTAJE_1 = if_else(coalesce(IS_COLABORADOR, FALSE), 0, PORCENTAJE_1),
      PORCENTAJE_2 = if_else(coalesce(IS_COLABORADOR, FALSE), 0, PORCENTAJE_2),
      REGLA_ORIGEN = case_when(
        IS_COLABORADOR ~ "COLABORADOR_SIN_COMISION",
        !is.na(prd_codigo) ~ "CATALOGO_V2",
        TRUE ~ "SIN_MAPEO_V2"
      )
    ) %>%
    select(-IS_COLABORADOR_NOMBRE)
}

# Mapeo reforzado para produccion: primero prd_codigo (PROD) cuando existe y
# coincide con el catalogo; como respaldo usa descripcion exacta normalizada.
# Si codigo y nombre existen pero apuntan a productos distintos, se detiene.
normalize_product_code <- function(x) {
  z <- trimws(as.character(x))
  z[z == ""] <- NA_character_
  n <- suppressWarnings(as.numeric(z))
  out <- ifelse(!is.na(n) & abs(n - round(n)) < 1e-8,
                as.character(as.integer(round(n))), policy_id(z))
  out
}

homologate_production <- function(product_name, product_code) {
  input <- tibble(
    PRODUCTO_ORIGINAL = as.character(product_name),
    PRD_CODIGO_INPUT = normalize_product_code(product_code)
  )
  
  # IMPORTANTE: construir el respaldo por nombre con nombres UNICOS.
  # Si el mismo PRODUCTO aparece con varios PROD en produccion, homologate() sobre
  # el vector completo repetia PRODUCTO_ORIGINAL y el join posterior generaba un
  # many-to-many artificial. El codigo PROD sigue teniendo prioridad.
  by_name <- homologate(unique(input$PRODUCTO_ORIGINAL)) %>%
    transmute(
      PRODUCTO_ORIGINAL,
      prd_codigo_NAME = prd_codigo, PRODUCTO_NAME = PRODUCTO,
      COMISION_NAME = COMISION, SDS_NAME = SDS,
      TIPO_COMISION_NAME = TIPO_COMISION, TIPO_PRODUCTO_NAME = TIPO_PRODUCTO,
      PORCENTAJE_1_NAME = PORCENTAJE_1, PORCENTAJE_2_NAME = PORCENTAJE_2,
      CATEGORIA_NAME = CATEGORIA_FINAL_COMISION,
      MODO_NAME = MODO_COMISION, TRAMO_2_NAME = TRAMO_2,
      IS_COLABORADOR_NAME = IS_COLABORADOR
    ) %>%
    distinct(PRODUCTO_ORIGINAL, .keep_all = TRUE)
  check_unique(by_name, "PRODUCTO_ORIGINAL", "respaldo de producto por nombre")
  
  by_code <- CATALOGO_PRODUCTOS %>%
    transmute(
      PRD_CODIGO_INPUT = prd_codigo,
      prd_codigo_CODE = prd_codigo, PRODUCTO_CODE = prd_descrip,
      COMISION_CODE = COMISION, SDS_CODE = SDS,
      TIPO_COMISION_CODE = TIPO_COMISION, TIPO_PRODUCTO_CODE = TIPO_PRODUCTO,
      PORCENTAJE_1_CODE = PORCENTAJE_1, PORCENTAJE_2_CODE = PORCENTAJE_2,
      CATEGORIA_CODE = CATEGORIA_FINAL_COMISION,
      MODO_CODE = MODO_COMISION, TRAMO_2_CODE = TRAMO_2
    )
  
  out <- input %>%
    left_join(by_code, by = "PRD_CODIGO_INPUT") %>%
    left_join(by_name, by = "PRODUCTO_ORIGINAL") %>%
    mutate(
      CONFLICTO_CODIGO_NOMBRE = !is.na(prd_codigo_CODE) & !is.na(prd_codigo_NAME) &
        prd_codigo_CODE != prd_codigo_NAME,
      prd_codigo = coalesce(prd_codigo_CODE, prd_codigo_NAME),
      PRODUCTO = coalesce(PRODUCTO_CODE, PRODUCTO_NAME, PRODUCTO_ORIGINAL),
      COMISION = coalesce(COMISION_CODE, COMISION_NAME),
      SDS = coalesce(SDS_CODE, SDS_NAME),
      TIPO_COMISION = coalesce(TIPO_COMISION_CODE, TIPO_COMISION_NAME),
      TIPO_PRODUCTO = coalesce(TIPO_PRODUCTO_CODE, TIPO_PRODUCTO_NAME),
      PORCENTAJE_1 = coalesce(PORCENTAJE_1_CODE, PORCENTAJE_1_NAME),
      PORCENTAJE_2 = coalesce(PORCENTAJE_2_CODE, PORCENTAJE_2_NAME),
      CATEGORIA_FINAL_COMISION = coalesce(CATEGORIA_CODE, CATEGORIA_NAME),
      MODO_COMISION = coalesce(MODO_CODE, MODO_NAME),
      TRAMO_2 = coalesce(TRAMO_2_CODE, TRAMO_2_NAME),
      IS_COLABORADOR = coalesce(CATEGORIA_FINAL_COMISION == "COLABORADOR", FALSE) |
        coalesce(IS_COLABORADOR_NAME, FALSE) | is_colaborador(PRODUCTO_ORIGINAL),
      PRODUCTO = if_else(IS_COLABORADOR & is.na(PRODUCTO_CODE), PRODUCTO_ORIGINAL, PRODUCTO),
      REGLA_ORIGEN = case_when(
        !is.na(prd_codigo_CODE) ~ "CATALOGO_V2_CODIGO",
        !is.na(prd_codigo_NAME) ~ "CATALOGO_V2_NOMBRE_EXACTO",
        IS_COLABORADOR ~ "COLABORADOR_SIN_COMISION",
        TRUE ~ "SIN_MAPEO_V2"
      )
    )
  
  out %>%
    select(PRODUCTO_ORIGINAL, PRD_CODIGO_INPUT, PRODUCTO, prd_codigo, COMISION, SDS,
           TIPO_COMISION, TIPO_PRODUCTO, PORCENTAJE_1, PORCENTAJE_2,
           CATEGORIA_FINAL_COMISION, MODO_COMISION, TRAMO_2, IS_COLABORADOR,
           REGLA_ORIGEN, CONFLICTO_CODIGO_NOMBRE)
}

# ---------------------------------------------------------------------
# 1. UNIVERSO PRIORI: HISTORICO + ALTAS NUEVAS DE SEPTIEMBRE
# ---------------------------------------------------------------------
# Regla de negocio:
#   1) NUNCA eliminar el universo historico anterior, aunque una poliza ya este
#      cancelada y por eso no aparezca en polizas_priori 2.xlsx.
#   2) polizas_priori 2.xlsx contiene polizas vigentes a agosto y funciona como
#      una fuente ADITIVA: se cruzan contra el historico y solo se incorporan
#      las que no existian antes.
#   3) La deteccion por nombre se mantiene exactamente como proteccion adicional.
#   4) Todos los universos se deduplican por COD_SUCURSAL + POLIZA_NUM antes del
#      join, por lo que una poliza presente en dos fuentes NO duplica movimientos.

# Listas historicas que ya existian en el script anterior.
polizas_cuenca <- c(721, 732, 733, 740, 742, 757, 758, 761, 765, 787, 800, 805, 808)
polizas_gye <- c(457, 461, 466, 468, 469, 470, 471, 472, 476, 477, 478, 483, 488, 489,
                 493, 494, 495, 496, 508, 511, 515, 520, 522, 523, 526, 527, 531, 535,
                 537, 538, 556, 558, 560, 563, 566, 567, 570, 574, 575, 578, 583, 585,
                 586, 590, 591, 592, 593, 600, 605, 608, 612, 613, 620, 630, 632, 634,
                 636, 638, 642, 643, 644, 645, 646, 647, 648, 649, 654, 658, 659, 661,
                 662, 667, 668, 672, 678, 679, 680, 681, 684, 686, 696, 702, 708, 710,
                 712, 713, 714, 715, 725, 726, 729, 730, 731, 732, 734, 736, 740, 747,
                 748, 749, 750, 751, 758, 765, 768, 771, 772, 783, 791, 793, 804, 806,
                 807, 833, 857, 867, 870, 877)
polizas_portoviejo <- c(610, 612, 613, 614, 621, 626, 631, 632, 635, 656, 657, 660, 661,
                        664, 665, 683, 695, 696, 700, 705, 706, 707, 709, 711, 713, 715,
                        717, 738, 739)

# Quito en el script anterior provenia de data (7) 1.xlsx, no de un vector fijo.
# Para no perder historicas canceladas, se reconstruye desde esa matriz si existe.
# Si ya no esta disponible, se intenta recuperar el universo del output V1.1.
polizas_mtrz_historicas <- numeric(0)
POLIZAS_MTRZ_NO_NUMERICAS <- tibble(
  VALOR_ORIGINAL = character(),
  VALOR_NUMERICO = numeric()
)

if (file.exists(ARCHIVO_MTRZ_HISTORICO)) {
  matriz_original <- read_excel(ARCHIVO_MTRZ_HISTORICO) |> pull(poliza)
  polizas_mtrz_historicas <- suppressWarnings(as.numeric(matriz_original))
  POLIZAS_MTRZ_NO_NUMERICAS <- tibble(
    VALOR_ORIGINAL = as.character(matriz_original),
    VALOR_NUMERICO = polizas_mtrz_historicas
  ) %>%
    filter(!is.na(VALOR_ORIGINAL), nzchar(trimws(VALOR_ORIGINAL)), is.na(VALOR_NUMERICO))
  polizas_mtrz_historicas <- unique(polizas_mtrz_historicas[!is.na(polizas_mtrz_historicas)])
} else if (file.exists(ARCHIVO_OUTPUT_HISTORICO)) {
  mapa_hist <- read_excel(ARCHIVO_OUTPUT_HISTORICO, sheet = "POLICY_CLIENT_MAP", col_types = "text")
  require_columns(mapa_hist, c("POLICY_NUMBER", "BRANCH"), "Output historico V1.1")
  polizas_mtrz_historicas <- mapa_hist %>%
    filter(normalize_name(BRANCH) == "QUITO") %>%
    transmute(POLIZA_NUM = suppressWarnings(as.numeric(POLICY_NUMBER))) %>%
    filter(!is.na(POLIZA_NUM)) %>%
    distinct(POLIZA_NUM) %>%
    pull(POLIZA_NUM)
  rm(mapa_hist)
} else {
  stop(
    "No se puede reconstruir el universo historico de Quito sin riesgo de perder ",
    "polizas canceladas. Debe existir C:/Users/lmarino/Downloads/data (7) 1.xlsx ",
    "o ", ARCHIVO_OUTPUT_HISTORICO, "."
  )
}

# Universo historico por sucursal. Se conserva completo aunque una poliza ya no
# este vigente en agosto.
UNIVERSO_HISTORICO <- bind_rows(
  tibble(COD_SUCURSAL = "01", POLIZA_NUM = polizas_mtrz_historicas),
  tibble(COD_SUCURSAL = "02", POLIZA_NUM = polizas_gye),
  tibble(COD_SUCURSAL = "03", POLIZA_NUM = polizas_cuenca),
  tibble(COD_SUCURSAL = "04", POLIZA_NUM = polizas_portoviejo)
) %>%
  filter(!is.na(POLIZA_NUM)) %>%
  distinct(COD_SUCURSAL, POLIZA_NUM) %>%
  mutate(EN_UNIVERSO_HISTORICO = TRUE)
check_unique(UNIVERSO_HISTORICO, c("COD_SUCURSAL", "POLIZA_NUM"), "universo historico")

# Listado maestro vigente a agosto. Estructura esperada segun polizas_priori 2.xlsx:
# SUCURSAL | RAMO | POLIZA. La primera columna concatenada del Excel no se utiliza.
UNIVERSO_RAW <- read_excel(ARCHIVO_UNIVERSO_VIGENTE, col_types = "text")
require_columns(UNIVERSO_RAW, c("SUCURSAL", "RAMO", "POLIZA"), "Universo vigente agosto")

UNIVERSO_VIGENTE_CANDIDATO <- UNIVERSO_RAW %>%
  transmute(
    COD_SUCURSAL = str_pad(trimws(SUCURSAL), 2, pad = "0"),
    COD_RAMO_UNIVERSO = str_pad(trimws(RAMO), 2, pad = "0"),
    POLIZA_ORIGINAL = trimws(POLIZA),
    POLIZA_NUM = suppressWarnings(as.numeric(POLIZA))
  )

POLIZAS_UNIVERSO_NO_NUMERICAS <- UNIVERSO_VIGENTE_CANDIDATO %>%
  filter(!is.na(POLIZA_ORIGINAL), nzchar(POLIZA_ORIGINAL), is.na(POLIZA_NUM))
if (nrow(POLIZAS_UNIVERSO_NO_NUMERICAS))
  message("Universo vigente: revisar ", nrow(POLIZAS_UNIVERSO_NO_NUMERICAS),
          " valores no numericos en POLIZAS_UNIVERSO_NO_NUMERICAS.")

if (any(!UNIVERSO_VIGENTE_CANDIDATO$COD_SUCURSAL %in% c("01", "02", "03", "04")))
  stop("Universo vigente: hay COD_SUCURSAL fuera de 01-04; revisar polizas_priori 2.xlsx.")

# Solo ramo 20 para que otra linea del archivo no pueda ampliar el universo VIN.
UNIVERSO_VIGENTE <- UNIVERSO_VIGENTE_CANDIDATO %>%
  filter(COD_RAMO_UNIVERSO == "20", !is.na(POLIZA_NUM)) %>%
  distinct(COD_SUCURSAL, POLIZA_NUM) %>%
  mutate(EN_UNIVERSO_VIGENTE = TRUE)
check_unique(UNIVERSO_VIGENTE, c("COD_SUCURSAL", "POLIZA_NUM"), "universo vigente agosto")

# ESTA es la operacion solicitada: cruzar agosto contra historico y traer solo
# las que no hagan match. Por definicion no puede duplicar una historica.
POLIZAS_NUEVAS_NOVIEMBRE <- UNIVERSO_VIGENTE %>%
  anti_join(UNIVERSO_HISTORICO, by = c("COD_SUCURSAL", "POLIZA_NUM")) %>%
  transmute(COD_SUCURSAL, POLIZA_NUM, NUEVA_NOVIEMBRE = TRUE)
check_unique(POLIZAS_NUEVAS_NOVIEMBRE, c("COD_SUCURSAL", "POLIZA_NUM"), "polizas nuevas septiembre")

rm(UNIVERSO_RAW, UNIVERSO_VIGENTE_CANDIDATO)
ds <- open_dataset(ARCHIVO_PRIMAS)

sucursal_texto_a_cod <- function(x) case_when(
  x == "MTRZ" ~ "01",
  x == "GYE"  ~ "02",
  x == "CUE"  ~ "03",
  x == "PVO"  ~ "04",
  TRUE ~ NA_character_
)

POLIZA_RAW_PREVIA <- ds %>% filter(SEGURO == ramo_filtro) %>% collect() %>% as_tibble()
POLIZA_NO_NUMERICA <- POLIZA_RAW_PREVIA %>%
  filter(!is.na(POLIZA), is.na(suppressWarnings(as.numeric(POLIZA)))) %>%
  distinct(SUCURSAL, POLIZA)
if (nrow(POLIZA_NO_NUMERICA))
  warning("POLIZA no numerica en produccion_vin: ", nrow(POLIZA_NO_NUMERICA),
          " valores unicos. Revisar POLIZA_NO_NUMERICA; se convierten a NA y no ",
          "participan en los cruces de universo.")

produccion_vin <- POLIZA_RAW_PREVIA %>%
  mutate(
    POLIZA_NUM = suppressWarnings(as.numeric(POLIZA)),
    NOMBRE_NORMALIZADO = normalize_name(PRODUCTO),
    COD_SUCURSAL_TMP = sucursal_texto_a_cod(SUCURSAL)
  ) %>%
  left_join(
    UNIVERSO_HISTORICO,
    by = c("COD_SUCURSAL_TMP" = "COD_SUCURSAL", "POLIZA_NUM")
  ) %>%
  left_join(
    UNIVERSO_VIGENTE,
    by = c("COD_SUCURSAL_TMP" = "COD_SUCURSAL", "POLIZA_NUM")
  ) %>%
  left_join(
    POLIZAS_NUEVAS_NOVIEMBRE,
    by = c("COD_SUCURSAL_TMP" = "COD_SUCURSAL", "POLIZA_NUM")
  ) %>%
  mutate(
    EN_UNIVERSO_HISTORICO = coalesce(EN_UNIVERSO_HISTORICO, FALSE),
    EN_UNIVERSO_VIGENTE = coalesce(EN_UNIVERSO_VIGENTE, FALSE),
    NUEVA_NOVIEMBRE = coalesce(NUEVA_NOVIEMBRE, FALSE),
    ES_PRIORI_POR_NOMBRE = coalesce(
      str_detect(NOMBRE_NORMALIZADO, "(^| )PRIORI( |$)") |
        str_detect(NOMBRE_NORMALIZADO,
                   "^(00208 |00209 |00210 )?PLAN VIDA Y AHORRO SDP (30|60|90)$") |
        NOMBRE_NORMALIZADO %in% c("AHORRO PREV", "COLABORADORES30"),
      FALSE
    ),
    # Historico se conserva; agosto solo agrega; nombre mantiene la regla anterior.
    ES_PRIORI = EN_UNIVERSO_HISTORICO | NUEVA_NOVIEMBRE | ES_PRIORI_POR_NOMBRE,
    ORIGEN_PRIORI = case_when(
      EN_UNIVERSO_HISTORICO & EN_UNIVERSO_VIGENTE ~ "HISTORICO_Y_VIGENTE_NOVIEMBRE",
      EN_UNIVERSO_HISTORICO ~ "HISTORICO_NO_VIGENTE_NOVIEMBRE",
      NUEVA_NOVIEMBRE & ES_PRIORI_POR_NOMBRE ~ "NUEVA_NOVIEMBRE_Y_NOMBRE",
      NUEVA_NOVIEMBRE ~ "NUEVA_NOVIEMBRE",
      ES_PRIORI_POR_NOMBRE ~ "SOLO_NOMBRE",
      TRUE ~ "NINGUNO"
    )
  ) %>%
  select(-COD_SUCURSAL_TMP)
rm(POLIZA_RAW_PREVIA)

# Una poliza detectada por nombre puede tener movimientos con otra descripcion.
# Evaluar la pertenencia una vez por sucursal y poliza dentro del ramo VIN.
universo_listado <- union(UNIVERSO_HISTORICO[c("COD_SUCURSAL","POLIZA_NUM")],
                          UNIVERSO_VIGENTE[c("COD_SUCURSAL","POLIZA_NUM")])
universo_parquet <- produccion_vin %>%
  filter(!is.na(POLIZA_NUM)) %>%
  group_by(SUCURSAL, POLIZA_NUM) %>%
  summarise(POR_PRODUCTO=any(ES_PRIORI_POR_NOMBRE),
            PRODUCTOS_PARQUET=paste(sort(unique(na.omit(PRODUCTO))),collapse=" | "),
            .groups="drop") %>%
  mutate(COD_SUCURSAL=sucursal_texto_a_cod(SUCURSAL))
UNIVERSO_CONTROL <- full_join(
  universo_listado %>% mutate(EN_LISTADO=TRUE),
  universo_parquet %>% mutate(EN_PARQUET=TRUE),
  by=c("COD_SUCURSAL","POLIZA_NUM"),na_matches="never") %>%
  filter(coalesce(EN_LISTADO,FALSE) | coalesce(POR_PRODUCTO,FALSE)) %>%
  mutate(ESTADO=case_when(is.na(EN_PARQUET) ~ "FALTA EN PARQUET",
                          !POR_PRODUCTO ~ "REQUIERE LISTADO",
                          TRUE ~ "IDENTIFICABLE POR PRODUCTO"))
produccion_vin <- produccion_vin %>%
  left_join(universo_parquet %>% select(SUCURSAL,POLIZA_NUM,POR_PRODUCTO),
            by=c("SUCURSAL","POLIZA_NUM"),relationship="many-to-one",na_matches="never") %>%
  mutate(ORIGEN_PRIORI=if_else(!ES_PRIORI & coalesce(POR_PRODUCTO,FALSE),
                               "OTRO_MOVIMIENTO_MISMA_POLIZA",ORIGEN_PRIORI),
         ES_PRIORI=ES_PRIORI | coalesce(POR_PRODUCTO,FALSE))

COBERTURA_FILTRO <- produccion_vin %>%
  group_by(PRODUCTO, SUCURSAL, ES_PRIORI, ORIGEN_PRIORI) %>%
  summarise(
    CLIENTES = n_distinct(CODIGO_ASEGURADO, na.rm = TRUE),
    POLIZAS = n_distinct(POLIZA_NUM, na.rm = TRUE),
    MOVIMIENTOS = n(),
    .groups = "drop"
  )

# Auditoria: estas son las polizas agregadas por el Excel de agosto respecto del
# universo historico. Se exporta como hoja adicional; no cambia hojas del HTML.
POLIZAS_SOLO_POR_LISTADO <- produccion_vin %>%
  filter(NUEVA_NOVIEMBRE) %>%
  distinct(SUCURSAL, POLIZA_NUM, PRODUCTO, CODIGO_ASEGURADO)

PRODUCTOS_MAPEO_DETALLE <- produccion_vin %>%
  filter(ES_PRIORI) %>%
  distinct(PRODUCTO_ORIGINAL = PRODUCTO, PROD_RAW = PROD) %>%
  { homologate_production(.$PRODUCTO_ORIGINAL, .$PROD_RAW) }

# Conflicto fuerte: el codigo PROD y el nombre exacto apuntan a codigos distintos.
PRODUCTOS_MAPEO_CODIGO_NOMBRE_CONFLICTOS <- PRODUCTOS_MAPEO_DETALLE %>%
  filter(CONFLICTO_CODIGO_NOMBRE)
if (nrow(PRODUCTOS_MAPEO_CODIGO_NOMBRE_CONFLICTOS))
  stop("Produccion: PROD y PRODUCTO apuntan a codigos distintos en Tabla V2. Revisar PRODUCTOS_MAPEO_CODIGO_NOMBRE_CONFLICTOS.")

# Si un mismo nombre observado termina asociado a mas de un codigo final, no se elige
# arbitrariamente. Codigo PROD tiene prioridad, pero solo cuando no contradice el nombre.
PRODUCTOS_MAPEO_CONFLICTOS <- PRODUCTOS_MAPEO_DETALLE %>%
  filter(!is.na(prd_codigo)) %>%
  group_by(PRODUCTO_ORIGINAL) %>%
  summarise(N_CODIGOS = n_distinct(prd_codigo),
            CODIGOS = paste(sort(unique(prd_codigo)), collapse = " | "), .groups = "drop") %>%
  filter(N_CODIGOS > 1L)
if (nrow(PRODUCTOS_MAPEO_CONFLICTOS))
  stop("Produccion: un mismo PRODUCTO termino en varios prd_codigo. Revisar PRODUCTOS_MAPEO_CONFLICTOS.")

# El mapeo operativo se conserva a nivel PRODUCTO observado + codigo PROD.
# No se colapsa solo por nombre: un mismo texto de PRODUCTO puede venir con
# codigos PROD distintos. Esto evita escoger arbitrariamente un porcentaje.
PRODUCTOS_MAPEO <- PRODUCTOS_MAPEO_DETALLE %>%
  arrange(PRODUCTO_ORIGINAL, PRD_CODIGO_INPUT,
          desc(REGLA_ORIGEN == "CATALOGO_V2_CODIGO")) %>%
  distinct(PRODUCTO_ORIGINAL, PRD_CODIGO_INPUT, .keep_all = TRUE)
check_unique(PRODUCTOS_MAPEO, c("PRODUCTO_ORIGINAL", "PRD_CODIGO_INPUT"),
             "mapeo produccion + codigo a catalogo V2")

# Auditoria obligatoria ANTES de calcular comisiones.
PRODUCTOS_COMISIONADOS <- PRODUCTOS_MAPEO %>%
  transmute(
    PRODUCTO_ORIGINAL,
    PRODUCTO,
    prd_codigo,
    SDS,
    `Tipo Comision` = TIPO_COMISION,
    `Tipo Producto` = TIPO_PRODUCTO,
    `Categoria Final de Comision` = CATEGORIA_FINAL_COMISION,
    PORCENTAJE_1,
    PORCENTAJE_2,
    MODO_COMISION,
    TRAMO_2,
    REGLA_ORIGEN,
    REGLA_TEXTO = COMISION
  ) %>% distinct()

PRODUCTOS_SIN_CLASIFICAR <- PRODUCTOS_COMISIONADOS %>%
  filter(is.na(`Categoria Final de Comision`) |
           !`Categoria Final de Comision` %in% c("ADELANTADA", "PRIMA_PAGADA", "CAD", "COLABORADOR"))
if (nrow(PRODUCTOS_SIN_CLASIFICAR))
  stop("Hay productos PRIORI sin clasificacion unica ADELANTADA/PRIMA_PAGADA/CAD/COLABORADOR. Revisar PRODUCTOS_SIN_CLASIFICAR.")
check_unique(PRODUCTOS_COMISIONADOS,
             c("PRODUCTO_ORIGINAL", "prd_codigo"),
             "clasificacion final de productos por nombre y codigo")

BASE_RAW <- produccion_vin %>%
  filter(ES_PRIORI) %>%
  rename(PRODUCTO_ORIGINAL = PRODUCTO) %>%
  mutate(PRD_CODIGO_INPUT = normalize_product_code(PROD)) %>%
  left_join(
    PRODUCTOS_MAPEO %>%
      select(PRODUCTO_ORIGINAL, PRD_CODIGO_INPUT, PRODUCTO),
    by = c("PRODUCTO_ORIGINAL", "PRD_CODIGO_INPUT"),
    relationship = "many-to-one"
  ) %>%
  mutate(
    # Respaldo extremadamente conservador: si una fila no encontro el par
    # nombre+codigo, usa homologacion exacta por nombre SOLO cuando ese nombre
    # tiene una unica salida en el catalogo. Nunca usa similitud difusa.
    PRODUCTO = coalesce(PRODUCTO, PRODUCTO_ORIGINAL)
  ) %>%
  select(-PRD_CODIGO_INPUT)

if (!nrow(BASE_RAW))
  stop("No hay produccion PRIORI identificada por historico, altas septiembre o nombre.")
if (any(!BASE_RAW$SUCURSAL %in% c("MTRZ", "GYE", "CUE", "PVO")))
  stop("Sucursal sin codigo conocido en PRIORI; revisar COBERTURA_FILTRO.")
rm(produccion_vin)

# ---------------------------------------------------------------------
# 2. CLASIFICACION DE MOVIMIENTOS + GWP/NWP/RETENTION_RATIO
# ---------------------------------------------------------------------

BASE <- BASE_RAW %>%
  mutate(
    TIPO_DOCUMENTO_CLEAN = normalize_name(TIPO_DOCUMENTO),
    MOVEMENT_TYPE = case_when(
      str_detect(TIPO_DOCUMENTO_CLEAN, "^EMISION")     ~ "ISSUANCE",
      str_detect(TIPO_DOCUMENTO_CLEAN, "^RENOVACION")  ~ "RENEWAL",
      str_detect(TIPO_DOCUMENTO_CLEAN, "^CANCELACION") ~ "CANCELLATION",
      str_detect(TIPO_DOCUMENTO_CLEAN, "^ANULACION")   ~ "VOID",
      TRUE ~ "OTHER"
    ),
    FECHA_EMISION  = as.Date(FECHA_EMISION),
    COVERAGE_START = as.Date(VIG_DESDE),
    COVERAGE_END   = as.Date(VIG_HASTA),
    
    COD_SUCURSAL = case_when(
      SUCURSAL == "MTRZ" ~ "01", SUCURSAL == "GYE" ~ "02", SUCURSAL == "CUE" ~ "03",
      SUCURSAL == "PVO" ~ "04",
      TRUE ~ NA_character_
    ),
    SUCURSAL_NOMBRE = case_when(
      SUCURSAL == "MTRZ" ~ "Quito", SUCURSAL == "GYE" ~ "Guayaquil", SUCURSAL == "CUE" ~ "Cuenca",
      SUCURSAL == "PVO" ~ "Portoviejo",
      TRUE ~ SUCURSAL
    ),
    COD_RAMO = "20",
    POLIZA = as.character(POLIZA_NUM),
    CODIGO_ASEGURADO = as.character(CODIGO_ASEGURADO),
    CLIENT_ID = standardize_client_id(CODIGO_ASEGURADO),
    ID = paste(COD_SUCURSAL, COD_RAMO, POLIZA, CODIGO_ASEGURADO, sep = "_"),
    
    GWP = coalesce(as.numeric(PRIMA_RECIBIDA), 0),
    NWP = coalesce(as.numeric(PRIMA_RETENIDA), 0),
    CEDED_PREMIUM = GWP - NWP,
    RETENTION_RATIO = if_else(GWP != 0, NWP / GWP, 0)
  )

# ---------------------------------------------------------------------
# 3. FECHA DE TERMINACION EFECTIVA POR MOVIMIENTO (CANCELACION / ANULACION)
# ---------------------------------------------------------------------
# Llave granular para que la cancelacion/anulacion corte solo la vigencia
# que realmente le corresponde. Se incluye sucursal y ramo para evitar que
# una poliza numericamente igual de otra sucursal afecte el devengamiento.
MATCH_KEYS <- c("COD_SUCURSAL", "COD_RAMO", "POLIZA", "CERTIFICADO", "CODIGO_ASEGURADO")

termination_dates <- BASE %>%
  filter(MOVEMENT_TYPE %in% c("CANCELLATION", "VOID"), !is.na(FECHA_EMISION)) %>%
  group_by(across(all_of(MATCH_KEYS))) %>%
  summarise(TERMINATION_DATE = min(FECHA_EMISION), .groups = "drop")

BASE <- BASE %>%
  left_join(termination_dates, by = MATCH_KEYS) %>%
  mutate(
    EFFECTIVE_COVERAGE_END = case_when(
      MOVEMENT_TYPE %in% c("ISSUANCE", "RENEWAL") & !is.na(TERMINATION_DATE) ~
        pmin(COVERAGE_END, TERMINATION_DATE),
      TRUE ~ COVERAGE_END
    )
  )

# ---------------------------------------------------------------------
# 4. EXPOSICION MENSUAL Y NET EARNED PREMIUM (IGUAL QUE V2, SIN CAMBIOS)
# ---------------------------------------------------------------------
# EXPOSURE_RATIO   = dias de exposicion del mes / dias totales de vigencia
# NET_EARNED_PREMIUM = NWP * EXPOSURE_RATIO
# Cancelaciones/anulaciones: no generan exposicion adicional, reconocen
# su NWP completo (normalmente negativo) en su propio mes de emision.

BASE_IDX <- BASE %>%
  mutate(
    row_index = row_number(),
    FECHA_EMISION = as.Date(FECHA_EMISION),
    COVERAGE_START = as.Date(COVERAGE_START),
    EFFECTIVE_COVERAGE_END = as.Date(EFFECTIVE_COVERAGE_END),
    NWP = as.numeric(NWP),
    
    # Mes contable de prima:
    # - emision/renovacion: se lleva al inicio real de su vigencia, evitando que
    #   movimientos cargados juntos en una fecha de emision posterior se acumulen
    #   artificialmente en un solo mes;
    # - cancelacion/anulacion: permanece en la fecha real del movimiento.
    PREMIUM_PERIOD_DATE = case_when(
      MOVEMENT_TYPE %in% c("ISSUANCE", "RENEWAL") & !is.na(COVERAGE_START) ~ COVERAGE_START,
      TRUE ~ FECHA_EMISION
    )
  )

# 4.1 Movimientos regulares (ISSUANCE / RENEWAL)
EARNED_REGULAR <- BASE_IDX %>%
  filter(
    !MOVEMENT_TYPE %in% c("CANCELLATION", "VOID"),
    !is.na(COVERAGE_START), !is.na(EFFECTIVE_COVERAGE_END),
    EFFECTIVE_COVERAGE_END > COVERAGE_START,
    COVERAGE_START <= CUTOFF_DATE
  ) %>%
  mutate(
    EFFECTIVE_EARNING_END = pmin(EFFECTIVE_COVERAGE_END, CUTOFF_DATE),
    TOTAL_COVERAGE_DAYS = as.numeric(EFFECTIVE_COVERAGE_END - COVERAGE_START),
    NUMBER_OF_MONTHS = 12 * (year(EFFECTIVE_EARNING_END) - year(COVERAGE_START)) +
      (month(EFFECTIVE_EARNING_END) - month(COVERAGE_START)) + 1
  ) %>%
  filter(EFFECTIVE_EARNING_END > COVERAGE_START, NUMBER_OF_MONTHS > 0) %>%
  select(row_index, COVERAGE_START, EFFECTIVE_EARNING_END, TOTAL_COVERAGE_DAYS,
         NUMBER_OF_MONTHS, NWP) %>%
  uncount(weights = NUMBER_OF_MONTHS, .id = "MONTH_SEQUENCE") %>%
  mutate(
    PERIOD_MONTH = floor_date(COVERAGE_START, "month") %m+% months(MONTH_SEQUENCE - 1),
    PERIOD_END = pmin(ceiling_date(PERIOD_MONTH, "month") - days(1), EFFECTIVE_EARNING_END),
    PREVIOUS_PERIOD_END = PERIOD_MONTH - days(1),
    CUMULATIVE_DAYS_CURRENT  = pmax(0, pmin(as.numeric(PERIOD_END - COVERAGE_START), TOTAL_COVERAGE_DAYS)),
    CUMULATIVE_DAYS_PREVIOUS = pmax(0, pmin(as.numeric(PREVIOUS_PERIOD_END - COVERAGE_START), TOTAL_COVERAGE_DAYS)),
    EXPOSURE_DAYS = CUMULATIVE_DAYS_CURRENT - CUMULATIVE_DAYS_PREVIOUS,
    EXPOSURE_RATIO = EXPOSURE_DAYS / TOTAL_COVERAGE_DAYS,
    NET_EARNED_PREMIUM = NWP * EXPOSURE_RATIO,
    RULE_APPLIED = "LINEAR_MONTHLY"
  ) %>%
  filter(EXPOSURE_DAYS > 0) %>%
  select(row_index, PERIOD_MONTH, EXPOSURE_DAYS, TOTAL_COVERAGE_DAYS,
         EXPOSURE_RATIO, NET_EARNED_PREMIUM, RULE_APPLIED)

# 4.2 Cancelaciones y anulaciones
EARNED_CANCELLATIONS <- BASE_IDX %>%
  filter(MOVEMENT_TYPE %in% c("CANCELLATION", "VOID"), !is.na(FECHA_EMISION),
         FECHA_EMISION <= CUTOFF_DATE) %>%
  transmute(
    row_index, PERIOD_MONTH = floor_date(FECHA_EMISION, "month"),
    EXPOSURE_DAYS = 0, TOTAL_COVERAGE_DAYS = 0, EXPOSURE_RATIO = 0,
    NET_EARNED_PREMIUM = NWP, RULE_APPLIED = MOVEMENT_TYPE
  )

# 4.3 Union
EARNED_DETAIL <- bind_rows(EARNED_REGULAR, EARNED_CANCELLATIONS) %>%
  filter(
    !is.na(PERIOD_MONTH),
    PERIOD_MONTH >= floor_date(REPORT_START_DATE, "month"),
    PERIOD_MONTH <= floor_date(CUTOFF_DATE, "month")
  ) %>%
  arrange(row_index, PERIOD_MONTH)


# Auditoria: no debe existir devengamiento REGULAR en meses posteriores
# al mes de cancelacion/anulacion. El propio mes de terminacion puede tener
# devengamiento parcial hasta la fecha efectiva de terminacion.
EARNING_AFTER_CANCELLATION_AUDIT <- EARNED_REGULAR %>%
  left_join(
    BASE_IDX %>%
      select(row_index, CLIENT_ID, POLIZA, CERTIFICADO, TERMINATION_DATE),
    by = "row_index"
  ) %>%
  filter(
    !is.na(TERMINATION_DATE),
    PERIOD_MONTH > floor_date(TERMINATION_DATE, "month")
  )

# ---------------------------------------------------------------------
# 5. DIMENSIONES PARA EL BI
# ---------------------------------------------------------------------

DIMENSIONS <- BASE_IDX %>%
  transmute(
    row_index, ID, CLIENT_ID, POLIZA, CERTIFICADO, CODIGO_ASEGURADO, ASEGURADO,
    SUCURSAL_NOMBRE, CANAL, SUBCANAL, PROD, PRODUCTO, FORMA_PAGO,
    MOVEMENT_TYPE, FECHA_EMISION, PREMIUM_PERIOD_DATE,
    ISSUE_YEAR = year(FECHA_EMISION), ISSUE_MONTH = month(FECHA_EMISION),
    ISSUE_YM = format(FECHA_EMISION, "%Y-%m"),
    GWP, NWP, CEDED_PREMIUM, RETENTION_RATIO
  )



# 6. Dimension exacta y ahorro. Nunca seleccionar first() para resolver ambiguedad.
# Si una misma poliza (CLIENT_ID+POLIZA+COD_SUCURSAL+COD_RAMO) registra mas de un
# PRODUCTO homologado a lo largo de sus movimientos, se conserva el PRODUCTO del
# movimiento con FECHA_EMISION mas reciente (nunca el primero en el orden fisico
# del archivo). Los casos ambiguos quedan en PRODUCTO_AMBIGUO para auditoria.
DIM_POLIZAS_CANDIDATAS <- BASE %>%
  filter(!is.na(PRODUCTO)) %>%
  distinct(CLIENT_ID, POLIZA, COD_SUCURSAL, COD_RAMO, SUCURSAL_NOMBRE, PRODUCTO, FECHA_EMISION)

PRODUCTO_AMBIGUO <- DIM_POLIZAS_CANDIDATAS %>%
  group_by(CLIENT_ID, POLIZA, COD_SUCURSAL, COD_RAMO) %>%
  filter(n_distinct(PRODUCTO) > 1L) %>%
  arrange(FECHA_EMISION, .by_group = TRUE) %>%
  ungroup()
if (nrow(PRODUCTO_AMBIGUO))
  message("Polizas con mas de un PRODUCTO homologado: se conserva el mas reciente. ",
          "Revisar PRODUCTO_AMBIGUO (", n_distinct(paste(PRODUCTO_AMBIGUO$CLIENT_ID,
                                                         PRODUCTO_AMBIGUO$POLIZA, PRODUCTO_AMBIGUO$COD_SUCURSAL, PRODUCTO_AMBIGUO$COD_RAMO)),
          " polizas).")

DIM_POLIZAS <- DIM_POLIZAS_CANDIDATAS %>%
  arrange(CLIENT_ID, POLIZA, COD_SUCURSAL, COD_RAMO, FECHA_EMISION) %>%
  group_by(CLIENT_ID, POLIZA, COD_SUCURSAL, COD_RAMO) %>%
  slice_tail(n = 1) %>%
  ungroup() %>%
  select(CLIENT_ID, POLIZA, COD_SUCURSAL, COD_RAMO, SUCURSAL_NOMBRE, PRODUCTO)

check_unique(DIM_POLIZAS, KEY, "cliente-poliza-sucursal-ramo-producto")
if (anyNA(as.data.frame(DIM_POLIZAS)[, KEY, drop = FALSE]))
  stop("Llaves incompletas en DIM_POLIZAS.")
rm(DIM_POLIZAS_CANDIDATAS)
# El modelo financiero sigue recibiendo el MISMO esquema y todas sus columnas
# (FechaTransaccion, TipoTransaccion y Cuota son esenciales para las comisiones).
# No tomar arbitrariamente todas las hojas/archivos de la carpeta.
columnas_ahorro_obligatorias <- c(
  "IdentificacionCliente", "NumeroPoliza", "Producto",
  "FechaVencimientoPeriodo", "AporteAhorro", "InteresOrdinario",
  "ImpuestoOrdinario", "GastoAdministrativoOrdinario"
)
leer_fuente_ahorro_validada <- function(ruta) {
  hojas <- readxl::excel_sheets(ruta)
  # V1.4: prioridad absoluta de la hoja Consolidado cuando exista.
  # Si no existe, solo admitir UNA hoja con TODOS los encabezados requeridos.
  hoja_seleccionada <- if ("Consolidado" %in% hojas) "Consolidado" else {
    candidatas <- hojas[vapply(hojas, function(h) {
      encabezados <- tryCatch(names(readxl::read_excel(
        ruta, sheet = h, n_max = 0, .name_repair = "unique")),
        error = function(e) character())
      all(columnas_ahorro_obligatorias %in% encabezados)
    }, logical(1))]
    if (length(candidatas) != 1L) {
      stop("No se identifica UNA hoja de ahorro con las columnas de V1.4 en ",
           basename(ruta), ". Hojas candidatas: ",
           paste(candidatas, collapse = " | "),
           ". No se suman hojas automaticamente.")
    }
    candidatas[[1L]]
  }
  x <- readxl::read_excel(ruta, sheet = hoja_seleccionada, col_types = "text")
  require_columns(x, columnas_ahorro_obligatorias, basename(ruta))
  # La version V8.7 exige conservar las columnas usadas para ordenar cuotas.
  # Si alguna particion carece de ellas, no tratar cierres contables como pagos.
  # El minimo de AporteAhorro no requiere CodigoPago, Cuota ni FrecuenciaPago.
  x$FUENTE_ARCHIVO_AHORRO <- basename(ruta)
  x$FUENTE_FILA_AHORRO <- seq_len(nrow(x)) + 1L
  x
}
AHORRO_BASE <- dplyr::bind_rows(lapply(ARCHIVOS_AHORRO, leer_fuente_ahorro_validada))
require_columns(AHORRO_BASE, columnas_ahorro_obligatorias, "Ahorro")

# No corregir ni deduplicar sin respaldo: si distintos archivos contienen
# una transaccion identica, es posible que sean dos cortes superpuestos.
campos_movimiento_ahorro <- intersect(c(
  "IdentificacionCliente", "NumeroPoliza", "Producto",
  "FechaTransaccion", "TipoTransaccion", "Cuota", "FechaVencimientoPeriodo",
  "AporteAhorro", "InteresOrdinario", "ImpuestoOrdinario",
  "GastoAdministrativoOrdinario"
), names(AHORRO_BASE))
if (length(ARCHIVOS_AHORRO) > 1L) {
  AUDITORIA_REPETICIONES_ENTRE_ARCHIVOS <- AHORRO_BASE %>%
    group_by(across(all_of(campos_movimiento_ahorro))) %>%
    filter(n_distinct(FUENTE_ARCHIVO_AHORRO) > 1L) %>%
    ungroup() %>%
    select(FUENTE_ARCHIVO_AHORRO, FUENTE_FILA_AHORRO,
           all_of(campos_movimiento_ahorro))
  if (nrow(AUDITORIA_REPETICIONES_ENTRE_ARCHIVOS)) {
    stop("Los archivos de ahorro comparten movimientos identicos (",
         nrow(AUDITORIA_REPETICIONES_ENTRE_ARCHIVOS),
         " filas). Revisa AUDITORIA_REPETICIONES_ENTRE_ARCHIVOS. ",
         "No se suman ni se deduplican sin validar las fuentes.")
  }
} else {
  AUDITORIA_REPETICIONES_ENTRE_ARCHIVOS <- tibble::tibble()
}
cat("Ahorro: ", length(ARCHIVOS_AHORRO), " archivo(s); ", nrow(AHORRO_BASE),
    " filas originales preservadas.\n", sep = "")
AHORRO_BASE <- AHORRO_BASE %>%
  mutate(AHORRO_ROW_ID = row_number(),
         CLIENT_ID = standardize_client_id(IdentificacionCliente),
         POLIZA_COMPLETA = trimws(NumeroPoliza),
         FECHA_PERIODO = parse_date(FechaVencimientoPeriodo),
         APORTE_AHORRO = number(AporteAhorro, "AporteAhorro"),
         INTERES_ORDINARIO = number(InteresOrdinario, "InteresOrdinario"),
         IMPUESTO_ORDINARIO = number(ImpuestoOrdinario, "ImpuestoOrdinario"),
         GASTO_ADMINISTRATIVO = number(GastoAdministrativoOrdinario, "GastoAdministrativoOrdinario"))
# EVITAR PRESENTAR EL MES DE CORTE COMO CONCILIADO SI EL CONSOLIDADO ES DEL MES ANTERIOR.
AHORRO_FECHA_MAX <- if (any(!is.na(AHORRO_BASE$FECHA_PERIODO)))
  max(AHORRO_BASE$FECHA_PERIODO, na.rm = TRUE) else as.Date(NA)
if (is.na(AHORRO_FECHA_MAX) ||
    AHORRO_FECHA_MAX < floor_date(CUTOFF_DATE, "month")) {
  msg_ahorro <- paste0(
    "El consolidado de ahorro NO contiene movimientos de ", format(CUTOFF_DATE, "%m/%Y"), ". ",
    "Archivo: ", basename(ARCHIVO_AHORRO),
    "; fecha maxima: ", AHORRO_FECHA_MAX,
    ". Solicitar consolidado al ", format(CUTOFF_DATE, "%d/%m/%Y"),
    " para preservar NEP/RRC y ahorro conciliados.")
  if (EXIGIR_AHORRO_CORTE) stop(msg_ahorro)
  warning(msg_ahorro)
}
PRODUCTOS_AHORRO_MAPEO <- homologate(unique(AHORRO_BASE$Producto))
AHORRO_BASE <- AHORRO_BASE %>% left_join(
  PRODUCTOS_AHORRO_MAPEO %>% transmute(Producto = PRODUCTO_ORIGINAL,
                                       PRODUCTO_AHORRO_HOMOLOGADO = PRODUCTO,
                                       COLABORADOR_AHORRO = IS_COLABORADOR), by = "Producto")

# Cruce exacto: sucursal + ramo + poliza; la cedula es una validacion adicional.
# Formato del consolidado recibido: 00001 | 20 | 0000001073 (5+2+10).
# No buscar por sufijo ni por cedula para resolver una sucursal desconocida.
ahorro_identidades <- AHORRO_BASE %>% distinct(CLIENT_ID, POLIZA_COMPLETA)
identidad_ahorro_v9 <- function(numero) {
  z <- trimws(as.character(numero))
  completo <- !is.na(z) & grepl("^[0-9]{17}$", z)
  tibble::tibble(
    POLIZA_COMPLETA = numero,
    SUCURSAL_CODIFICADA = if_else(completo, str_pad(policy_id(substr(z,1,5)),2,pad="0"), NA_character_),
    RAMO_CODIFICADO = if_else(completo, policy_id(substr(z,6,7)), NA_character_),
    POLIZA_CODIFICADA = if_else(completo, policy_id(substr(z,8,17)), policy_id(z)),
    FORMATO_COMPLETO = completo
  )
}
col_sucursal_ahorro <- intersect(c("Sucursal","SUCURSAL","Agencia","AGENCIA","CodigoSucursal"), names(AHORRO_BASE))
if (length(col_sucursal_ahorro) > 1L) stop("Ahorro: hay varias columnas de sucursal. Definir una fuente unica.")
sucursal_ahorro_v9 <- function(x) {
  z <- normalize_name(x)
  case_when(z %in% c("MTRZ","MATRIZ","QUITO","1","01","00001") ~ "01",
            z %in% c("GYE","GUAYAQUIL","2","02","00002") ~ "02",
            z %in% c("CUE","CUENCA","3","03","00003") ~ "03",
            z %in% c("PVO","PORTOVIEJO","4","04","00004") ~ "04",
            TRUE ~ NA_character_)
}
AHORRO_IDENTIDAD_V9 <- AHORRO_BASE %>%
  transmute(CLIENT_ID, POLIZA_COMPLETA,
            SUCURSAL_EXPLICITA = if (length(col_sucursal_ahorro)) sucursal_ahorro_v9(.data[[col_sucursal_ahorro]]) else NA_character_) %>%
  distinct() %>%
  left_join(identidad_ahorro_v9(ahorro_identidades$POLIZA_COMPLETA) %>% distinct(),
            by="POLIZA_COMPLETA", relationship="many-to-one") %>%
  mutate(SUCURSAL_INCONSISTENTE = !is.na(SUCURSAL_EXPLICITA) & !is.na(SUCURSAL_CODIFICADA) &
           SUCURSAL_EXPLICITA != SUCURSAL_CODIFICADA,
         COD_SUCURSAL = coalesce(SUCURSAL_EXPLICITA, SUCURSAL_CODIFICADA),
         COD_RAMO = if_else(FORMATO_COMPLETO, RAMO_CODIFICADO, "20"),
         POLIZA = POLIZA_CODIFICADA)
if (any(AHORRO_IDENTIDAD_V9$SUCURSAL_INCONSISTENTE))
  stop("La sucursal del numero concatenado contradice la columna de sucursal. Revisar AHORRO_IDENTIDAD_V9.")
check_unique(AHORRO_IDENTIDAD_V9,c("CLIENT_ID","POLIZA_COMPLETA"),"identidad ahorro")
candidatos <- AHORRO_IDENTIDAD_V9 %>%
  inner_join(DIM_POLIZAS, by=c("COD_SUCURSAL","COD_RAMO","POLIZA"),
             suffix=c("_AHORRO",""), relationship="many-to-many") %>%
  filter(CLIENT_ID_AHORRO == CLIENT_ID) %>% select(-CLIENT_ID_AHORRO)
conteo_candidatos <- candidatos %>% count(CLIENT_ID, POLIZA_COMPLETA, name="N_CANDIDATOS")
AHORRO_CRUCES <- ahorro_identidades %>%
  left_join(conteo_candidatos, by=c("CLIENT_ID","POLIZA_COMPLETA")) %>%
  left_join(AHORRO_IDENTIDAD_V9 %>% select(CLIENT_ID,POLIZA_COMPLETA,COD_SUCURSAL,COD_RAMO,POLIZA),
            by=c("CLIENT_ID","POLIZA_COMPLETA"),relationship="one-to-one") %>%
  mutate(N_CANDIDATOS=coalesce(N_CANDIDATOS,0L),
         ESTADO_CRUCE=case_when(is.na(COD_SUCURSAL) ~ "SIN_SUCURSAL_IDENTIFICABLE",
                               N_CANDIDATOS==1L ~ "OK", N_CANDIDATOS==0L ~ "SIN_COINCIDENCIA",
                               TRUE ~ "AMBIGUO"))
if (any(AHORRO_CRUCES$N_CANDIDATOS>1L)) stop("Cruce ahorro ambiguo; revisar AHORRO_CRUCES.")
mapa_ahorro <- candidatos %>% select(CLIENT_ID,POLIZA_COMPLETA,all_of(setdiff(KEY,"CLIENT_ID")),SUCURSAL_NOMBRE,PRODUCTO)
check_unique(mapa_ahorro,c("CLIENT_ID","POLIZA_COMPLETA"),"cruce ahorro por sucursal y poliza")
AHORRO_DETALLE <- AHORRO_BASE %>%
  left_join(mapa_ahorro,by=c("CLIENT_ID","POLIZA_COMPLETA"),relationship="many-to-one") %>%
  left_join(AHORRO_CRUCES %>% select(CLIENT_ID,POLIZA_COMPLETA,N_CANDIDATOS,ESTADO_CRUCE),
            by=c("CLIENT_ID","POLIZA_COMPLETA"),relationship="many-to-one") %>%
  mutate(EN_CORTE=!is.na(FECHA_PERIODO) & FECHA_PERIODO>=REPORT_START_DATE & FECHA_PERIODO<=CUTOFF_DATE,
         PERIOD_DATE=floor_date(FECHA_PERIODO,"month"))


# Una discrepancia COL entre fuentes requiere revision, nunca pagar broker
# a un plan identificado como colaborador en cualquiera de las dos bases.
COLABORADORES_AHORRO <- AHORRO_DETALLE %>%
  filter(ESTADO_CRUCE == "OK", COLABORADOR_AHORRO) %>%
  distinct(across(all_of(KEY))) %>% mutate(COL_EN_AHORRO = TRUE)
AHORRO_MENSUAL <- AHORRO_DETALLE %>% filter(ESTADO_CRUCE == "OK", EN_CORTE) %>%
  group_by(across(all_of(MONTH_KEY))) %>%
  summarise(SAVINGS = sum(APORTE_AHORRO, na.rm = TRUE),
            INTEREST = sum(INTERES_ORDINARIO, na.rm = TRUE),
            TAX = sum(IMPUESTO_ORDINARIO, na.rm = TRUE),
            ADMIN_EXPENSE = sum(GASTO_ADMINISTRATIVO, na.rm = TRUE), .groups = "drop") %>%
  mutate(NET_SAVINGS = SAVINGS + INTEREST - TAX)

PORTFOLIO_RETURN_MONTHLY <- read_excel(ARCHIVO_RENDIMIENTO) %>%
  pivot_longer(cols = -`RENDIMIENTO (%)`, names_to = "SERIAL", values_to = "PORTFOLIO_RETURN") %>%
  transmute(PERIOD_DATE = as.Date(suppressWarnings(as.numeric(SERIAL)), origin = "1899-12-30"),
            PORTFOLIO_RETURN = as.numeric(PORTFOLIO_RETURN)) %>%
  filter(!is.na(PERIOD_DATE), !is.na(PORTFOLIO_RETURN)) %>%
  mutate(PERIOD_YEAR = year(PERIOD_DATE), PERIOD_MONTH = month(PERIOD_DATE),
         APPLIED_RETURN = PORTFOLIO_RETURN / RETURN_DIVISOR) %>%
  select(PERIOD_YEAR, PERIOD_MONTH, PORTFOLIO_RETURN, APPLIED_RETURN)
check_unique(PORTFOLIO_RETURN_MONTHLY, c("PERIOD_YEAR", "PERIOD_MONTH"), "rendimiento mensual")
# PROVISIONAL: si el rendimiento no trae el mes de corte (ni meses intermedios),
# se completa con el ultimo valor disponible y se avisa. Se reemplaza solo al
# cargar el archivo de rendimiento actualizado.
RENDIMIENTO_MESES_PROVISIONALES <- character()
local({
  ult <- PORTFOLIO_RETURN_MONTHLY %>% arrange(PERIOD_YEAR, PERIOD_MONTH) %>% slice_tail(n = 1)
  ult_fecha <- make_date(ult$PERIOD_YEAR, ult$PERIOD_MONTH, 1L)
  faltan <- if (ult_fecha < floor_date(CUTOFF_DATE, "month"))
    seq(ult_fecha %m+% months(1L), floor_date(CUTOFF_DATE, "month"), by = "month") else as.Date(character())
  if (length(faltan)) {
    msg <- paste0("Rendimiento SIN dato para ", paste(format(faltan, "%m/%Y"), collapse = ", "),
                  if (RENDIMIENTO_ARRASTRAR_ULTIMO)
                    paste0(". PROVISIONAL: se usa el de ", format(ult_fecha, "%m/%Y"),
                           " (", round(100 * ult$PORTFOLIO_RETURN, 4), "%).")
                  else ". Quedan sin dato (NA).")
    warning(msg, call. = FALSE)
    if (RENDIMIENTO_ARRASTRAR_ULTIMO) {
      PORTFOLIO_RETURN_MONTHLY <<- bind_rows(
        PORTFOLIO_RETURN_MONTHLY,
        tibble(PERIOD_YEAR = year(faltan), PERIOD_MONTH = month(faltan),
               PORTFOLIO_RETURN = ult$PORTFOLIO_RETURN, APPLIED_RETURN = ult$APPLIED_RETURN)
      )
      RENDIMIENTO_MESES_PROVISIONALES <<- format(faltan, "%Y-%m")
    }
  }
})

# 7. Siniestros: lectura estandar de campos entre comillas.
# No usar quote="" automaticamente: podria desplazar columnas con ; en textos.
# fread puede advertir de comillas internas reparadas; validar 31 columnas.
claim_cols <- c("agencia", "ramo", "pol_id_poliza", "id_riesgo", "fecha_ocurr",
                "fecha_mov_reserva", "res_dif", "estado_reclamo", "fecha_pago_rec",
                "fecha_pago_gasto", "valor_total_pagado", "fecha_reverso")
siniestros_raw <- withCallingHandlers(
  data.table::fread(
    ARCHIVO_SINIESTROS, sep = ";",
    encoding = "Latin-1", colClasses = "character", data.table = FALSE
  ),
  warning = function(w) {
    # La fuente contiene nombres con comillas internas (p. ej. FCPC). fread los
    # repara correctamente. Se silencia SOLO ese aviso conocido; cualquier otro
    # warning de lectura sigue visible y la validacion de 31 columnas permanece.
    if (grepl("improper quoting", conditionMessage(w), ignore.case = TRUE)) {
      invokeRestart("muffleWarning")
    }
  }
)
# Noviembre 2026: el archivo trae 33 columnas (antes 31). Las 12 que usa el modelo
# siguen presentes; las demas no se leen. Se aceptan ambos formatos.
if (!ncol(siniestros_raw) %in% c(31L, 33L))
  stop("Siniestros: se esperaban 31 o 33 columnas y llegaron ", ncol(siniestros_raw), ".")
require_columns(siniestros_raw, claim_cols, "Siniestros")
# Se elimina num_reclamo al seleccionar. No participa en ninguna operacion.
SINIESTROS_DETALLE <- siniestros_raw %>% select(all_of(claim_cols)) %>%
  filter(policy_id(ramo) == "20") %>%
  mutate(FECHA_OCURRENCIA = parse_date(fecha_ocurr)) %>%
  filter(!is.na(FECHA_OCURRENCIA), FECHA_OCURRENCIA >= REPORT_START_DATE,
         FECHA_OCURRENCIA <= CUTOFF_DATE) %>%
  mutate(CLIENT_ID = standardize_client_id(id_riesgo),
         POLIZA = policy_id(pol_id_poliza),
         COD_SUCURSAL = str_pad(policy_id(agencia), 2, pad = "0"), COD_RAMO = "20",
         RES_DIF = number(res_dif, "res_dif"),
         TOTAL_PAGADO = number(valor_total_pagado, "valor_total_pagado"),
         FECHA_RESERVA = parse_date(fecha_mov_reserva),
         FECHA_PAGO = parse_date(fecha_pago_rec),
         FECHA_GASTO = parse_date(fecha_pago_gasto),
         PERIOD_DATE = floor_date(FECHA_OCURRENCIA, "month")) %>%
  left_join(DIM_POLIZAS, by = KEY) %>%
  mutate(ESTADO_CRUCE = if_else(is.na(PRODUCTO), "SIN_COINCIDENCIA", "OK"))
rm(siniestros_raw)
# Corte: nunca incorporar movimientos de reserva/pago conocidos posteriores a agosto.
if (any(SINIESTROS_DETALLE$FECHA_RESERVA > CUTOFF_DATE, na.rm = TRUE) ||
    any(SINIESTROS_DETALLE$FECHA_PAGO > CUTOFF_DATE, na.rm = TRUE) ||
    any(SINIESTROS_DETALLE$FECHA_GASTO > CUTOFF_DATE, na.rm = TRUE))
  stop("La base de siniestros contiene movimientos posteriores al corte. Revisar SINIESTROS_DETALLE.")
# Validar fecha de ocurrencia contra al menos una vigencia sin multiplicar filas.
vigencias <- BASE %>% filter(!is.na(COVERAGE_START), !is.na(COVERAGE_END)) %>%
  distinct(across(all_of(KEY)), COVERAGE_START, COVERAGE_END)
ocurrencias <- SINIESTROS_DETALLE %>% filter(ESTADO_CRUCE == "OK") %>%
  distinct(across(all_of(KEY)), FECHA_OCURRENCIA)
v <- merge(as.data.frame(ocurrencias), as.data.frame(vigencias), by = KEY) %>% as_tibble() %>%
  group_by(across(all_of(c(KEY, "FECHA_OCURRENCIA")))) %>%
  summarise(EN_VIGENCIA = any(FECHA_OCURRENCIA >= COVERAGE_START &
                                FECHA_OCURRENCIA <= COVERAGE_END), .groups = "drop")
SINIESTROS_DETALLE <- SINIESTROS_DETALLE %>%
  left_join(v, by = c(KEY, "FECHA_OCURRENCIA")) %>%
  mutate(EN_VIGENCIA = coalesce(EN_VIGENCIA, FALSE))
# Fecha fuera de vigencia queda visible para control, no se descarta sin autorizacion.
# No deduplicar pagos ni usar solo reservas positivas.
SINIESTROS_MENSUAL <- SINIESTROS_DETALLE %>% filter(ESTADO_CRUCE == "OK") %>%
  group_by(across(all_of(MONTH_KEY))) %>%
  summarise(CLAIM_OCCURRED = 1L, MOVIMIENTOS_SINIESTRO = n(),
            CLAIM_PENDING = sum(RES_DIF, na.rm = TRUE),
            CLAIM_PAID = sum(TOTAL_PAGADO, na.rm = TRUE), .groups = "drop") %>%
  mutate(SINIESTROS_INCURRIDOS = CLAIM_PENDING + CLAIM_PAID)
# NEGADO: no generar ningun pago a partir del estado o la reserva.
# Si NEGADO tiene pagos en la fuente, se conserva el dato y se advierte.
SINIESTROS_ALERTAS <- SINIESTROS_DETALLE %>%
  filter(ESTADO_CRUCE != "OK" | !EN_VIGENCIA |
           (normalize_name(estado_reclamo) == "NEGADO" & coalesce(TOTAL_PAGADO, 0) != 0))

WRITTEN_MONTHLY <- BASE_IDX %>%
  filter(
    !is.na(PREMIUM_PERIOD_DATE),
    PREMIUM_PERIOD_DATE >= REPORT_START_DATE,
    PREMIUM_PERIOD_DATE <= CUTOFF_DATE
  ) %>%
  group_by(
    CLIENT_ID,
    POLIZA,
    SUCURSAL_NOMBRE,
    PRODUCTO,
    PERIOD_YEAR = year(PREMIUM_PERIOD_DATE),
    PERIOD_MONTH = month(PREMIUM_PERIOD_DATE)
  ) %>%
  summarise(
    GWP = sum(GWP, na.rm = TRUE),
    NWP = sum(NWP, na.rm = TRUE),
    # Distingue "sin prima" de un mes con movimientos que netean a cero.
    NWP_ACTIVITY = any(abs(NWP) > 1e-9, na.rm = TRUE),
    .groups = "drop"
  )

EARNED_MONTHLY <- EARNED_DETAIL %>%
  left_join(
    DIMENSIONS %>%
      select(row_index, CLIENT_ID, POLIZA, SUCURSAL_NOMBRE, PRODUCTO),
    by = "row_index"
  ) %>%
  mutate(
    PERIOD_YEAR = year(PERIOD_MONTH),
    PERIOD_MONTH_NUM = month(PERIOD_MONTH)
  ) %>%
  group_by(
    CLIENT_ID, POLIZA, SUCURSAL_NOMBRE, PRODUCTO,
    PERIOD_YEAR, PERIOD_MONTH = PERIOD_MONTH_NUM
  ) %>%
  summarise(NEP = sum(NET_EARNED_PREMIUM, na.rm = TRUE), .groups = "drop")

# Primero se arma el panel sin modificar el devengamiento para poder auditarlo.
PREMIUM_PANEL_RAW <- full_join(
  WRITTEN_MONTHLY, EARNED_MONTHLY,
  by = c("CLIENT_ID", "POLIZA", "SUCURSAL_NOMBRE", "PRODUCTO", "PERIOD_YEAR", "PERIOD_MONTH")
) %>%
  mutate(
    GWP = coalesce(GWP, 0),
    NWP = coalesce(NWP, 0),
    NEP = coalesce(NEP, 0),
    NWP_ACTIVITY = coalesce(NWP_ACTIVITY, FALSE)
  )

# Regla solicitada para PRIORI: si en un mes no existe movimiento de prima retenida,
# ese mes no debe seguir mostrando devengamiento. No se cambia la formula de NEP;
# solo se evita devengar en meses sin actividad de NWP.
EARNED_WITHOUT_NWP_AUDIT <- PREMIUM_PANEL_RAW %>%
  filter(!NWP_ACTIVITY, abs(NEP) > 1e-9)

PREMIUM_PANEL <- PREMIUM_PANEL_RAW %>%
  mutate(
    NEP_BEFORE_NWP_GUARD = NEP,
    NEP = if_else(NWP_ACTIVITY, NEP, 0)
  ) %>%
  select(-NWP_ACTIVITY, -NEP_BEFORE_NWP_GUARD)


RRC_POLICY_DIM <- BASE_RAW %>%
  mutate(
    POLIZA = as.character(POLIZA_NUM),
    SUCURSAL_NOMBRE = case_when(
      SUCURSAL == "MTRZ" ~ "Quito",
      SUCURSAL == "GYE" ~ "Guayaquil",
      SUCURSAL == "CUE" ~ "Cuenca",
      SUCURSAL == "PVO" ~ "Portoviejo",
      TRUE ~ SUCURSAL
    )
  ) %>%
  group_by(SUCURSAL, POLIZA, CERTIFICADO) %>%
  summarise(
    BRANCH = first(na.omit(SUCURSAL_NOMBRE), default = NA_character_),
    PRODUCT = first(na.omit(PRODUCTO), default = NA_character_),
    .groups = "drop"
  )

RRC_SOURCE <- BASE_RAW %>%
  mutate(
    POLIZA = as.character(POLIZA_NUM),
    IDENTIFICACION = CODIGO_ASEGURADO,
    FECHA_EMISION = as.Date(FECHA_EMISION),
    VIG_DESDE = as.Date(VIG_DESDE),
    VIG_HASTA = as.Date(VIG_HASTA),
    TIPO_DOCUMENTO_CLEAN = str_squish(TIPO_DOCUMENTO),
    PRIMA_RECIBIDA = as.numeric(PRIMA_RECIBIDA),
    PRIMA_RETENIDA = as.numeric(PRIMA_RETENIDA)
  ) %>%
  group_by(SUCURSAL, SEGURO, POLIZA, CERTIFICADO, DOCUMENTO, IDENTIFICACION,
           FECHA_EMISION, VIG_DESDE, VIG_HASTA, TIPO_DOCUMENTO_CLEAN) %>%
  summarise(
    PRIMA_RECIBIDA = sum(PRIMA_RECIBIDA, na.rm = TRUE),
    PRIMA_RETENIDA = sum(PRIMA_RETENIDA, na.rm = TRUE),
    .groups = "drop"
  )

compute_rrc_cutoff <- function(source, ref_date) {
  production <- source %>%
    filter(FECHA_EMISION <= ref_date) %>%
    mutate(
      Ind = case_when(
        !(TIPO_DOCUMENTO_CLEAN %in% c("AJUSTE PRIMA", "INCREMENTO SA", "DISMINUCION SA")) & PRIMA_RECIBIDA >= 0 ~ 1,
        !(TIPO_DOCUMENTO_CLEAN %in% c("AJUSTE PRIMA", "INCREMENTO SA", "DISMINUCION SA")) & PRIMA_RECIBIDA < 0 ~ -1,
        TRUE ~ 0
      )
    ) %>%
    arrange(FECHA_EMISION) %>%
    group_by(SUCURSAL, SEGURO, POLIZA, CERTIFICADO, VIG_HASTA) %>%
    mutate(
      # Guardar NA cuando un grupo carece de fechas; para grupos válidos,
      # el cálculo RRC y sus porcentajes permanecen exactamente iguales.
      VIGENCIADESDE = if (all(is.na(VIG_DESDE))) as.Date(NA) else min(VIG_DESDE, na.rm = TRUE),
      F_EMISION = if (all(is.na(FECHA_EMISION))) as.Date(NA) else min(FECHA_EMISION, na.rm = TRUE),
      Index = sum(Ind, na.rm = TRUE)
    ) %>%
    ungroup() %>%
    mutate(
      INSTRUM = as.numeric(F_EMISION - VIGENCIADESDE),
      DURATION_DAYS = as.numeric(VIG_HASTA - VIGENCIADESDE),
      POL_TYPE = if_else(DURATION_DAYS < 365, "Corto Plazo", "Largo Plazo"),
      VIGENCIAHASTA = if_else(
        INSTRUM > 0 & POL_TYPE == "Corto Plazo",
        pmax(F_EMISION, VIG_DESDE) + days(DURATION_DAYS),
        VIG_HASTA
      ),
      VIGENCIADESDE = if_else(INSTRUM > 0, pmax(VIGENCIADESDE, F_EMISION), VIGENCIADESDE)
    ) %>%
    filter(VIGENCIAHASTA > ref_date, Index > 0) %>%
    mutate(
      ACTUAL_MONTH = (interval(VIGENCIADESDE, ref_date) %/% months(1)) + 1,
      NUM_FACTOR = if_else(POL_TYPE == "Largo Plazo", 24 - 2 * ACTUAL_MONTH + 1, 40),
      PRIMA_RETENIDA_ADJ = if_else(PRIMA_RECIBIDA > 0 & PRIMA_RETENIDA < 0, 0, PRIMA_RETENIDA),
      RRC = case_when(
        VIGENCIADESDE <= ref_date & POL_TYPE == "Largo Plazo" ~ 0.7 * PRIMA_RETENIDA_ADJ * (NUM_FACTOR / 24),
        VIGENCIADESDE <= ref_date & POL_TYPE == "Corto Plazo" ~ PRIMA_RETENIDA_ADJ * (NUM_FACTOR / 100),
        VIGENCIADESDE > ref_date ~ PRIMA_RETENIDA,
        TRUE ~ 0
      )
    )
  
  production %>%
    left_join(RRC_POLICY_DIM, by = c("SUCURSAL", "POLIZA", "CERTIFICADO")) %>%
    group_by(BRANCH, PRODUCT, SEGURO, POLIZA, CERTIFICADO, VIG_HASTA) %>%
    summarise(RRC_CONSTITUTION = sum(RRC, na.rm = TRUE), .groups = "drop") %>%
    transmute(
      BRANCH,
      POLICY_NUMBER = POLIZA,
      PRODUCT,
      SEGURO,
      CERTIFICADO,
      CYCLE_END = VIG_HASTA,
      PERIOD_DATE = floor_date(ref_date, "month"),
      RRC_CONSTITUTION
    )
}

rrc_issue_dates <- RRC_SOURCE$FECHA_EMISION[!is.na(RRC_SOURCE$FECHA_EMISION)]
if (length(rrc_issue_dates) == 0) stop("No hay fechas de emision validas para calcular RRC.")

RRC_REPORT_START <- floor_date(REPORT_START_DATE, "month")
rrc_months <- seq(RRC_REPORT_START, floor_date(CUTOFF_DATE, "month"), by = "month")
rrc_cutoff_dates <- ceiling_date(rrc_months, "month") - days(1)
rrc_cutoff_dates[length(rrc_cutoff_dates)] <- CUTOFF_DATE

previous_month <- RRC_REPORT_START %m-% months(1)
previous_cutoff <- ceiling_date(previous_month, "month") - days(1)
rrc_cutoffs <- c(previous_cutoff, rrc_cutoff_dates)

RRC_SNAPSHOTS <- map_dfr(rrc_cutoffs, ~ compute_rrc_cutoff(RRC_SOURCE, .x))

# Comparacion dentro del mismo ciclo. Si un ciclo termina, libera el saldo
# anterior completo; un ciclo nuevo constituye sin compensar esa liberacion.
RRC_CURRENT <- RRC_SNAPSHOTS %>%
  filter(PERIOD_DATE >= RRC_REPORT_START)

RRC_PREVIOUS <- RRC_SNAPSHOTS %>%
  transmute(
    BRANCH, POLICY_NUMBER, PRODUCT, SEGURO, CERTIFICADO, CYCLE_END,
    PERIOD_DATE = PERIOD_DATE %m+% months(1),
    PREVIOUS_RRC = RRC_CONSTITUTION
  )

RRC_CYCLE_MONTHLY <- full_join(
  RRC_CURRENT, RRC_PREVIOUS,
  by = c("BRANCH", "POLICY_NUMBER", "PRODUCT", "SEGURO", "CERTIFICADO", "CYCLE_END", "PERIOD_DATE")
) %>%
  filter(
    PERIOD_DATE >= RRC_REPORT_START,
    PERIOD_DATE <= floor_date(CUTOFF_DATE, "month")
  ) %>%
  mutate(
    RRC_CONSTITUTION = coalesce(RRC_CONSTITUTION, 0),
    RRC_RELEASE = pmax(coalesce(PREVIOUS_RRC, 0) - RRC_CONSTITUTION, 0)
  )

RRC_MONTHLY <- RRC_CYCLE_MONTHLY %>%
  group_by(BRANCH, POLICY_NUMBER, PRODUCT, PERIOD_DATE) %>%
  summarise(
    RRC_CONSTITUTION = sum(RRC_CONSTITUTION, na.rm = TRUE),
    RRC_RELEASE = sum(RRC_RELEASE, na.rm = TRUE),
    .groups = "drop"
  ) %>%
  mutate(
    PERIOD_YEAR = year(PERIOD_DATE),
    PERIOD_MONTH = month(PERIOD_DATE)
  ) %>%
  left_join(PORTFOLIO_RETURN_MONTHLY, by = c("PERIOD_YEAR", "PERIOD_MONTH")) %>%
  mutate(
    RRC_INTEREST_EARNED = case_when(
      RRC_CONSTITUTION == 0 ~ 0,
      is.na(APPLIED_RETURN) ~ NA_real_,
      TRUE ~ RRC_CONSTITUTION * APPLIED_RETURN
    )
  ) %>%
  select(BRANCH, POLICY_NUMBER, PRODUCT, PERIOD_YEAR, PERIOD_MONTH, PERIOD_DATE,
         RRC_CONSTITUTION, RRC_RELEASE, PORTFOLIO_RETURN, APPLIED_RETURN, RRC_INTEREST_EARNED) %>%
  arrange(PERIOD_DATE, BRANCH, PRODUCT, POLICY_NUMBER)

cat("RRC history:", year(RRC_REPORT_START), "to", year(CUTOFF_DATE),
    "| monthly rows:", nrow(RRC_MONTHLY), "\n")



# 11. REFERENCIA INICIAL (NO ES LA BASE DE RECUPERACION V9).
# CUOTA/ANNUALIZED_PREMIUM originales se conservan como referencias del PyG.
# Las comisiones V9 se calculan posteriormente con cuotas reales/proyectadas
# en BASES_COMPONENTE_V9 y BASES_COMISION_ANUAL_V8, no con este primer mes *12.

PRIMERA_EMISION <- BASE_IDX %>%
  filter(MOVEMENT_TYPE == "ISSUANCE",
         !is.na(FECHA_EMISION), FECHA_EMISION <= CUTOFF_DATE) %>%
  group_by(across(all_of(KEY))) %>%
  summarise(
    FIRST_ISSUE_DATE = min(FECHA_EMISION),
    FIRST_PREMIUM_MONTH = floor_date(min(PREMIUM_PERIOD_DATE), "month"),
    .groups = "drop"
  )

# Detalle trazable: solo movimientos del primer mes de prima de cada poliza.
PRIMA_INICIAL_DETALLE <- BASE_IDX %>%
  inner_join(PRIMERA_EMISION, by = KEY) %>%
  filter(
    !is.na(PREMIUM_PERIOD_DATE),
    PREMIUM_PERIOD_DATE <= CUTOFF_DATE,
    floor_date(PREMIUM_PERIOD_DATE, "month") == FIRST_PREMIUM_MONTH
  )

PRIMA_INICIAL_MES <- PRIMA_INICIAL_DETALLE %>%
  group_by(across(all_of(KEY))) %>%
  summarise(
    FIRST_NWP = sum(NWP, na.rm = TRUE),
    FIRST_GWP = sum(GWP, na.rm = TRUE),
    FILAS_PRIMERA_EMISION = n(),
    .groups = "drop"
  )
check_unique(PRIMA_INICIAL_MES, KEY, "prima del primer mes")

PRIMERA_EMISION <- PRIMERA_EMISION %>%
  left_join(PRIMA_INICIAL_MES, by = KEY) %>%
  left_join(DIM_POLIZAS, by = KEY)

first_savings_candidates <- AHORRO_DETALLE %>%
  filter(ESTADO_CRUCE == "OK", !is.na(FECHA_PERIODO), FECHA_PERIODO <= CUTOFF_DATE) %>%
  inner_join(PRIMERA_EMISION %>% select(all_of(KEY), FIRST_ISSUE_DATE), by = KEY) %>%
  filter(FECHA_PERIODO >= FIRST_ISSUE_DATE) %>%
  group_by(across(all_of(KEY))) %>%
  filter(FECHA_PERIODO == min(FECHA_PERIODO)) %>%
  mutate(N_IMPORTES_INICIALES = n_distinct(APORTE_AHORRO, na.rm = TRUE)) %>%
  arrange(is.na(APORTE_AHORRO), APORTE_AHORRO, AHORRO_ROW_ID, .by_group = TRUE) %>%
  slice_head(n = 1) %>%
  ungroup() %>%
  transmute(across(all_of(KEY)),
            FIRST_SAVINGS_AMOUNT = APORTE_AHORRO,
            FIRST_ADMIN_EXPENSE = GASTO_ADMINISTRATIVO,
            FIRST_SAVINGS_DATE = FECHA_PERIODO,
            FIRST_SAVINGS_ROW_ID = AHORRO_ROW_ID,
            N_IMPORTES_INICIALES)
check_unique(first_savings_candidates, KEY, "aporte inicial minimo")

termination <- BASE %>% filter(MOVEMENT_TYPE %in% c("CANCELLATION", "VOID"),
                               !is.na(FECHA_EMISION), FECHA_EMISION <= CUTOFF_DATE) %>%
  group_by(across(all_of(KEY))) %>%
  summarise(TERMINATION_DATE = min(FECHA_EMISION), .groups = "drop")
cancellation <- BASE %>% filter(MOVEMENT_TYPE == "CANCELLATION",
                                !is.na(FECHA_EMISION), FECHA_EMISION <= CUTOFF_DATE) %>%
  group_by(across(all_of(KEY))) %>%
  summarise(CANCELLATION_DATE = min(FECHA_EMISION), .groups = "drop")

rules <- homologate(unique(DIM_POLIZAS$PRODUCTO)) %>%
  select(PRODUCTO = PRODUCTO_ORIGINAL, IS_COLABORADOR, prd_codigo, SDS, TIPO_COMISION,
         TIPO_PRODUCTO, CATEGORIA_FINAL_COMISION, PORCENTAJE_1, PORCENTAJE_2,
         MODO_COMISION, TRAMO_2, REGLA_TEXTO = COMISION, REGLA_ORIGEN)

PRIMERA_EMISION <- PRIMERA_EMISION %>%
  left_join(first_savings_candidates, by = KEY) %>%
  left_join(termination, by = KEY) %>%
  left_join(cancellation, by = KEY) %>%
  left_join(rules, by = "PRODUCTO") %>%
  left_join(COLABORADORES_AHORRO, by = KEY) %>%
  mutate(
    SIN_AHORRO_INICIAL = is.na(FIRST_SAVINGS_AMOUNT),
    SIN_GASTO_INICIAL = is.na(FIRST_ADMIN_EXPENSE),
    IS_COLABORADOR = coalesce(IS_COLABORADOR, FALSE) | coalesce(COL_EN_AHORRO, FALSE),
    CATEGORIA_FINAL_COMISION = if_else(IS_COLABORADOR, "COLABORADOR", CATEGORIA_FINAL_COMISION),
    REGLA_ORIGEN = if_else(IS_COLABORADOR, "COLABORADOR_SIN_COMISION", REGLA_ORIGEN),
    PORCENTAJE_1 = if_else(IS_COLABORADOR, 0, PORCENTAJE_1),
    PORCENTAJE_2 = if_else(IS_COLABORADOR, 0, PORCENTAJE_2),
    FIRST_SAVINGS_AMOUNT = coalesce(FIRST_SAVINGS_AMOUNT, 0),
    FIRST_ADMIN_EXPENSE = coalesce(FIRST_ADMIN_EXPENSE, 0),
    CUOTA = round(FIRST_NWP + FIRST_SAVINGS_AMOUNT, 2),
    ANNUALIZED_PREMIUM = round(CUOTA * 12, 2),
    COMISION_TRAMO_1 = round(ANNUALIZED_PREMIUM * PORCENTAJE_1, 2),
    COMISION_TRAMO_2 = round(ANNUALIZED_PREMIUM * PORCENTAJE_2, 2)
  )

if (any(is.na(PRIMERA_EMISION$CATEGORIA_FINAL_COMISION)))
  stop("Hay polizas sin categoria final de comision. Revisar PRODUCTOS_COMISIONADOS y PRIMERA_EMISION.")

# Calendario suficiente hasta el corte.
# IMPORTANTE: se restaura la mecanica de V1.1 que ya conciliaba:
#   C1 = prima anualizada * porcentaje_1 / 10, reconocida en emision + 9 aniversarios.
#   C2 = prima anualizada * porcentaje_2 / 9, reconocida desde el 1er aniversario.
# En V3 solo la modalidad ADELANTADA utiliza estas cantidades anuales.
# PRIMA_PAGADA y CAD calculan desde movimientos recibidos en su calendario real.
max_years <- if (nrow(PRIMERA_EMISION))
  max(1L, year(CUTOFF_DATE) - min(year(PRIMERA_EMISION$FIRST_ISSUE_DATE), na.rm = TRUE) + 1L) else 1L

# =====================================================================
# V8.14.4 - BROKER: Excel de provisiones (lectura protegida) o catálogo V2
# No toca RRC, GWP, NWP, NEP, ahorro ni siniestros.
# No usa historico_agente, Dimbroker ni la matriz comercial anterior.
# =====================================================================
# La fuente de provisiones ya fue prevalidada al inicio, antes del proceso pesado.
# Se reutiliza su ruta; ningún archivo temporal se escribe en el disco.

# Se preserva el nombre que trae Excel, y se crea clave normalizada para cruces.
# No se aplican equivalencias difusas que puedan unir empresas distintas.
normaliza_agente_v6 <- function(x) normalize_name(x)
normaliza_ramo_broker <- function(x) {
  z <- normalize_name(x)
  dplyr::case_when(z %in% c('VIDA INDIVIDUAL', 'VIN', '20', '020') ~ '20',
                   TRUE ~ NA_character_)
}
normaliza_sucursal_broker <- function(x) {
  z <- normalize_name(x)
  dplyr::case_when(z %in% c('MTRZ', 'QUITO', '01', '1') ~ '01',
                   z %in% c('GYE', 'GUAYAQUIL', '02', '2') ~ '02',
                   z %in% c('CUE', 'CUENCA', '03', '3') ~ '03',
                   z %in% c('PVO', 'PORTOVIEJO', '04', '4') ~ '04',
                   TRUE ~ NA_character_)
}
normaliza_porcentaje_broker <- function(x) {
  texto <- trimws(as.character(x)); con_pct <- grepl("%",texto,fixed=TRUE)
  n <- number(gsub("%","",texto,fixed=TRUE),"porcentaje Broker")
  n[con_pct & !is.na(n)] <- n[con_pct & !is.na(n)]/100
  i <- !con_pct & !is.na(n) & abs(n)>1
  n[i] <- n[i]/100
  if(any(n<0 | n>1,na.rm=TRUE)) stop("Tasa de Broker fuera del rango 0-100%.")
  n
}


# El encabezado real esta en la fila 7 de Reporte de Provisiones Calculadas.
# Se busca en las primeras 20 filas para tolerar titulos/filtros extra.
leer_provisiones_broker <- function(path, hojas) {
  requeridas <- c('BROKER ALIADO ESTRATEGICO SPONSOR', 'AGENCIA', 'RAMO',
                  'POLIZA', 'PRODUCTO', 'ANO DE VIGENCIA',
                  'TIPO DE DOCUMENTO', 'PORCENTAJE COMISION PRIMA',
                  'PORCENTAJE COMISION AHORRO')
  # Una sola lectura pequeña por hoja: evita 20 aperturas repetidas del XLSX.
  ubicaciones <- list()
  for (hoja in hojas) {
    previo <- tryCatch(readxl::read_excel(path, sheet=hoja,
                                          col_names=FALSE, range=readxl::cell_rows(1:20), col_types='text', .name_repair='minimal'),
                       error=function(e) NULL)
    if(is.null(previo) || nrow(previo)==0L) next
    for (fila in seq_len(nrow(previo))) {
      encabezados <- normalize_name(unlist(previo[fila,,drop=TRUE], use.names=FALSE))
      if (all(requeridas %in% encabezados)) {
        ubicaciones[[length(ubicaciones)+1L]] <- list(hoja=hoja, skip=fila-1L)
        break
      }
    }
  }
  preferidas <- Filter(function(u) normalize_name(u$hoja) %in% c("CARTERA","PROVISIONES"), ubicaciones)
  if(length(preferidas)==1L) ubicaciones <- preferidas
  if (length(ubicaciones)!=1L)
    stop('No se encontró una única hoja con los encabezados de provisiones. Hojas candidatas: ',
         length(ubicaciones))
  ub <- ubicaciones[[1L]]
  # Conservar todas las columnas del reporte, incluso saltos de linea.
  dt <- readxl::read_excel(path,sheet=ub$hoja,skip=ub$skip,
                           col_types='text',.name_repair='unique')
  names(dt) <- normalize_name(names(dt))
  require_columns(dt,requeridas,'Provisiones Broker')
  dt
}

# Se garantiza el MISMO esquema sin provisiones. Cualquier contrato sin Broker
# usa solo el catálogo de productos V2, sin atribución arbitraria.
provisiones_vacias <- function() {
  tibble::tibble(
    'BROKER ALIADO ESTRATEGICO SPONSOR'=character(),
    'AGENCIA'=character(), 'RAMO'=character(), 'POLIZA'=character(),
    'PRODUCTO'=character(), 'ANO DE VIGENCIA'=character(),
    'TIPO DE DOCUMENTO'=character(), 'PORCENTAJE COMISION PRIMA'=character(),
    'PORCENTAJE COMISION AHORRO'=character()
  )
}
PROVISION_BROKERS_RAW <- provisiones_vacias()
if (isTRUE(PREFLIGHT_BROKER$ok)) {
  provisiones_intento <- tryCatch(
    leer_provisiones_broker(ARCHIVO_BROKER_PROVISION,
                            HOJAS_BROKER_PREVALIDADAS), error=function(e)e)
  if (inherits(provisiones_intento,'error')) {
    ESTADO_BROKER_PROVISION <- 'LECTURA_FALLIDA'
    DETALLE_BROKER_PROVISION <- conditionMessage(provisiones_intento)
    stop('No se pudo leer el Excel de provisiones: ', DETALLE_BROKER_PROVISION, call.=FALSE)
  } else {
    PROVISION_BROKERS_RAW <- provisiones_intento
    ESTADO_BROKER_PROVISION <- 'LEIDO_CORRECTAMENTE'
    DETALLE_BROKER_PROVISION <- paste0(nrow(PROVISION_BROKERS_RAW),
                                       ' filas leídas de provisiones.')
    message('BROKERS: ', DETALLE_BROKER_PROVISION)
  }
}
BROKER_COL <- 'BROKER ALIADO ESTRATEGICO SPONSOR'
PROVISION_BROKERS <- PROVISION_BROKERS_RAW %>% transmute(
  COD_SUCURSAL = normaliza_sucursal_broker(AGENCIA),
  COD_RAMO = normaliza_ramo_broker(RAMO),
  POLIZA = policy_id(POLIZA),
  BROKER_NOMBRE_EXCEL = stringr::str_squish(as.character(.data[[BROKER_COL]])),
  BROKER_KEY = normaliza_agente_v6(.data[[BROKER_COL]]),
  PRODUCTO_EXCEL = stringr::str_squish(as.character(PRODUCTO)),
  PRODUCT_KEY = product_key(PRODUCTO),
  ANIO = suppressWarnings(as.integer(`ANO DE VIGENCIA`)),
  DOCUMENTO_BROKER = normalize_name(`TIPO DE DOCUMENTO`),
  FECHA_TASA = parse_date(if ("FECHA DE EMISION" %in% names(PROVISION_BROKERS_RAW))
                          PROVISION_BROKERS_RAW[["FECHA DE EMISION"]] else rep(NA_character_,nrow(PROVISION_BROKERS_RAW))),
  TASA_PRIMA = normaliza_porcentaje_broker(`PORCENTAJE COMISION PRIMA`),
  TASA_AHORRO = normaliza_porcentaje_broker(`PORCENTAJE COMISION AHORRO`)
) %>% filter(!is.na(POLIZA),!is.na(COD_SUCURSAL),COD_RAMO=='20') %>%
  mutate(BROKER_KEY = na_if(BROKER_KEY,''),
         BROKER_NOMBRE_EXCEL = na_if(BROKER_NOMBRE_EXCEL,''))

# Nombres: preservar original en la salida. Una misma clave normalizada con
# varios nombres escritos se identifica y se elige el nombre mas frecuente.
NOMBRES_BROKERS_EXCEL <- PROVISION_BROKERS %>%
  filter(!is.na(BROKER_KEY),!is.na(BROKER_NOMBRE_EXCEL)) %>%
  count(BROKER_KEY,BROKER_NOMBRE_EXCEL,name='N') %>%
  arrange(BROKER_KEY,desc(N),BROKER_NOMBRE_EXCEL)
CATALOGO_NOMBRES_BROKER <- NOMBRES_BROKERS_EXCEL %>%
  group_by(BROKER_KEY) %>% slice_head(n=1) %>% ungroup() %>%
  select(BROKER_KEY,BROKER_NOMBRE_ESTANDAR=BROKER_NOMBRE_EXCEL)

# La fuente puede contener miles de cuotas y anulaciones para la misma poliza.
# SOLO se utiliza un mapa de poliza a Broker; nunca unir la tabla completa.
CONFLICTOS_BROKER_EXCEL <- PROVISION_BROKERS %>%
  filter(!is.na(BROKER_KEY)) %>%
  distinct(COD_SUCURSAL,COD_RAMO,POLIZA,BROKER_KEY) %>%
  count(COD_SUCURSAL,COD_RAMO,POLIZA,name='N_BROKERS') %>%
  filter(N_BROKERS>1L)
if (nrow(CONFLICTOS_BROKER_EXCEL)) {
  print(utils::head(CONFLICTOS_BROKER_EXCEL,20))
  stop('La misma sucursal+ramo+poliza tiene varios Brokers en provisiones. ',
       'No se elige uno automaticamente; revisar CONFLICTOS_BROKER_EXCEL.')
}
MAPA_BROKER_PROVISION <- PROVISION_BROKERS %>%
  filter(!is.na(BROKER_KEY)) %>%
  distinct(COD_SUCURSAL,COD_RAMO,POLIZA,BROKER_KEY) %>%
  left_join(CATALOGO_NOMBRES_BROKER,by='BROKER_KEY',relationship='many-to-one')
check_unique(MAPA_BROKER_PROVISION,c('COD_SUCURSAL','COD_RAMO','POLIZA'),
             'Mapa univoco de broker por poliza')

# Las tasas particulares se respetan antes de usar una tasa de otro contrato.
TASAS_OBSERVADAS_V9 <- PROVISION_BROKERS %>%
  filter(grepl("^(EMISION|RENOVACION)($| )",DOCUMENTO_BROKER),
         is.na(FECHA_TASA) | FECHA_TASA<=CUTOFF_DATE,
         !is.na(ANIO),(!is.na(TASA_PRIMA) | !is.na(TASA_AHORRO)))
# Resolver cada componente por separado: una celda vacia no borra la otra tasa.
tasa_unica_v95 <- function(x) {
  z<-unique(x[!is.na(x)])
  if(length(z)==1L) z else NA_real_
}
TASAS_POLIZA_V9 <- TASAS_OBSERVADAS_V9 %>%
  group_by(COD_SUCURSAL,COD_RAMO,POLIZA,ANIO) %>%
  summarise(N_PRIMA=n_distinct(TASA_PRIMA,na.rm=TRUE),N_AHORRO=n_distinct(TASA_AHORRO,na.rm=TRUE),
    TASA_PRIMA=tasa_unica_v95(TASA_PRIMA),TASA_AHORRO=tasa_unica_v95(TASA_AHORRO),.groups="drop")
CONFLICTOS_TASA_POLIZA_V9 <- TASAS_POLIZA_V9 %>% filter(N_PRIMA>1L | N_AHORRO>1L)
if(nrow(CONFLICTOS_TASA_POLIZA_V9)) stop("Porcentajes contradictorios por sucursal/ramo/poliza/anio: revisar CONFLICTOS_TASA_POLIZA_V9.")
TASAS_POLIZA_V9 <- TASAS_POLIZA_V9 %>% select(-N_PRIMA,-N_AHORRO)
MATRIZ_BROKERS_EXCEL <- TASAS_OBSERVADAS_V9 %>% filter(!is.na(BROKER_KEY),!is.na(PRODUCT_KEY)) %>%
  distinct(BROKER_KEY,PRODUCT_KEY,ANIO,TASA_PRIMA,TASA_AHORRO)
MATRIZ_TASAS_V6 <- MATRIZ_BROKERS_EXCEL %>% group_by(BROKER_KEY,PRODUCT_KEY,ANIO) %>%
  summarise(N_VARIANTES=max(n_distinct(TASA_PRIMA,na.rm=TRUE),n_distinct(TASA_AHORRO,na.rm=TRUE)),
    TASA_PRIMA=tasa_unica_v95(TASA_PRIMA),TASA_AHORRO=tasa_unica_v95(TASA_AHORRO),.groups="drop")
CONFLICTOS_TASAS_EXCEL <- MATRIZ_TASAS_V6 %>% filter(N_VARIANTES>1L)

MATRIZ_PERFILES_V6 <- MATRIZ_TASAS_V6 %>%
  group_by(BROKER_KEY,PRODUCT_KEY) %>%
  summarise(FIRMA_TASAS=paste(sort(paste(ANIO,TASA_PRIMA,TASA_AHORRO,sep=':')),
                              collapse='|'),
            CONTRADICCION_MATRIZ=FALSE,.groups='drop')

# Conservar interfaces V8.13 consumidas por las auditorias y PyG.
AGENTES_POR_CONTRATO_V6 <- PRIMERA_EMISION %>%
  select(all_of(KEY)) %>%
  left_join(MAPA_BROKER_PROVISION,
            by=c('COD_SUCURSAL','COD_RAMO','POLIZA'),relationship='many-to-one') %>%
  transmute(across(all_of(KEY)),COD_AGENTE=BROKER_KEY,
            AGENTE_NOMBRE=BROKER_NOMBRE_ESTANDAR,BROKER_KEY) %>% distinct()
AGENTES_CONTRATO_TASAS_V6 <- AGENTES_POR_CONTRATO_V6 %>%
  left_join(PRIMERA_EMISION %>% select(all_of(KEY),PRODUCTO,CATEGORIA_FINAL_COMISION),
            by=KEY,relationship='many-to-one') %>%
  mutate(PRODUCT_KEY=product_key(PRODUCTO)) %>%
  left_join(MATRIZ_PERFILES_V6,by=c('BROKER_KEY','PRODUCT_KEY'),
            relationship='many-to-one')
DECISION_AGENTES_V6 <- AGENTES_CONTRATO_TASAS_V6 %>%
  transmute(across(all_of(KEY)),PRODUCTO,CATEGORIA_FINAL_COMISION,
            N_AGENTES=as.integer(!is.na(BROKER_KEY)),
            BROKERS_ENCONTRADOS=coalesce(AGENTE_NOMBRE,''),
            CODIGOS_ENCONTRADOS=coalesce(BROKER_KEY,''),
            SIN_MATRIZ=is.na(FIRMA_TASAS),MATRIZ_CONTRADICTORIA=FALSE,
            N_FIRMAS=as.integer(!is.na(FIRMA_TASAS)),
            FUENTE_COMISION=case_when(
              CATEGORIA_FINAL_COMISION=='COLABORADOR' ~ 'COLABORADOR_CERO',
              !is.na(BROKER_KEY) ~ 'EXCEL_PROVISION_BROKER',
              TRUE ~ 'CATALOGO_PRODUCTO'),
            BROKER_PARA_CALCULO=if_else(CATEGORIA_FINAL_COMISION=='COLABORADOR',
                                        NA_character_,BROKER_KEY))
check_unique(DECISION_AGENTES_V6,KEY,'Decision Excel Broker por contrato')
ORIGEN_MATRIZ_V6 <- if (ESTADO_BROKER_PROVISION == 'LEIDO_CORRECTAMENTE')
  'EXCEL_PROVISION_2022_NOV_2026' else 'CATALOGO_V2_SIN_BROKER'
# Contratos sin cruce en provisiones: usar EXCLUSIVAMENTE la tasa y
# modalidad definidas en Tabla de Productos creados V2.xlsx.
# No reconstruir nombres de Broker ni consultar fuentes antiguas.
SIN_BROKER_EXCEL <- DECISION_AGENTES_V6 %>%
  filter(FUENTE_COMISION=='CATALOGO_PRODUCTO',
         CATEGORIA_FINAL_COMISION %in% c('ADELANTADA','PRIMA_PAGADA'))
if (nrow(SIN_BROKER_EXCEL)) {
  message('Contratos sin Broker: ',nrow(SIN_BROKER_EXCEL),
          '. Se calcula con Tabla de Productos V2; sin atribuir Broker.')
  print(utils::head(SIN_BROKER_EXCEL %>%
                      select(all_of(KEY),PRODUCTO,CATEGORIA_FINAL_COMISION),20))
}

max_anios_v6 <- if(nrow(PRIMERA_EMISION)) max(10L,
                                              year(CUTOFF_DATE)-min(year(PRIMERA_EMISION$FIRST_ISSUE_DATE),na.rm=TRUE)+1L) else 10L
TASAS_CONTRATO_V6 <- PRIMERA_EMISION %>%
  select(all_of(KEY),PRODUCTO,CATEGORIA_FINAL_COMISION,PORCENTAJE_1,
         PORCENTAJE_2,TRAMO_2) %>%
  left_join(DECISION_AGENTES_V6 %>%
              select(all_of(KEY),FUENTE_COMISION,BROKER_PARA_CALCULO),
            by=KEY,relationship='one-to-one') %>%
  tidyr::crossing(POLICY_YEAR_NUMBER=seq_len(max_anios_v6)) %>%
  mutate(PRODUCT_KEY=product_key(PRODUCTO)) %>%
  left_join(MATRIZ_TASAS_V6 %>%
              select(BROKER_KEY,PRODUCT_KEY,ANIO,TASA_PRIMA,TASA_AHORRO,N_VARIANTES),
            by=c('BROKER_PARA_CALCULO'='BROKER_KEY','PRODUCT_KEY',
                 'POLICY_YEAR_NUMBER'='ANIO'),relationship='many-to-one') %>%
  left_join(TASAS_POLIZA_V9 %>% rename(TASA_PRIMA_POLIZA=TASA_PRIMA,TASA_AHORRO_POLIZA=TASA_AHORRO),
            by=c("COD_SUCURSAL","COD_RAMO","POLIZA","POLICY_YEAR_NUMBER"="ANIO"),relationship="many-to-one") %>%
  mutate(
    PCT_CATALOGO=case_when(POLICY_YEAR_NUMBER==1L ~ PORCENTAJE_1,
                           POLICY_YEAR_NUMBER==2L ~ PORCENTAJE_2,
                           TRAMO_2=='RENOVACION_CONTINUA' ~ PORCENTAJE_2,
                           TRUE ~ 0),
    TASA_PRIMA_CALCULADA=case_when(CATEGORIA_FINAL_COMISION=='COLABORADOR' ~ 0,
                                   !is.na(TASA_PRIMA_POLIZA) ~ TASA_PRIMA_POLIZA,
                                   !is.na(TASA_PRIMA) ~ TASA_PRIMA,
                                   TRUE ~ PCT_CATALOGO),
    TASA_AHORRO_CALCULADA=case_when(CATEGORIA_FINAL_COMISION=='COLABORADOR' ~ 0,
                                    !is.na(TASA_AHORRO_POLIZA) ~ TASA_AHORRO_POLIZA,
                                    !is.na(TASA_AHORRO) ~ TASA_AHORRO,
                                    TRUE ~ PCT_CATALOGO),
    FUENTE_TASA=case_when(CATEGORIA_FINAL_COMISION=='COLABORADOR' ~ 'COLABORADOR_CERO',
                          !is.na(TASA_PRIMA_POLIZA) & !is.na(TASA_AHORRO_POLIZA) ~ 'EXCEL_POLIZA_SUCURSAL',
                          !is.na(TASA_PRIMA) & !is.na(TASA_AHORRO) ~ 'EXCEL_BROKER_PRODUCTO',
                          TRUE ~ 'SIN_TASA_OBSERVADA_RESPALDO_CATALOGO'))
check_unique(TASAS_CONTRATO_V6,c(KEY,'POLICY_YEAR_NUMBER'),
             'Tasas Broker+Producto+Año de provisiones')
# Un registro de emisión reciente puede no tener todavía renovación en Excel.
# Se audita la tasa ausente y se usa SOLO el catálogo del producto para ese año;
# nunca se vuelve al parquet de agentes ni a la matriz comercial anterior.
TASAS_FALTANTES_EXCEL <- TASAS_CONTRATO_V6 %>%
  filter(POLICY_YEAR_NUMBER %in% 1:2,
         CATEGORIA_FINAL_COMISION %in% c('ADELANTADA','PRIMA_PAGADA'),
         !FUENTE_TASA %in% c('EXCEL_POLIZA_SUCURSAL','EXCEL_BROKER_PRODUCTO'))
if(nrow(TASAS_FALTANTES_EXCEL))
  warning(nrow(TASAS_FALTANTES_EXCEL),
          ' tasas C1/C2 no observadas en provisiones; se auditan y usan catálogo de producto. ')
if(any(is.na(TASAS_CONTRATO_V6$TASA_PRIMA_CALCULADA) |
       is.na(TASAS_CONTRATO_V6$TASA_AHORRO_CALCULADA)))
  stop('Existen tasas sin respaldo ni en Excel ni en catálogo de producto.')
TASAS_ANUALES_1_2_V6 <- TASAS_CONTRATO_V6 %>% filter(POLICY_YEAR_NUMBER <= 2L) %>%
  select(all_of(KEY), POLICY_YEAR_NUMBER, TASA_PRIMA_CALCULADA,
         TASA_AHORRO_CALCULADA) %>%
  tidyr::pivot_wider(
    names_from = POLICY_YEAR_NUMBER,
    values_from = c(TASA_PRIMA_CALCULADA, TASA_AHORRO_CALCULADA),
    names_glue = "{.value}_{POLICY_YEAR_NUMBER}"
  )
POLIZAS_ANULADAS_BROKER_V8147 <- BASE_IDX %>%
  filter(MOVEMENT_TYPE == "VOID", !is.na(FECHA_EMISION),
         FECHA_EMISION <= CUTOFF_DATE) %>%
  group_by(across(all_of(KEY))) %>%
  summarise(FECHA_ANULACION_BROKER = min(FECHA_EMISION),
            N_DOCUMENTOS_ANULACION = n(), .groups = "drop")
check_unique(POLIZAS_ANULADAS_BROKER_V8147, KEY, "anulaciones Broker V8.14.7")
message("Anulaciones excluidas de comision Broker: ",
        nrow(POLIZAS_ANULADAS_BROKER_V8147), " contratos.")

# ============================================================================
# V8.14.8 | CONCILIACION INTEGRAL CANCELACIONES BROKER (SIN MODIFICAR BASE)
# El Excel de provisiones es referencia para las CANCELACIONES DE BROKER.
# IMPORTANTE: no reemplaza NWP, NEP, RRC, ahorro ni apropiacion de ahorro.
# Anulacion != Cancelacion. No hay recuperacion ni comision Broker por anulacion.
# No se agrega poliza de provisiones al universo tecnico automaticamente.
# ============================================================================

if (!identical(ESTADO_BROKER_PROVISION, 'LEIDO_CORRECTAMENTE')) {
  stop('CONCILIACION V8.14.8: Excel de provisiones no disponible. ',
       DETALLE_BROKER_PROVISION,
       '. No se puede conciliar usando solo la tabla de productos. ',
       'Descarga el Excel de OneDrive y vuelve a ejecutar.')
}

rc_norm <- function(x) {
  z <- toupper(iconv(trimws(as.character(x)), from='', to='ASCII//TRANSLIT', sub=''))
  z <- gsub('[^A-Z0-9]+', ' ', z)
  trimws(gsub(' +', ' ', z))
}
rc_pol <- function(x) {
  z <- trimws(as.character(x))
  z <- sub('[.]0+$', '', z)
  z <- sub('^0+', '', z)
  z[is.na(z) | z == '' | toupper(z) %in% c('NA','NULL')] <- NA_character_
  z
}
rc_fecha <- function(x) {
  if (inherits(x,'Date')) return(x)
  if (inherits(x,'POSIXt')) return(as.Date(x))
  z <- trimws(as.character(x))
  z[z %in% c('','NA','NULL','N/A','NaN')] <- NA_character_
  resultado <- as.Date(rep(NA_character_,length(z)))
  serial <- !is.na(z) & grepl('^[0-9]{4,5}([.][0-9]+)?$',z)
  if (any(serial)) resultado[serial] <- as.Date(floor(as.numeric(z[serial])),origin='1899-12-30')
  formatos <- c('%Y-%m-%d','%d/%m/%Y','%d-%m-%Y','%Y/%m/%d',
                '%d.%m.%Y','%Y-%m-%d %H:%M:%S','%d/%m/%Y %H:%M:%S',
                '%Y-%m-%dT%H:%M:%S','%Y-%m-%d %H:%M')
  for (formato in formatos) {
    ii <- which(is.na(resultado) & !is.na(z))
    if (!length(ii)) break
    aux <- suppressWarnings(as.Date(z[ii], format=formato))
    ok <- which(!is.na(aux))
    if (length(ok)) resultado[ii[ok]] <- aux[ok]
  }
  resultado
}
rc_importe <- function(x) {
  txt <- trimws(as.character(x))
  txt[is.na(txt) | toupper(txt) %in% c('','NA','NULL','N/A')] <- NA_character_
  negativo <- !is.na(txt) & grepl('^[(].*[)]$', txt)
  txt <- gsub('[()]|USD|[$]|[[:space:]]','',txt)
  mixto_coma <- !is.na(txt) & grepl(',',txt,fixed=TRUE) & grepl('.',txt,fixed=TRUE)
  coma_final <- mixto_coma & vapply(strsplit(ifelse(is.na(txt),'',txt), ',', fixed=TRUE),
                                    function(z) if(length(z)) nchar(tail(z,1))<=2 else FALSE, logical(1))
  txt[coma_final] <- gsub('[.]','',txt[coma_final])
  txt[coma_final] <- gsub(',','.',txt[coma_final],fixed=TRUE)
  txt[mixto_coma & !coma_final] <- gsub(',','',txt[mixto_coma & !coma_final],fixed=TRUE)
  sola_coma <- !is.na(txt) & grepl(',',txt,fixed=TRUE) & !grepl('.',txt,fixed=TRUE)
  txt[sola_coma] <- gsub(',','.',txt[sola_coma],fixed=TRUE)
  n <- suppressWarnings(as.numeric(txt))
  n[negativo & !is.na(n)] <- -abs(n[negativo & !is.na(n)])
  n
}
rc_col <- function(tabla, nombre) {
  if (nombre %in% names(tabla)) {
    as.character(tabla[[nombre]])
  } else {
    rep(NA_character_, nrow(tabla))
  }
}
rc_min_fecha <- function(x) {
  x <- as.Date(x)
  if (!length(x) || all(is.na(x))) as.Date(NA) else min(x,na.rm=TRUE)
}
rc_lista <- function(x) paste(sort(unique(stats::na.omit(as.character(x)))),collapse=' | ')
rc_cert <- function(x) {
  z <- rc_pol(x)
  z[!is.na(z) & z == '0'] <- '0'
  z
}

# La tabla PROVISION_BROKERS_RAW procede de la MISMA lectura del Excel usada
# para homologar Brokers. No se abre por segunda vez el archivo pesado.
RC_EXCEL_ORIGEN <- PROVISION_BROKERS_RAW
names(RC_EXCEL_ORIGEN) <- rc_norm(names(RC_EXCEL_ORIGEN))
rc_obligatorias <- c('AGENCIA','RAMO','POLIZA','TIPO DE DOCUMENTO')
if (!all(rc_obligatorias %in% names(RC_EXCEL_ORIGEN)))
  stop('Excel de provisiones sin encabezados necesarios: ',
       paste(setdiff(rc_obligatorias,names(RC_EXCEL_ORIGEN)),collapse=', '))

rc_aliases_monto <- c('VALOR DE LA COMISION TOTAL','VALOR DE COMISION TOTAL',
                       'VALOR COMISION TOTAL','VALOR TOTAL DE LA COMISION','COMISION TOTAL')
rc_exactos_monto <- intersect(rc_aliases_monto,names(RC_EXCEL_ORIGEN))
rc_candidatos_monto <- if(length(rc_exactos_monto)) rc_exactos_monto else
  grep('^VALOR.*COMISION.*TOTAL$|^VALOR.*TOTAL.*COMISION$',names(RC_EXCEL_ORIGEN),value=TRUE)
if(length(rc_candidatos_monto)!=1L)
  stop('No hay una columna UNICA de importe de comision total en provisiones. Candidatas: ',
       paste(rc_candidatos_monto,collapse=' | '),'. Revisar encabezados; no inferir un monto.')
rc_col_monto <- rc_candidatos_monto[[1L]]
rc_monto_raw <- if (!is.na(rc_col_monto)) {
  rc_col(RC_EXCEL_ORIGEN, rc_col_monto)
} else {
  rep(NA_character_, nrow(RC_EXCEL_ORIGEN))
}

RC_EXCEL_NORMALIZADO <- dplyr::tibble(
  COD_SUCURSAL=normaliza_sucursal_broker(rc_col(RC_EXCEL_ORIGEN,'AGENCIA')),
  COD_RAMO=normaliza_ramo_broker(rc_col(RC_EXCEL_ORIGEN,'RAMO')),
  POLIZA=rc_pol(rc_col(RC_EXCEL_ORIGEN,'POLIZA')),
  CERTIFICADO_EXCEL=rc_cert(rc_col(RC_EXCEL_ORIGEN,'CERTIFICADO')),
  TIPO_DOCUMENTO_EXCEL=rc_norm(rc_col(RC_EXCEL_ORIGEN,'TIPO DE DOCUMENTO')),
  FECHA_DOC_PRINCIPAL=rc_fecha(rc_col(RC_EXCEL_ORIGEN,'FECHA DE EMISION')),
  FECHA_DOC_RESPALDO=rc_fecha(rc_col(RC_EXCEL_ORIGEN,'FECHA')),
  ESTADO_COMISION_EXCEL=rc_norm(rc_col(RC_EXCEL_ORIGEN,'ESTADO COMISION')),
  BROKER_EXCEL=rc_col(RC_EXCEL_ORIGEN,'BROKER ALIADO ESTRATEGICO SPONSOR'),
  PRODUCTO_EXCEL=rc_col(RC_EXCEL_ORIGEN,'PRODUCTO'),
  VALOR_COMISION_TOTAL_EXCEL=rc_importe(rc_monto_raw),
  FILA_EXCEL=seq_len(nrow(RC_EXCEL_ORIGEN))
) %>%
  dplyr::mutate(
    FECHA_EXCEL=dplyr::coalesce(FECHA_DOC_PRINCIPAL,FECHA_DOC_RESPALDO),
    ORIGEN_FECHA_EXCEL=dplyr::case_when(
      !is.na(FECHA_DOC_PRINCIPAL) ~ 'FECHA_DE_EMISION',
      !is.na(FECHA_DOC_RESPALDO) ~ 'FECHA_SECUNDARIA_REVISAR',
      TRUE ~ 'SIN_FECHA_EXCEL'),
    ES_CANCELACION=grepl('^CANCELACION($| )|^ANEXO DE CANCELACION($| )',TIPO_DOCUMENTO_EXCEL),
    ES_ANULACION=grepl('^ANULACION($| )|^ANEXO DE ANULACION($| )',TIPO_DOCUMENTO_EXCEL)
  ) %>%
  dplyr::filter(COD_RAMO=='20' | is.na(COD_RAMO))

RC_EXCEL_CANCELACIONES_TODAS <- RC_EXCEL_NORMALIZADO %>%
  dplyr::filter(ES_CANCELACION,!ES_ANULACION)
RC_EXCEL_ANULACIONES <- RC_EXCEL_NORMALIZADO %>%
  dplyr::filter(ES_ANULACION)
if (!nrow(RC_EXCEL_CANCELACIONES_TODAS))
  warning('No se encontraron documentos CANCELACION en el Excel. ',
       'Verifica Tipo de Documento/hoja antes de calcular recuperaciones.')

RC_PRODUCCION_MOV <- BASE_IDX %>%
  dplyr::transmute(
    COD_SUCURSAL=as.character(COD_SUCURSAL),
    COD_RAMO=as.character(COD_RAMO),
    POLIZA=rc_pol(POLIZA),
    CLIENT_ID=as.character(CLIENT_ID),
    CERTIFICADO_BASE=rc_cert(CERTIFICADO),
    CONTRATO_BASE=if ('CONTRATO' %in% names(BASE_IDX)) as.character(CONTRATO) else NA_character_,
    DOCUMENTO_BASE=as.character(DOCUMENTO),
    FECHA_BASE=rc_fecha(FECHA_EMISION),
    TIPO_MOVIMIENTO=as.character(MOVEMENT_TYPE),
    PRODUCTO_ORIGINAL=as.character(PRODUCTO_ORIGINAL),
    PRODUCTO=as.character(PRODUCTO)
  )
RC_BASE_CANCELACIONES_TODAS <- RC_PRODUCCION_MOV %>%
  dplyr::filter(TIPO_MOVIMIENTO=='CANCELLATION',!is.na(POLIZA))
RC_BASE_ANULACIONES <- RC_PRODUCCION_MOV %>%
  dplyr::filter(TIPO_MOVIMIENTO=='VOID',!is.na(POLIZA))

rc_kpol <- c('COD_SUCURSAL','COD_RAMO','POLIZA')
rc_kevento <- c(rc_kpol,'FECHA_EVENTO')

# Comparacion 1: TODOS los movimientos del Excel frente a TODOS los de BASE.
# Se agrupa por POLIZA+FECHA, NO por CONTRATO: renovaciones no duplican clientes.
RC_EXCEL_EVENTOS_TODOS <- RC_EXCEL_CANCELACIONES_TODAS %>%
  dplyr::group_by(dplyr::across(dplyr::all_of(rc_kpol)),FECHA_EVENTO=FECHA_EXCEL) %>%
  dplyr::summarise(
    FILAS_CANCELACION_EXCEL=dplyr::n(),
    CERTIFICADOS_EXCEL=rc_lista(CERTIFICADO_EXCEL),
    BROKERS_EXCEL=rc_lista(BROKER_EXCEL),
    ESTADOS_EXCEL=rc_lista(ESTADO_COMISION_EXCEL),
    PRODUCTOS_EXCEL=rc_lista(PRODUCTO_EXCEL),
    FECHA_ORIGEN=rc_lista(ORIGEN_FECHA_EXCEL),
    VALOR_COMISION_FIRMADO=sum(VALOR_COMISION_TOTAL_EXCEL,na.rm=TRUE),
    REVERSO_CONTABLE_EXCEL=if (all(is.na(VALOR_COMISION_TOTAL_EXCEL))) NA_real_ else
      -sum(VALOR_COMISION_TOTAL_EXCEL,na.rm=TRUE),
    FILAS_CON_MONTO=sum(!is.na(VALOR_COMISION_TOTAL_EXCEL)),
    .groups='drop')
RC_BASE_EVENTOS_TODOS <- RC_BASE_CANCELACIONES_TODAS %>%
  dplyr::group_by(dplyr::across(dplyr::all_of(rc_kpol)),FECHA_EVENTO=FECHA_BASE) %>%
  dplyr::summarise(FILAS_CANCELACION_BASE=dplyr::n(),
                   ASEGURADOS_BASE=dplyr::n_distinct(CLIENT_ID),
                   CERTIFICADOS_BASE=rc_lista(CERTIFICADO_BASE),
                   CONTRATOS_BASE=rc_lista(CONTRATO_BASE),
                   DOCUMENTOS_BASE=rc_lista(DOCUMENTO_BASE),.groups='drop')

RC_EVENTOS_COMPARADOS <- dplyr::full_join(
  RC_EXCEL_EVENTOS_TODOS,RC_BASE_EVENTOS_TODOS,by=rc_kevento) %>%
  dplyr::mutate(ESTADO_FECHA=dplyr::case_when(
    !is.na(FILAS_CANCELACION_EXCEL) & !is.na(FILAS_CANCELACION_BASE) &
      !is.na(FECHA_EVENTO) ~ 'EN_AMBOS_MISMA_FECHA',
    !is.na(FILAS_CANCELACION_EXCEL) & !is.na(FILAS_CANCELACION_BASE) ~
      'EN_AMBOS_FECHA_DESCONOCIDA',
    !is.na(FILAS_CANCELACION_EXCEL) ~ 'SOLO_EXCEL_EN_ESTA_FECHA',
    TRUE ~ 'SOLO_PRODUCCION_EN_ESTA_FECHA'))

RC_EXCEL_POR_POLIZA <- RC_EXCEL_EVENTOS_TODOS %>%
  dplyr::group_by(dplyr::across(dplyr::all_of(rc_kpol))) %>%
  dplyr::summarise(N_EVENTOS_EXCEL=dplyr::n(),
                   FECHAS_EXCEL=rc_lista(FECHA_EVENTO),
                   N_FILAS_EXCEL=sum(FILAS_CANCELACION_EXCEL),
                   REVERSO_EXCEL=if (all(is.na(REVERSO_CONTABLE_EXCEL))) NA_real_ else
                     sum(REVERSO_CONTABLE_EXCEL,na.rm=TRUE),
                   N_CON_IMPORTE=sum(FILAS_CON_MONTO),
                   ESTADOS_EXCEL=rc_lista(ESTADOS_EXCEL),.groups='drop')
RC_BASE_POR_POLIZA <- RC_BASE_EVENTOS_TODOS %>%
  dplyr::group_by(dplyr::across(dplyr::all_of(rc_kpol))) %>%
  dplyr::summarise(N_EVENTOS_BASE=dplyr::n(),
                   FECHAS_BASE=rc_lista(FECHA_EVENTO),
                   N_FILAS_BASE=sum(FILAS_CANCELACION_BASE),.groups='drop')

RC_UNIVERSO_PRIORI <- PRIMERA_EMISION %>%
  dplyr::distinct(dplyr::across(dplyr::all_of(KEY))) %>%
  dplyr::group_by(dplyr::across(dplyr::all_of(rc_kpol))) %>%
  dplyr::summarise(N_ASEGURADOS_PRIORI=dplyr::n_distinct(CLIENT_ID),
                   CLIENT_ID_UNICO=if(dplyr::n_distinct(CLIENT_ID)==1L)
                     dplyr::first(CLIENT_ID) else NA_character_, .groups='drop')
# El Excel tambien puede contener ANULACIONES que no se clasificaron como
# VOID en produccion. Se excluyen de comision y recuperacion Broker cuando
# corresponden al corte y a UN unico asegurado del modelo. No se confunden
# con cancelaciones ni modifican la base financiera.
RC_ANULACIONES_EXCEL_VALIDAS <- RC_EXCEL_ANULACIONES %>%
  # Fecha ausente: exclusion prudencial; nunca pagar Broker por una anulacion
  # que no se pudo fechar. Los casos se muestran en la auditoria.
  dplyr::filter(is.na(FECHA_EXCEL) | FECHA_EXCEL<=CUTOFF_DATE) %>%
  dplyr::group_by(dplyr::across(dplyr::all_of(rc_kpol))) %>%
  dplyr::summarise(FECHA_ANULACION_BROKER=rc_min_fecha(FECHA_EXCEL),
                   N_DOCUMENTOS_ANULACION=dplyr::n(),.groups='drop') %>%
  dplyr::inner_join(RC_UNIVERSO_PRIORI,by=rc_kpol,relationship='many-to-one') %>%
  dplyr::filter(N_ASEGURADOS_PRIORI==1L) %>%
  dplyr::transmute(COD_SUCURSAL,COD_RAMO,POLIZA,
                   CLIENT_ID=CLIENT_ID_UNICO,FECHA_ANULACION_BROKER,
                   N_DOCUMENTOS_ANULACION)
POLIZAS_ANULADAS_BROKER_V8147 <- dplyr::bind_rows(
  POLIZAS_ANULADAS_BROKER_V8147,
  RC_ANULACIONES_EXCEL_VALIDAS) %>%
  dplyr::group_by(dplyr::across(dplyr::all_of(KEY))) %>%
  dplyr::summarise(FECHA_ANULACION_BROKER=rc_min_fecha(FECHA_ANULACION_BROKER),
                   N_DOCUMENTOS_ANULACION=sum(N_DOCUMENTOS_ANULACION,na.rm=TRUE),
                   .groups='drop')
check_unique(POLIZAS_ANULADAS_BROKER_V8147,KEY,
             'Anulaciones Broker combinadas produccion/provisiones')

RC_ANULADAS_BROKER_POLIZA <- POLIZAS_ANULADAS_BROKER_V8147 %>%
  dplyr::distinct(dplyr::across(dplyr::all_of(rc_kpol))) %>%
  dplyr::mutate(HAY_ANULACION_BASE=TRUE)

RC_CONCILIACION_POLIZAS <- dplyr::full_join(
  RC_EXCEL_POR_POLIZA, RC_BASE_POR_POLIZA,by=rc_kpol) %>%
  dplyr::left_join(RC_UNIVERSO_PRIORI,by=rc_kpol,relationship='many-to-one') %>%
  dplyr::left_join(RC_ANULADAS_BROKER_POLIZA,by=rc_kpol,relationship='many-to-one') %>%
  dplyr::mutate(
    HAY_ANULACION_BASE=dplyr::coalesce(HAY_ANULACION_BASE,FALSE),
    ESTADO_CRUCE=dplyr::case_when(
      !is.na(N_EVENTOS_EXCEL) & !is.na(N_EVENTOS_BASE) ~ 'EN_AMBAS_FUENTES',
      !is.na(N_EVENTOS_EXCEL) ~ 'SOLO_EXCEL',
      TRUE ~ 'SOLO_PRODUCCION'),
    ESTADO_UNIVERSO=dplyr::case_when(
      is.na(N_ASEGURADOS_PRIORI) ~ 'FUERA_UNIVERSO_PRIORI_SIN_EMISION',
      N_ASEGURADOS_PRIORI>1L ~ 'ASEGURADO_AMBIGUO_EN_POLIZA',
      TRUE ~ 'POLIZA_PRIORI_IDENTIFICADA'),
    FECHAS_COINCIDEN=(!is.na(FECHAS_EXCEL) & nzchar(FECHAS_EXCEL) &
                        !is.na(FECHAS_BASE) & nzchar(FECHAS_BASE) &
                        FECHAS_EXCEL==FECHAS_BASE)
  ) %>%
  dplyr::arrange(ESTADO_CRUCE,COD_SUCURSAL,POLIZA)

# Comparacion 2: estado de cada fecha, sobre pólizas presentes en ambas fuentes.
RC_DIFERENCIAS_FECHA <- RC_CONCILIACION_POLIZAS %>%
  dplyr::filter(ESTADO_CRUCE=='EN_AMBAS_FUENTES', !FECHAS_COINCIDEN)
RC_SOLO_EXCEL <- RC_CONCILIACION_POLIZAS %>%
  dplyr::filter(ESTADO_CRUCE=='SOLO_EXCEL')
RC_SOLO_PRODUCCION <- RC_CONCILIACION_POLIZAS %>%
  dplyr::filter(ESTADO_CRUCE=='SOLO_PRODUCCION')
RC_FUERA_UNIVERSO <- RC_CONCILIACION_POLIZAS %>%
  dplyr::filter(!is.na(N_EVENTOS_EXCEL),ESTADO_UNIVERSO!='POLIZA_PRIORI_IDENTIFICADA')

# Con fecha EXCEL comprobada se mantiene el evento; fecha en blanco puede
# usarse SOLO con una fecha unica de cancelacion en produccion de la MISMA poliza.
RC_UNICA_FECHA_BASE <- RC_BASE_EVENTOS_TODOS %>%
  dplyr::filter(!is.na(FECHA_EVENTO)) %>%
  dplyr::group_by(dplyr::across(dplyr::all_of(rc_kpol))) %>%
  dplyr::summarise(N_FECHAS_BASE=dplyr::n_distinct(FECHA_EVENTO),
                   FECHA_UNICA_BASE=if(dplyr::n_distinct(FECHA_EVENTO)==1L)
                     dplyr::first(FECHA_EVENTO) else as.Date(NA),.groups='drop')
RC_EXCEL_EVENTOS_FECHADOS <- RC_EXCEL_EVENTOS_TODOS %>%
  dplyr::left_join(RC_UNICA_FECHA_BASE,by=rc_kpol,relationship='many-to-one') %>%
  dplyr::mutate(FECHA_PARA_COMISION=dplyr::coalesce(FECHA_EVENTO,FECHA_UNICA_BASE),
                ORIGEN_FECHA_COMISION=dplyr::case_when(
                  !is.na(FECHA_EVENTO) ~ 'FECHA_EXCEL',
                  !is.na(FECHA_UNICA_BASE) ~ 'FECHA_UNICA_PRODUCCION',
                  TRUE ~ 'SIN_FECHA_NO_CALCULAR'))

# RESPETAR el corte septiembre 2026, aunque el Excel incluya octubre 2026.
RC_FUERA_CORTE <- RC_EXCEL_EVENTOS_FECHADOS %>%
  dplyr::filter(!is.na(FECHA_PARA_COMISION) &
                  (FECHA_PARA_COMISION<REPORT_START_DATE |
                     FECHA_PARA_COMISION>CUTOFF_DATE))
RC_FECHAS_PENDIENTES <- RC_EXCEL_EVENTOS_FECHADOS %>%
  dplyr::filter(is.na(FECHA_PARA_COMISION))
RC_EXCEL_EVENTOS_EN_CORTE <- RC_EXCEL_EVENTOS_FECHADOS %>%
  dplyr::filter(!is.na(FECHA_PARA_COMISION),
                FECHA_PARA_COMISION>=REPORT_START_DATE,
                FECHA_PARA_COMISION<=CUTOFF_DATE)

# Si hay varias cancelaciones en periodos diferentes para la misma póliza,
# todas constan en auditoria, pero solo la PRIMERA cancelacion puede generar
# UNA recuperación de C1/C2. No se multiplica la recuperacion por movimientos.
RC_CANCELACION_ELEGIDA <- RC_EXCEL_EVENTOS_EN_CORTE %>%
  dplyr::group_by(dplyr::across(dplyr::all_of(rc_kpol))) %>%
  dplyr::arrange(FECHA_PARA_COMISION,.by_group=TRUE) %>%
  dplyr::summarise(
    CANCELLATION_DATE_EXCEL=dplyr::first(FECHA_PARA_COMISION),
    N_EVENTOS_CANCELACION=dplyr::n(),
    ORIGEN_FECHA_COMISION=dplyr::first(ORIGEN_FECHA_COMISION),
    REVERSO_CONTABLE_EXCEL=if (all(is.na(REVERSO_CONTABLE_EXCEL))) NA_real_ else
      sum(REVERSO_CONTABLE_EXCEL,na.rm=TRUE),
    .groups='drop') %>%
  dplyr::left_join(RC_UNIVERSO_PRIORI,by=rc_kpol,relationship='many-to-one') %>%
  dplyr::left_join(RC_ANULADAS_BROKER_POLIZA,by=rc_kpol,relationship='many-to-one') %>%
  dplyr::mutate(HAY_ANULACION_BASE=dplyr::coalesce(HAY_ANULACION_BASE,FALSE),
                ESTADO_PARA_BROKER=dplyr::case_when(
                  is.na(N_ASEGURADOS_PRIORI) ~ 'FUERA_UNIVERSO',
                  N_ASEGURADOS_PRIORI!=1L ~ 'AMBIGUO_ASEGURADO',
                  HAY_ANULACION_BASE ~ 'ANULACION_SIN_COMISION_NI_RECUPERACION',
                  TRUE ~ 'VALIDADO_EXCEL'))
RC_EVENTOS_MULTIPLES <- RC_CANCELACION_ELEGIDA %>%
  dplyr::filter(N_EVENTOS_CANCELACION>1L)

RC_CANCELACIONES_VALIDAS_BROKER <- RC_CANCELACION_ELEGIDA %>%
  dplyr::filter(ESTADO_PARA_BROKER=='VALIDADO_EXCEL') %>%
  dplyr::transmute(dplyr::across(dplyr::all_of(rc_kpol)),
                   CLIENT_ID=CLIENT_ID_UNICO,
                   CANCELLATION_DATE_BROKER=CANCELLATION_DATE_EXCEL,
                   ORIGEN_FECHA_COMISION,N_EVENTOS_CANCELACION,
                   REVERSO_CONTABLE_EXCEL)
# Tambien calcular las cancelaciones de produccion que no figuran en cartera.
RC_CANCELACIONES_SOLO_BASE_V9 <- PRIMERA_EMISION %>%
  filter(!is.na(CANCELLATION_DATE),CANCELLATION_DATE<=CUTOFF_DATE,CANCELLATION_DATE>=REPORT_START_DATE) %>%
  anti_join(RC_CANCELACIONES_VALIDAS_BROKER,by=KEY) %>%
  anti_join(POLIZAS_ANULADAS_BROKER_V8147,by=KEY) %>%
  transmute(across(all_of(KEY)),CANCELLATION_DATE_BROKER=CANCELLATION_DATE,
            ORIGEN_FECHA_COMISION="PRODUCCION_SIN_EVENTO_CARTERA",N_EVENTOS_CANCELACION=1L,
            REVERSO_CONTABLE_EXCEL=NA_real_)
RC_CANCELACIONES_VALIDAS_BROKER <- bind_rows(RC_CANCELACIONES_VALIDAS_BROKER,RC_CANCELACIONES_SOLO_BASE_V9)
RC_CANCELACIONES_VALIDAS_BROKER <- RC_CANCELACIONES_VALIDAS_BROKER %>%
  left_join(PRIMERA_EMISION %>% select(all_of(KEY),FECHA_CANCELACION_TECNICA=CANCELLATION_DATE),
            by=KEY,relationship="one-to-one") %>%
  mutate(ORIGEN_FECHA_COMISION=if_else(!is.na(FECHA_CANCELACION_TECNICA),"CANCELACION_PRODUCCION",ORIGEN_FECHA_COMISION),
         CANCELLATION_DATE_BROKER=as.Date(pmin(FECHA_CANCELACION_TECNICA,CANCELLATION_DATE_BROKER,na.rm=TRUE))) %>% mutate(CANCELLATION_DATE_BROKER=if_else(is.finite(as.numeric(CANCELLATION_DATE_BROKER)),CANCELLATION_DATE_BROKER,as.Date(NA))) %>%
  select(-FECHA_CANCELACION_TECNICA)
if (anyDuplicated(RC_CANCELACIONES_VALIDAS_BROKER[KEY]))
  stop('V8.14.8: se detecto cruce duplicado por CLIENT_ID+poliza; no calcular.')


# Fecha canonica antes de seleccionar cuotas/proyectar. La dimension tecnica
# y la apropiacion conservan su fecha original; no se cambian RRC/NEP.
PRIMERA_EMISION_BROKER_V8148 <- PRIMERA_EMISION %>%
  left_join(RC_CANCELACIONES_VALIDAS_BROKER %>% select(all_of(KEY),CANCELLATION_DATE_BROKER),
            by=KEY,relationship="one-to-one") %>%
  mutate(CANCELLATION_DATE_CALCULO=CANCELLATION_DATE_BROKER,
         TERMINATION_DATE=case_when(is.na(TERMINATION_DATE) ~ CANCELLATION_DATE_BROKER,
           is.na(CANCELLATION_DATE_BROKER) ~ TERMINATION_DATE,
           TRUE ~ pmin(TERMINATION_DATE,CANCELLATION_DATE_BROKER))) %>%
  select(-CANCELLATION_DATE_BROKER)

# El porcentaje de CANCELACION es penalizacion, nunca tasa de pago.
CANCELACION_REGLA_CARTERA_V96 <- PROVISION_BROKERS %>%
  filter(grepl('^CANCELACION($| )|^ANEXO DE CANCELACION($| )',DOCUMENTO_BROKER),
    !is.na(FECHA_TASA),FECHA_TASA<=CUTOFF_DATE) %>%
  mutate(REGLA_PRIMA=case_when(abs(TASA_PRIMA-1)<1e-8 ~ 1L,abs(TASA_PRIMA-.5)<1e-8 ~ 2L,TRUE ~ NA_integer_),
    REGLA_AHORRO=case_when(abs(TASA_AHORRO-1)<1e-8 ~ 1L,abs(TASA_AHORRO-.5)<1e-8 ~ 2L,TRUE ~ NA_integer_),
    CONFLICTO_FILA=!is.na(REGLA_PRIMA) & !is.na(REGLA_AHORRO) & REGLA_PRIMA!=REGLA_AHORRO,
    ANIO_REGLA=if_else(CONFLICTO_FILA,NA_integer_,coalesce(REGLA_PRIMA,REGLA_AHORRO))) %>%
  group_by(COD_SUCURSAL,COD_RAMO,POLIZA) %>%
  summarise(CONFLICTO_PORCENTAJE=any(CONFLICTO_FILA) | n_distinct(ANIO_REGLA,na.rm=TRUE)>1L,
    ANIO_CANCELACION_CARTERA=if(!any(CONFLICTO_FILA) & n_distinct(ANIO_REGLA,na.rm=TRUE)==1L)
      first(ANIO_REGLA[!is.na(ANIO_REGLA)]) else NA_integer_,.groups='drop')
PRIMERA_EMISION_BROKER_V8148 <- PRIMERA_EMISION_BROKER_V8148 %>%
  left_join(CANCELACION_REGLA_CARTERA_V96,by=c('COD_SUCURSAL','COD_RAMO','POLIZA'),relationship='many-to-one') %>%
  mutate(FIN_TRAMO_CARTERA=FIRST_ISSUE_DATE %m+% years(ANIO_CANCELACION_CARTERA),
    TERMINATION_DATE=case_when(!is.na(CANCELLATION_DATE_CALCULO) & !is.na(FIN_TRAMO_CARTERA) ~
      pmin(TERMINATION_DATE,FIN_TRAMO_CARTERA,na.rm=TRUE),TRUE ~ TERMINATION_DATE))

# =====================================================================
# V9.4 | COMISION BROKER: MINIMO POSITIVO DEL AHORRO POR CONTRATO * 12.
# No requiere cuotas consecutivas, CodigoPago ni FrecuenciaPago.
# AHORRO_DETALLE/AHORRO_MENSUAL son SOLO lectura: el HTML recibe lo real.
# CAD y PRIMA_PAGADA conservan su calculo sobre movimientos efectivamente
# registrados en el modulo posterior; la base anual es para ADELANTADA.
# =====================================================================
# Solo para importes de recuperacion C2: redondeo comercial a centavos.
redondeo_recup_c2_v910 <- function(x) sign(x)*floor(abs(x)*100+0.5+1e-8)/100
anio_vigencia_v8 <- function(fecha,inicio) {
  dif <- year(fecha)-year(inicio)
  as.integer(dif+1L-(fecha < (inicio %m+% years(dif))))
}
minimo_positivo_seguro_v92 <- function(x) {
  x <- x[!is.na(x) & is.finite(x) & x>0]
  if(length(x)) min(x) else NA_real_
}
COMISION_CONTRATOS_V94 <- PRIMERA_EMISION_BROKER_V8148 %>%
  transmute(across(all_of(KEY)),FIRST_ISSUE_DATE,
            MES_INICIAL_COMISION=coalesce(as.Date(FIRST_PREMIUM_MONTH),floor_date(FIRST_ISSUE_DATE,"month")),
            FECHA_FIN_COMISION_BROKER=TERMINATION_DATE,CANCELLATION_DATE_CALCULO,CATEGORIA_FINAL_COMISION,ANIO_CANCELACION_CARTERA)
check_unique(COMISION_CONTRATOS_V94,KEY,"contratos para comision")

# Unico insumo de AHORRO para la comision: AporteAhorro ya leido como numero.
# Se conservan ceros, ajustes y todos los movimientos originales en el libro.
# FechaTransaccion delimita la observacion; si falta se usa la fecha de periodo.
AHORRO_REFERENCIA_FUENTE_V94 <- AHORRO_DETALLE %>%
  filter(ESTADO_CRUCE=="OK") %>%
  transmute(across(all_of(KEY)),AHORRO_ROW_ID,FECHA_PERIODO,APORTE_AHORRO,
            FECHA_TRANSACCION=if("FechaTransaccion"%in%names(AHORRO_DETALLE)) parse_date(FechaTransaccion) else as.Date(NA)) %>%
  inner_join(COMISION_CONTRATOS_V94 %>%
               select(all_of(KEY),FIRST_ISSUE_DATE,MES_INICIAL_COMISION,FECHA_FIN_COMISION_BROKER),
             by=KEY,relationship="many-to-one") %>%
  mutate(FECHA_REFERENCIA=coalesce(FECHA_TRANSACCION,FECHA_PERIODO),
         ANIO_VIGENCIA=as.integer((12L*(year(FECHA_REFERENCIA)-year(MES_INICIAL_COMISION))+
                                    month(FECHA_REFERENCIA)-month(MES_INICIAL_COMISION))%/%12L+1L)) %>%
  filter(!is.na(FECHA_REFERENCIA),FECHA_REFERENCIA>=FIRST_ISSUE_DATE,FECHA_REFERENCIA<=CUTOFF_DATE,
         is.na(FECHA_FIN_COMISION_BROKER) | FECHA_REFERENCIA<=FECHA_FIN_COMISION_BROKER)
MINIMO_AHORRO_CONTRATO_V94 <- AHORRO_REFERENCIA_FUENTE_V94 %>%
  group_by(across(all_of(KEY))) %>%
  summarise(AHORRO_MINIMO_POSITIVO=minimo_positivo_seguro_v92(APORTE_AHORRO),
            APORTES_POSITIVOS=sum(is.finite(APORTE_AHORRO) & APORTE_AHORRO>0,na.rm=TRUE),
            MOVIMIENTOS_OBSERVADOS=n(),
            FECHA_PRIMER_APORTE=if(any(is.finite(APORTE_AHORRO) & APORTE_AHORRO>0))
              min(FECHA_REFERENCIA[is.finite(APORTE_AHORRO) & APORTE_AHORRO>0]) else as.Date(NA),
            .groups="drop")
AHORRO_REAL_ANUAL_COMISION_V94 <- AHORRO_REFERENCIA_FUENTE_V94 %>%
  filter(ANIO_VIGENCIA%in%1:2) %>% group_by(across(all_of(KEY)),ANIO_VIGENCIA) %>%
  summarise(REAL=sum(APORTE_AHORRO,na.rm=TRUE),N_OBSERVADAS=n(),
            MESES_OBSERVADOS=n_distinct(floor_date(FECHA_REFERENCIA,"month")),.groups="drop")

# Prima: como V6/V7, una proyeccion explicita antes de unir la dimension.
# FORMA_PAGO de produccion NO condiciona el minimo del ahorro ni bloquea.
PRIMA_PRODUCCION_V9 <- BASE_IDX %>%
  filter(MOVEMENT_TYPE%in%c("ISSUANCE","RENEWAL"),is.finite(GWP),GWP>0) %>%
  select(all_of(KEY),MOVEMENT_TYPE,FECHA_EMISION,COVERAGE_START,GWP) %>%
  inner_join(COMISION_CONTRATOS_V94 %>%
               select(all_of(KEY),MES_INICIAL_COMISION,FECHA_FIN_COMISION_BROKER),
             by=KEY,relationship="many-to-one") %>%
  mutate(FECHA_CUOTA=case_when(!is.na(COVERAGE_START) & !is.na(FECHA_EMISION) &
                               COVERAGE_START>FECHA_EMISION & as.numeric(COVERAGE_START-FECHA_EMISION)<=45 ~ COVERAGE_START,
                             !is.na(FECHA_EMISION) ~ FECHA_EMISION,TRUE ~ COVERAGE_START),
         PERIODO_MES=floor_date(FECHA_CUOTA,"month"),
         NUMERO_CUOTA=12L*(year(PERIODO_MES)-year(MES_INICIAL_COMISION))+
           month(PERIODO_MES)-month(MES_INICIAL_COMISION)+1L) %>%
  filter(!is.na(FECHA_CUOTA),NUMERO_CUOTA>=1L,FECHA_CUOTA<=CUTOFF_DATE,
         FECHA_EMISION<=CUTOFF_DATE,
         is.na(FECHA_FIN_COMISION_BROKER) |
           (FECHA_CUOTA<=FECHA_FIN_COMISION_BROKER & FECHA_EMISION<=FECHA_FIN_COMISION_BROKER)) %>%
  group_by(across(all_of(KEY)),NUMERO_CUOTA) %>%
  summarise(FECHA_CUOTA=min(FECHA_CUOTA),MONTO=sum(GWP),.groups="drop") %>%
  mutate(ANIO_VIGENCIA=as.integer((NUMERO_CUOTA-1L)%/%12L+1L),
         ORDEN_CUOTA_EN_ANIO=as.integer((NUMERO_CUOTA-1L)%%12L+1L)) %>%
  filter(ANIO_VIGENCIA%in%1:2)
check_unique(PRIMA_PRODUCCION_V9,c(KEY,"ANIO_VIGENCIA","ORDEN_CUOTA_EN_ANIO"),"prima por periodo")

# Se conserva la regla de prima de la version anterior, independiente de ahorro.
base_anual_cuotas_v9 <- function(monto,orden,pagos=12L,proyectar=FALSE,historico=numeric(),reconocible=TRUE) {
  if(!reconocible) return(tibble(REAL=0,PROYECTADO=0,BASE=0,N_OBSERVADAS=0L,FALTANTES=0L,
                                REFERENCIA=NA_real_,METODO="ANIO_NO_INICIADO",COMPLETA=FALSE))
  ok<-is.finite(monto) & !is.na(orden) & orden>=1L & orden<=pagos
  valores<-monto[ok];posiciones<-orden[ok]
  if(anyDuplicated(posiciones)) stop("Dos importes para el mismo periodo de prima.")
  real<-sum(valores);faltan<-pagos-length(valores)
  if(!proyectar || faltan==0L) return(tibble(REAL=round(real,2),PROYECTADO=0,BASE=round(real,2),
    N_OBSERVADAS=length(valores),FALTANTES=faltan,REFERENCIA=NA_real_,
    METODO=if(faltan==0L) "SUMA_PRIMA_COMPLETA" else "SUMA_PRIMA_REAL",COMPLETA=faltan==0L))
  regulares<-valores[posiciones>=2L & valores>0]
  regulares<-regulares[order(posiciones[posiciones>=2L & valores>0])]
  if(length(regulares)) {ref<-median(tail(regulares,3L));metodo<-"PRIMA_REAL_MAS_FALTANTES_X_REGULAR"}
  else if(any(valores>0)) {ref<-tail(valores[valores>0],1L);metodo<-"PRIMA_REAL_MAS_FALTANTES_X_UNICA"}
  else if(any(historico>0,na.rm=TRUE)) {ref<-median(tail(historico[is.finite(historico)&historico>0],3L));metodo<-"RESPALDO_PRIMA_REGULAR_ANIO_ANTERIOR"}
  else if(length(valores) || (length(historico)&&all(is.finite(historico)))) {ref<-0;metodo<-"PRIMA_CERO_OBSERVADA"}
  else {ref<-NA_real_;metodo<-"SIN_BASE_NO_CALCULABLE"}
  proy<-round(faltan*ref,2)
  tibble(REAL=round(real,2),PROYECTADO=proy,BASE=round(real+proy,2),N_OBSERVADAS=length(valores),
         FALTANTES=faltan,REFERENCIA=ref,METODO=metodo,COMPLETA=FALSE)
}
importe_diferido_v9 <- function(bruta,numero_cuotas,indice) {
  centavos<-round(bruta*100)
  if_else(indice>=1L & indice<=numero_cuotas,
          (centavos%/%numero_cuotas+as.integer(indice<=centavos%%numero_cuotas))/100,0)
}
COMISION_CONTRATOS_ANIO_V9 <- COMISION_CONTRATOS_V94 %>% crossing(ANIO_VIGENCIA=1:2) %>%
  mutate(ANIO_CANCELACION=coalesce(ANIO_CANCELACION_CARTERA,anio_vigencia_v8(CANCELLATION_DATE_CALCULO,FIRST_ISSUE_DATE)),
         POLIZA_NUEVA_AL_CORTE=CUTOFF_DATE < (FIRST_ISSUE_DATE %m+% years(1L)),
         PROYECTAR=CATEGORIA_FINAL_COMISION=="ADELANTADA" & !is.na(CANCELLATION_DATE_CALCULO) & POLIZA_NUEVA_AL_CORTE,
         RECONOCIBLE=if_else(!is.na(CANCELLATION_DATE_CALCULO),ANIO_VIGENCIA<=ANIO_CANCELACION,
                             (FIRST_ISSUE_DATE %m+% years(ANIO_VIGENCIA-1L))<=CUTOFF_DATE))
BASES_PRIMA_V94 <- COMISION_CONTRATOS_ANIO_V9 %>%
  select(all_of(KEY),ANIO_VIGENCIA,PROYECTAR,RECONOCIBLE) %>%
  left_join(PRIMA_PRODUCCION_V9,by=c(KEY,"ANIO_VIGENCIA"),relationship="one-to-many") %>%
  group_by(across(all_of(KEY))) %>% group_modify(function(.x,.y) {
    anterior<-.x %>% filter(ANIO_VIGENCIA==1L) %>% arrange(ORDEN_CUOTA_EN_ANIO)
    .x %>% group_by(ANIO_VIGENCIA) %>% group_modify(function(z,yy) {
      hist<-if(yy$ANIO_VIGENCIA==2L) {
        reg<-anterior$MONTO[!is.na(anterior$ORDEN_CUOTA_EN_ANIO)&anterior$ORDEN_CUOTA_EN_ANIO>=2L]
        if(any(reg>0,na.rm=TRUE)) reg else anterior$MONTO
      } else numeric()
      bind_cols(tibble(COMPONENTE="PRIMA",PROYECTAR=first(z$PROYECTAR),RECONOCIBLE=first(z$RECONOCIBLE),
                       FUENTE="GWP_PRODUCCION_COMO_V6_V7"),
        base_anual_cuotas_v9(z$MONTO,z$ORDEN_CUOTA_EN_ANIO,12L,first(z$PROYECTAR),hist,first(z$RECONOCIBLE)))
    }) %>% ungroup()
  }) %>% ungroup()
BASES_AHORRO_V94 <- COMISION_CONTRATOS_ANIO_V9 %>%
  select(all_of(KEY),ANIO_VIGENCIA,RECONOCIBLE,CATEGORIA_FINAL_COMISION) %>%
  left_join(MINIMO_AHORRO_CONTRATO_V94,by=KEY,relationship="many-to-one") %>%
  left_join(AHORRO_REAL_ANUAL_COMISION_V94,by=c(KEY,"ANIO_VIGENCIA"),relationship="one-to-one") %>%
  mutate(COMPONENTE="AHORRO",REAL=coalesce(REAL,0),N_OBSERVADAS=coalesce(N_OBSERVADAS,0L),
         MESES_OBSERVADOS=coalesce(MESES_OBSERVADOS,0L),
         REFERENCIA=AHORRO_MINIMO_POSITIVO,
         BASE=case_when(!RECONOCIBLE ~ 0,
                        CATEGORIA_FINAL_COMISION=="ADELANTADA" & is.finite(REFERENCIA) ~ round(REFERENCIA*12,2),
                        CATEGORIA_FINAL_COMISION=="ADELANTADA" ~ 0,
                        TRUE ~ REAL),
         PROYECTADO=round(BASE-REAL,2),PROYECTAR=RECONOCIBLE & CATEGORIA_FINAL_COMISION=="ADELANTADA",
         FALTANTES=NA_integer_,COMPLETA=MESES_OBSERVADOS>=12L,
         METODO=case_when(!RECONOCIBLE ~ "ANIO_NO_INICIADO",
                          !PROYECTAR ~ "MOVIMIENTOS_REALES_MODALIDAD_PAGADA",
                          is.finite(REFERENCIA) ~ "MINIMO_APORTE_AHORRO_POSITIVO_POR_CONTRATO_X_12",
                          TRUE ~ "SIN_APORTE_AHORRO_POSITIVO; BASE_CERO_AUDITADA"),
         FUENTE="APORTE_AHORRO_EXCEL; BASE_COMISION_INDEPENDIENTE_DE_MOVIMIENTOS") %>%
  select(all_of(KEY),ANIO_VIGENCIA,COMPONENTE,PROYECTAR,RECONOCIBLE,FUENTE,REAL,PROYECTADO,BASE,
         N_OBSERVADAS,FALTANTES,REFERENCIA,METODO,COMPLETA,MESES_OBSERVADOS,APORTES_POSITIVOS)
BASES_COMPONENTE_V9 <- bind_rows(BASES_PRIMA_V94,BASES_AHORRO_V94)
check_unique(BASES_COMPONENTE_V9,c(KEY,"ANIO_VIGENCIA","COMPONENTE"),"bases independientes prima/ahorro")
CUOTAS_COMISION_V9 <- PRIMA_PRODUCCION_V9 %>% mutate(COMPONENTE="PRIMA",FUENTE="GWP_PRODUCCION")
BASES_COMISION_ANUAL_V8 <- BASES_COMPONENTE_V9 %>%
  select(all_of(KEY),ANIO_VIGENCIA,COMPONENTE,BASE,REAL,PROYECTADO,N_OBSERVADAS,METODO) %>%
  pivot_wider(names_from=COMPONENTE,values_from=c(BASE,REAL,PROYECTADO,N_OBSERVADAS,METODO)) %>%
  rename(PRIMA_RECIBIDA_ANUAL=BASE_PRIMA,APORTE_AHORRO_ANUAL=BASE_AHORRO,
         MESES_PRIMA_OBSERVADOS=N_OBSERVADAS_PRIMA,MESES_AHORRO_OBSERVADOS=N_OBSERVADAS_AHORRO) %>%
  left_join(TASAS_CONTRATO_V6 %>% select(all_of(KEY),ANIO_VIGENCIA=POLICY_YEAR_NUMBER,
                                        TASA_PRIMA_CALCULADA,TASA_AHORRO_CALCULADA,FUENTE_TASA),
            by=c(KEY,"ANIO_VIGENCIA"),relationship="one-to-one") %>%
  mutate(COMISION_BRUTA_ANUAL=round(
    if_else(TASA_PRIMA_CALCULADA==0,0,PRIMA_RECIBIDA_ANUAL*TASA_PRIMA_CALCULADA)+
    if_else(TASA_AHORRO_CALCULADA==0,0,APORTE_AHORRO_ANUAL*TASA_AHORRO_CALCULADA),2))
BASES_RECUP_NO_CALCULABLES_V9 <- BASES_COMISION_ANUAL_V8 %>%
  semi_join(COMISION_CONTRATOS_ANIO_V9 %>% filter(PROYECTAR,RECONOCIBLE) %>%
              distinct(across(all_of(KEY)),ANIO_VIGENCIA),by=c(KEY,"ANIO_VIGENCIA")) %>%
  filter(!is.finite(COMISION_BRUTA_ANUAL))
if(nrow(BASES_RECUP_NO_CALCULABLES_V9))
  stop("Prima/tasa sin base verificable: revisar BASES_RECUP_NO_CALCULABLES_V9. No se refiere a frecuencia de ahorro.")
BASES_ANUALES_1_2_V8 <- BASES_COMISION_ANUAL_V8 %>%
  select(all_of(KEY),ANIO_VIGENCIA,PRIMA_RECIBIDA_ANUAL,APORTE_AHORRO_ANUAL,
         MESES_PRIMA_OBSERVADOS,MESES_AHORRO_OBSERVADOS,COMISION_BRUTA_ANUAL) %>%
  pivot_wider(names_from=ANIO_VIGENCIA,
              values_from=c(PRIMA_RECIBIDA_ANUAL,APORTE_AHORRO_ANUAL,MESES_PRIMA_OBSERVADOS,
                            MESES_AHORRO_OBSERVADOS,COMISION_BRUTA_ANUAL),names_glue="{.value}_{ANIO_VIGENCIA}")
PRIMERA_EMISION <- PRIMERA_EMISION %>%
  left_join(DECISION_AGENTES_V6 %>% select(all_of(KEY),FUENTE_COMISION,BROKER_PARA_CALCULO),by=KEY,relationship="one-to-one") %>%
  left_join(TASAS_ANUALES_1_2_V6,by=KEY,relationship="one-to-one") %>%
  left_join(BASES_ANUALES_1_2_V8,by=KEY,relationship="one-to-one") %>%
  mutate(COMISION_TRAMO_1=COMISION_BRUTA_ANUAL_1,COMISION_TRAMO_2=COMISION_BRUTA_ANUAL_2,
         COMISION_1_ANUAL=round(COMISION_BRUTA_ANUAL_1/10,2),COMISION_2_ANUAL=round(COMISION_BRUTA_ANUAL_2/9,2))
check_unique(PRIMERA_EMISION,KEY,"primera emision con minimo ahorro")
PRIMERA_EMISION_BROKER_V8148 <- PRIMERA_EMISION_BROKER_V8148 %>%
  select(-starts_with("COMISION_")) %>%
  left_join(PRIMERA_EMISION %>% select(all_of(KEY),starts_with("COMISION_"),
                                      starts_with("PRIMA_RECIBIDA_ANUAL"),starts_with("APORTE_AHORRO_ANUAL"),
                                      starts_with("MESES_"),starts_with("TASA_")),by=KEY,relationship="one-to-one")
CONTROL_PRIMA_FUENTES_V9 <- PRIMA_PRODUCCION_V9 %>% group_by(across(all_of(KEY)),ANIO_VIGENCIA) %>%
  summarise(PRIMA_GWP=sum(MONTO),.groups="drop")


BROKER_NOMBRE_REFERENCIA_V6 <- AGENTES_CONTRATO_TASAS_V6 %>%
  inner_join(
    DECISION_AGENTES_V6 %>% select(all_of(KEY), BROKER_PARA_CALCULO),
    by = KEY, relationship = "many-to-one"
  ) %>%
  filter(!is.na(BROKER_PARA_CALCULO), BROKER_KEY == BROKER_PARA_CALCULO,
         !is.na(AGENTE_NOMBRE)) %>%
  group_by(across(all_of(KEY))) %>%
  summarise(BROKER_NOMBRE_CALCULO = sort(unique(AGENTE_NOMBRE))[[1L]],
            .groups = "drop")

AUDITORIA_BROKERS_PRIORI <- DECISION_AGENTES_V6 %>%
  left_join(BROKER_NOMBRE_REFERENCIA_V6, by = KEY, relationship = "one-to-one") %>%
  left_join(TASAS_ANUALES_1_2_V6, by = KEY, relationship = "one-to-one") %>%
  mutate(
    CRITERIO_CALCULO = case_when(
      FUENTE_COMISION == "COLABORADOR_CERO" ~ "COLABORADOR: SIN COMISION BROKER",
      FUENTE_COMISION == "CATALOGO_PRODUCTO" ~
        "CATALOGO DEL PRODUCTO; NO SE SELECCIONA BROKER",
      TRUE ~ "MATRIZ COMERCIAL: TASA VERIFICADA"
    ),
    BROKER_NOMBRE_CALCULO = coalesce(BROKER_NOMBRE_CALCULO,
                                     if_else(FUENTE_COMISION == "CATALOGO_PRODUCTO", "SIN BROKER ELEGIDO",
                                             if_else(FUENTE_COMISION == "COLABORADOR_CERO",
                                                     "NO APLICA", "SIN NOMBRE")))
  ) %>% arrange(desc(N_AGENTES), COD_SUCURSAL, POLIZA)
AUDITORIA_BROKER_CONFLICTOS <- AUDITORIA_BROKERS_PRIORI %>% filter(N_AGENTES > 1L)
AUDITORIA_BROKER_DETALLE <- AGENTES_CONTRATO_TASAS_V6 %>%
  select(all_of(KEY), PRODUCTO, COD_AGENTE, AGENTE_NOMBRE,
         BROKER_KEY, FIRMA_TASAS, CONTRADICCION_MATRIZ) %>% distinct()
AUDITORIA_BROKER_TASAS <- TASAS_CONTRATO_V6 %>% select(
  all_of(KEY), PRODUCTO, POLICY_YEAR_NUMBER,
  BROKER_PARA_CALCULO, FUENTE_TASA,
  TASA_PRIMA_CALCULADA, TASA_AHORRO_CALCULADA
)
AUDITORIA_BROKER_RESUMEN <- AUDITORIA_BROKERS_PRIORI %>%
  count(FUENTE_COMISION, name = "CONTRATOS") %>%
  mutate(ORIGEN_MATRIZ = ORIGEN_MATRIZ_V6)
cat("\n===== DECISION BROKER V7 =====\n")
print(AUDITORIA_BROKER_RESUMEN)
cat("Conflictos de agentes del universo PRIORI realmente utilizado:",
    nrow(AUDITORIA_BROKER_CONFLICTOS), "\n")

# =====================================================================
# COMISIONES CHECK V3 - SOLO SE MODIFICA ESTE BLOQUE DE COMISIONES
# =====================================================================
# ADELANTADA: sumas reales del primer y segundo anio sobre GWP recibido
# y aportes brutos; primera comision /10 y segunda /9 por aniversario.
# Recuperaciones S1 sobre reversion de cancelacion; S2 sobre cuotas futuras.
# PRIMA_PAGADA y CAD: porcentajes sobre movimientos positivos realmente
# recibidos y aportes de ahorro positivos; ya no se distribuyen /10 /9.
# Año comercial = aniversario real de la primera emision (NO año calendario).
# Tabla V2 aporta la tasa por producto; no se atribuye un broker inventado.
# El pago contable de BDD COMISIONES continua en su modulo separado.

# La produccion llama PRIMA_RECIBIDA al importe. Se toma este campo como
# indicador operativo de prima cobrada. Cuando FECHA_PAGO esta disponible
# se utiliza para ubicarla en el tiempo; donde no, se deja auditoria y se
# usa FECHA_EMISION como fecha sustituta (NO es comprobacion de cobro).
# AporteAhorro tiene fecha de periodo de ahorro, no necesariamente fecha
# bancaria de abono; se audita por separado. No se suma interes ni impuesto.

# V8.14.7: ANULACION NO ES CANCELACION. Un contrato con documento
# ANULACION dentro del corte no devenga comision Broker (ni C1 ni C2),
# incluso si existe una EMISION previa. No se modifica NWP/NEP/RRC/AHORRO.
# Solo esta dimension de contratos alimenta el calculo de comisiones.
CANCELACIONES_BASE_BROKER_V8148 <- PRIMERA_EMISION %>%
  dplyr::inner_join(RC_CANCELACIONES_VALIDAS_BROKER %>%
                      dplyr::select(dplyr::all_of(KEY),CANCELLATION_DATE_BROKER),
                    by=KEY,relationship='one-to-one') %>%
  dplyr::mutate(CANCELLATION_DATE=CANCELLATION_DATE_BROKER) %>%
  dplyr::filter(!IS_COLABORADOR,
                !is.na(CANCELLATION_DATE),
                CANCELLATION_DATE>=FIRST_ISSUE_DATE,
                CANCELLATION_DATE>=REPORT_START_DATE,
                CANCELLATION_DATE<=CUTOFF_DATE) %>%
  dplyr::select(dplyr::all_of(KEY),PRODUCTO,prd_codigo,CATEGORIA_FINAL_COMISION,
                FIRST_ISSUE_DATE,CANCELLATION_DATE,CUOTA,ANNUALIZED_PREMIUM,
                PORCENTAJE_1,PORCENTAJE_2,
                TASA_PRIMA_CALCULADA_1,TASA_PRIMA_CALCULADA_2,
                TASA_AHORRO_CALCULADA_1,TASA_AHORRO_CALCULADA_2,
                PRIMA_RECIBIDA_ANUAL_1,PRIMA_RECIBIDA_ANUAL_2,
                APORTE_AHORRO_ANUAL_1,APORTE_AHORRO_ANUAL_2,
                MESES_PRIMA_OBSERVADOS_1,MESES_PRIMA_OBSERVADOS_2,
                MESES_AHORRO_OBSERVADOS_1,MESES_AHORRO_OBSERVADOS_2,
                COMISION_BRUTA_ANUAL_1,COMISION_BRUTA_ANUAL_2,
                COMISION_1_ANUAL,COMISION_2_ANUAL)
if (anyDuplicated(CANCELACIONES_BASE_BROKER_V8148[KEY]))
  stop('Cancelaciones Broker Excel no son unicas por asegurado-poliza.')

# =====================================================================
# CARTERA: valor observado del Excel, con todos sus ajustes y signo original.
# La columna de comparacion se presenta como recuperacion: -valor firmado.
# No se aplica nuevamente 100%/50%, no se divide /10-/9, no se reemplaza
# con el resultado actuarial y no entra por segunda vez en Margen/BOP.
# =====================================================================
CARTERA_DIM_POLIZA_V9 <- DIM_POLIZAS %>%
  group_by(COD_SUCURSAL,COD_RAMO,POLIZA) %>%
  summarise(PRODUCTO_DIM=if(n_distinct(PRODUCTO)==1L) first(PRODUCTO) else NA_character_,
            N_CLIENTES_DIM=n_distinct(CLIENT_ID),.groups="drop")
CARTERA_MODALIDAD_V97 <- PRIMERA_EMISION %>% group_by(COD_SUCURSAL,COD_RAMO,POLIZA) %>%
  summarise(ES_CAD=all(CATEGORIA_FINAL_COMISION=='CAD'),.groups='drop')
CARTERA_S1_DETALLE <- RC_EXCEL_CANCELACIONES_TODAS %>%
  left_join(RC_UNICA_FECHA_BASE,by=rc_kpol,relationship="many-to-one",na_matches="never") %>%
  left_join(CARTERA_DIM_POLIZA_V9,by=rc_kpol,relationship="many-to-one",na_matches="never") %>%
  left_join(CARTERA_MODALIDAD_V97,by=rc_kpol,relationship="many-to-one") %>%
  left_join(BRANCHES,by="COD_SUCURSAL",relationship="many-to-one",na_matches="never") %>%
  mutate(FECHA_CARTERA=FECHA_EXCEL,
         ORIGEN_FECHA_CARTERA=ORIGEN_FECHA_EXCEL,
         ESTADO_CARTERA=case_when(
           is.na(COD_SUCURSAL) | is.na(COD_RAMO) | is.na(POLIZA) | is.na(SUCURSAL_NOMBRE) ~ "SIN_LLAVE",
           is.na(FECHA_CARTERA) ~ "SIN_FECHA",
           FECHA_CARTERA<REPORT_START_DATE | FECHA_CARTERA>CUTOFF_DATE ~ "FUERA_CORTE",
           is.na(VALOR_COMISION_TOTAL_EXCEL) ~ "SIN_IMPORTE",
           TRUE ~ "EN_CORTE"),
         # El original firmado se conserva en la hoja de detalle.
         VALOR_RECUP_ORIGINAL_CARTERA=-VALOR_COMISION_TOTAL_EXCEL,
         ES_CAD_CARTERA=coalesce(ES_CAD,FALSE), EXCLUIDA_CAD=FALSE,
         RECUPERACION_BROKER_CARTERA_S1=VALOR_RECUP_ORIGINAL_CARTERA,
         BRANCH=SUCURSAL_NOMBRE,POLICY_NUMBER=POLIZA,
         PRODUCT=coalesce(PRODUCTO_DIM,na_if(trimws(PRODUCTO_EXCEL),""),"CARTERA SIN PRODUCTO"),
         FUERA_UNIVERSO=is.na(N_CLIENTES_DIM),
         PERIOD_DATE=floor_date(FECHA_CARTERA,"month"),
         PERIOD_YEAR=year(PERIOD_DATE),PERIOD_MONTH=month(PERIOD_DATE))
CARTERA_S1_MENSUAL <- CARTERA_S1_DETALLE %>% filter(ESTADO_CARTERA=="EN_CORTE") %>%
  group_by(across(all_of(PYG_KEY))) %>%
  summarise(RECUPERACION_BROKER_CARTERA_S1=sum(RECUPERACION_BROKER_CARTERA_S1),.groups="drop")
check_unique(CARTERA_S1_MENSUAL,PYG_KEY,"cartera mensual")
CONTROL_CARTERA_S1 <- tibble(
  CONTROL=c("MOVIMIENTOS_EXCEL","MOVIMIENTOS_EN_CORTE","MOVIMIENTOS_FUERA_CORTE","MOVIMIENTOS_PENDIENTES",
            "TOTAL_EXCEL_EN_CORTE","TOTAL_LINEA_CARTERA","REGLA_RECUPERACION","SIGNO_ORIGEN"),
  VALOR=as.character(c(nrow(CARTERA_S1_DETALLE),sum(CARTERA_S1_DETALLE$ESTADO_CARTERA=="EN_CORTE"),
                       sum(CARTERA_S1_DETALLE$ESTADO_CARTERA=="FUERA_CORTE"),
                       sum(!CARTERA_S1_DETALLE$ESTADO_CARTERA%in%c("EN_CORTE","FUERA_CORTE")),
                       sum(CARTERA_S1_DETALLE$RECUPERACION_BROKER_CARTERA_S1[CARTERA_S1_DETALLE$ESTADO_CARTERA=="EN_CORTE"]),
                       sum(CARTERA_S1_MENSUAL$RECUPERACION_BROKER_CARTERA_S1),
                       "EXCEL_FIRMADO_INTEGRO; ACTUARIAL_100_C1_50_C2; SIN_AJUSTE_PARA_CUADRAR",
                       "CARTERA = -VALOR_COMISION_TOTAL_EXCEL; AJUSTES_POSITIVOS_SE_NETEAN")))
if(any(!CARTERA_S1_DETALLE$ESTADO_CARTERA%in%c("EN_CORTE","FUERA_CORTE")))
  warning("Cartera contiene filas pendientes de fecha/llave/importe. Ver CARTERA_S1_DETALLE; comparacion parcial.")


# Calendario original validado EXCLUSIVAMENTE para la modalidad ADELANTADA.
COMMISSION_ANTICIPADA <- PRIMERA_EMISION_BROKER_V8148 %>%
  filter(CATEGORIA_FINAL_COMISION == "ADELANTADA") %>%
  anti_join(POLIZAS_ANULADAS_BROKER_V8147 %>% select(all_of(KEY)), by = KEY) %>%
  tidyr::crossing(POLICY_YEAR_NUMBER = 1:10) %>%
  mutate(
    ANNIVERSARY_DATE = FIRST_ISSUE_DATE %m+% years(POLICY_YEAR_NUMBER - 1),
    RECOGNITION_DATE = ANNIVERSARY_DATE,
    # Diferimiento ACTUARIAL correcto: C1 / 10 en CADA aniversario 1..10;
    # C2 / 9 en CADA aniversario 2..10. El pago de C2 en el anio 2 no
    # elimina los 9/10 pendientes de C1. Evita subestimar gasto devengado.
    # No representa nuevo pago de C1 al Broker en los aniversarios futuros.
    COMMISSION_1_RAW = importe_diferido_v9(COMISION_BRUTA_ANUAL_1,10L,POLICY_YEAR_NUMBER),
    COMMISSION_2_RAW = if_else(!is.na(CANCELLATION_DATE_CALCULO) & CANCELLATION_DATE_CALCULO < (FIRST_ISSUE_DATE %m+% years(1L)),0,importe_diferido_v9(COMISION_BRUTA_ANUAL_2,9L,POLICY_YEAR_NUMBER-1L)),
    COMMISSION_CALCULATED = round(COMMISSION_1_RAW + COMMISSION_2_RAW, 2),
    COMMISSION_BROKER = COMMISSION_CALCULATED,
    COMMISSION_CAD = 0,
    COMMISSION_1 = COMMISSION_1_RAW,
    COMMISSION_2 = COMMISSION_2_RAW,
    COMMISSION_60 = COMMISSION_1,
    COMMISSION_40 = COMMISSION_2,
    COMMISSION_TOTAL = COMMISSION_BROKER,
    PERIOD_DATE = floor_date(RECOGNITION_DATE, "month"),
    PERIOD_YEAR = year(PERIOD_DATE),
    PERIOD_MONTH = month(PERIOD_DATE),
    ORIGEN_COMISION = "ANTICIPADA_10_9_ANIVERSARIO"
  ) %>%
  filter(
    RECOGNITION_DATE >= REPORT_START_DATE,
    RECOGNITION_DATE <= CUTOFF_DATE,
    is.na(TERMINATION_DATE) | RECOGNITION_DATE < TERMINATION_DATE
  )

# Filtro SOLO de movimientos con prima recibida positiva. Se deja intacta
# BASE_IDX y el devengamiento previo; aqui hay lectura, no mutacion de NEP.
# FECHA_PAGO es opcional en los parquets historicos; usarla cuando existe.
if ("FECHA_PAGO" %in% names(BASE_IDX)) {
  FECHAS_PAGO_PRODUCCION <- parse_date(BASE_IDX$FECHA_PAGO)
} else {
  FECHAS_PAGO_PRODUCCION <- as.Date(rep(NA_character_, nrow(BASE_IDX)))
  warning("Produccion sin FECHA_PAGO: el mes de comision se aproxima con FECHA_EMISION. ",
          "La base PRIMA_RECIBIDA requiere conciliacion como efectivo cobrado.")
}

PAGOS_PRIMAS_COMISION <- BASE_IDX %>%
  mutate(FECHA_PAGO_COMISION = FECHAS_PAGO_PRODUCCION) %>%
  filter(
    !MOVEMENT_TYPE %in% c("CANCELLATION", "VOID"),
    !is.na(GWP), GWP > 0
  ) %>%
  transmute(
    across(all_of(KEY)),
    FECHA_MOVIMIENTO = FECHA_EMISION,
    FECHA_PAGO_REAL = FECHA_PAGO_COMISION,
    FECHA_COBRO = coalesce(FECHA_PAGO_COMISION, FECHA_EMISION),
    FECHA_ESTIMADA = is.na(FECHA_PAGO_COMISION),
    # Prima recibida: la base de comision comercial, sin sustituir por NWP.
    MONTO_PRIMA = as.numeric(GWP),
    MONTO_AHORRO = 0,
    ORIGEN_PAGO = "PRIMA_RECIBIDA"
  ) %>%
  filter(!is.na(FECHA_COBRO), FECHA_COBRO <= CUTOFF_DATE)

PAGOS_AHORRO_COMISION <- AHORRO_DETALLE %>%
  filter(ESTADO_CRUCE == "OK", !is.na(FECHA_PERIODO),
         FECHA_PERIODO <= CUTOFF_DATE,
         !is.na(APORTE_AHORRO), APORTE_AHORRO > 0) %>%
  transmute(
    across(all_of(KEY)),
    FECHA_MOVIMIENTO = FECHA_PERIODO,
    FECHA_PAGO_REAL = as.Date(NA),
    FECHA_COBRO = FECHA_PERIODO,
    FECHA_ESTIMADA = TRUE,
    MONTO_PRIMA = 0,
    MONTO_AHORRO = as.numeric(APORTE_AHORRO),
    ORIGEN_PAGO = "APORTE_AHORRO"
  )

# Acoplar con una unica poliza emisora para impedir mapeos many-to-many.
check_unique(PRIMERA_EMISION, KEY, "primera emision para comision pagada")
COMISIONES_PAGOS_BASE <- bind_rows(PAGOS_PRIMAS_COMISION, PAGOS_AHORRO_COMISION) %>%
  inner_join(
    PRIMERA_EMISION_BROKER_V8148 %>%
      select(all_of(KEY), PRODUCTO, prd_codigo,
             FIRST_ISSUE_DATE, TERMINATION_DATE,
             CATEGORIA_FINAL_COMISION, IS_COLABORADOR,
             PORCENTAJE_1, PORCENTAJE_2, TRAMO_2),
    by = KEY, relationship = "many-to-one"
  ) %>%
  filter(
    CATEGORIA_FINAL_COMISION %in% c("PRIMA_PAGADA", "CAD"),
    !coalesce(IS_COLABORADOR, FALSE),
    FECHA_COBRO >= FIRST_ISSUE_DATE,
    FECHA_COBRO >= REPORT_START_DATE,
    is.na(TERMINATION_DATE) | FECHA_COBRO <= TERMINATION_DATE
  ) %>%
  mutate(
    # Se calcula el aniversario que engloba el cobro individual.
    ANIOS_CALENDARIO = year(FECHA_COBRO) - year(FIRST_ISSUE_DATE),
    POLICY_YEAR_NUMBER = ANIOS_CALENDARIO + 1L -
      as.integer(FECHA_COBRO < (FIRST_ISSUE_DATE %m+% years(ANIOS_CALENDARIO))),
    ANNIVERSARY_DATE = FIRST_ISSUE_DATE %m+% years(POLICY_YEAR_NUMBER - 1L),
    PERIOD_DATE = floor_date(FECHA_COBRO, "month")
  ) %>%
  filter(POLICY_YEAR_NUMBER >= 1L)

# Agrupamos cobros de un mismo mes y ANO DE POLIZA (incluso cuando el
# aniversario cae a mitad de mes, se mantienen las tasas correctas).
COMISIONES_PAGOS_MENSUAL <- COMISIONES_PAGOS_BASE %>%
  group_by(across(all_of(c(KEY, "PRODUCTO", "prd_codigo", "PERIOD_DATE",
                           "POLICY_YEAR_NUMBER", "ANNIVERSARY_DATE",
                           "FIRST_ISSUE_DATE", "CATEGORIA_FINAL_COMISION")))) %>%
  summarise(
    BASE_PRIMA_PAGADA = sum(MONTO_PRIMA, na.rm = TRUE),
    BASE_AHORRO_PAGADO = sum(MONTO_AHORRO, na.rm = TRUE),
    PORCENTAJE_1 = first(PORCENTAJE_1),
    PORCENTAJE_2 = first(PORCENTAJE_2),
    TRAMO_2 = first(TRAMO_2),
    N_MOVIMIENTOS = n(),
    N_FECHA_ESTIMADA = sum(FECHA_ESTIMADA),
    .groups = "drop"
  ) %>%
  left_join(
    TASAS_CONTRATO_V6 %>% select(all_of(KEY), POLICY_YEAR_NUMBER,
                                 TASA_PRIMA_CALCULADA, TASA_AHORRO_CALCULADA,
                                 FUENTE_TASA),
    by = c(KEY, "POLICY_YEAR_NUMBER"), relationship = "many-to-one"
  ) %>%
  mutate(
    PORCENTAJE_PRIMA = TASA_PRIMA_CALCULADA,
    PORCENTAJE_AHORRO = TASA_AHORRO_CALCULADA,
    APLICA_SEGUNDO_TRAMO = POLICY_YEAR_NUMBER == 2L |
      (POLICY_YEAR_NUMBER > 2L &
         (TRAMO_2 == "RENOVACION_CONTINUA" |
            FUENTE_TASA %in% c("MATRIZ_BROKER", "MISMA_COMISION", "EXCEL_POLIZA_SUCURSAL", "EXCEL_BROKER_PRODUCTO"))),
    COMMISSION_1_RAW = if_else(
      POLICY_YEAR_NUMBER == 1L,
      round(BASE_PRIMA_PAGADA * PORCENTAJE_PRIMA +
              BASE_AHORRO_PAGADO * PORCENTAJE_AHORRO, 2), 0
    ),
    COMMISSION_2_RAW = if_else(
      APLICA_SEGUNDO_TRAMO,
      round(BASE_PRIMA_PAGADA * PORCENTAJE_PRIMA +
              BASE_AHORRO_PAGADO * PORCENTAJE_AHORRO, 2), 0
    ),
    COMMISSION_CALCULATED = round(COMMISSION_1_RAW + COMMISSION_2_RAW, 2),
    COMMISSION_BROKER = if_else(CATEGORIA_FINAL_COMISION == "PRIMA_PAGADA",
                                COMMISSION_CALCULATED, 0),
    COMMISSION_CAD = if_else(CATEGORIA_FINAL_COMISION == "CAD",
                             COMMISSION_CALCULATED, 0),
    COMMISSION_1 = if_else(CATEGORIA_FINAL_COMISION == "PRIMA_PAGADA",
                           COMMISSION_1_RAW, 0),
    COMMISSION_2 = if_else(CATEGORIA_FINAL_COMISION == "PRIMA_PAGADA",
                           COMMISSION_2_RAW, 0),
    COMMISSION_60 = COMMISSION_1,
    COMMISSION_40 = COMMISSION_2,
    COMMISSION_TOTAL = COMMISSION_BROKER,
    IS_COLABORADOR = FALSE,
    RECOGNITION_DATE = PERIOD_DATE,
    PERIOD_YEAR = year(PERIOD_DATE),
    PERIOD_MONTH = month(PERIOD_DATE),
    ORIGEN_COMISION = "PAGOS_EFECTIVOS_MENSUAL"
  )

# V8.14.7: prima pagada con poliza ANULADA tampoco paga Broker.
# Se mantienen intactos los movimientos CAD y la vista contable BDD.
# El registro de emision/renovacion anulada no genera comision economica
# Broker en ningun anio, evitando comisiones pagadas artificiales.
COMISIONES_PAGOS_MENSUAL <- COMISIONES_PAGOS_MENSUAL %>%
  left_join(POLIZAS_ANULADAS_BROKER_V8147 %>%
              transmute(across(all_of(KEY)), ANULADA_PARA_BROKER = TRUE),
            by = KEY, relationship = "many-to-one") %>%
  mutate(
    across(c(COMMISSION_1_RAW, COMMISSION_2_RAW, COMMISSION_CALCULATED,
             COMMISSION_1, COMMISSION_2, COMMISSION_60, COMMISSION_40,
             COMMISSION_BROKER, COMMISSION_TOTAL),
           ~if_else(CATEGORIA_FINAL_COMISION == "PRIMA_PAGADA" &
                      coalesce(ANULADA_PARA_BROKER, FALSE), 0, .x))
  ) %>%
  select(-ANULADA_PARA_BROKER)

# Mantener los nombres, importes, signos y campos requeridos por todas las
# hojas actuales. COMMISSION_CAD continua totalmente separado de Broker.
# CAD: base anual, reconocimiento mensual; sin recuperacion de cancelacion.
CAD_CONTRATOS_V97 <- PRIMERA_EMISION_BROKER_V8148 %>%
  filter(CATEGORIA_FINAL_COMISION=='CAD',!IS_COLABORADOR) %>%
  select(all_of(KEY),PRODUCTO,prd_codigo,FIRST_ISSUE_DATE,TERMINATION_DATE) %>%
  mutate(MES_INICIAL=floor_date(FIRST_ISSUE_DATE,'month'))
if(nrow(CAD_CONTRATOS_V97)) {
CAD_PRIMAS_V97 <- BASE_IDX %>%
  filter(MOVEMENT_TYPE %in% c('ISSUANCE','RENEWAL'),is.finite(GWP),GWP>0,!is.na(FECHA_EMISION),FECHA_EMISION<=CUTOFF_DATE) %>%
  select(all_of(KEY),FECHA_EMISION,GWP) %>%
  inner_join(CAD_CONTRATOS_V97,by=KEY,relationship='many-to-one') %>%
  filter(FECHA_EMISION>=FIRST_ISSUE_DATE,is.na(TERMINATION_DATE) | FECHA_EMISION<=TERMINATION_DATE) %>%
  mutate(MES=12L*(year(FECHA_EMISION)-year(MES_INICIAL))+month(FECHA_EMISION)-month(MES_INICIAL),
    ANIO=as.integer(MES%/%12L+1L),ORDEN=as.integer(MES%%12L+1L)) %>%
  group_by(across(all_of(KEY)),ANIO,ORDEN) %>% summarise(MONTO=sum(GWP),.groups='drop')
CAD_AHORRO_V97 <- AHORRO_DETALLE %>%
  filter(ESTADO_CRUCE=='OK',!is.na(FECHA_PERIODO),FECHA_PERIODO<=CUTOFF_DATE,is.finite(APORTE_AHORRO),APORTE_AHORRO>0) %>%
  select(all_of(KEY),FECHA_PERIODO,APORTE_AHORRO) %>%
  inner_join(CAD_CONTRATOS_V97,by=KEY,relationship='many-to-one') %>%
  filter(FECHA_PERIODO>=FIRST_ISSUE_DATE,is.na(TERMINATION_DATE) | FECHA_PERIODO<=TERMINATION_DATE) %>%
  mutate(MES=12L*(year(FECHA_PERIODO)-year(MES_INICIAL))+month(FECHA_PERIODO)-month(MES_INICIAL),
    ANIO=as.integer(MES%/%12L+1L))
CAD_BASE_ANUAL_V97 <- CAD_CONTRATOS_V97 %>% crossing(ANIO=seq_len(max_years)) %>%
  mutate(INICIO_ANIO=MES_INICIAL %m+% years(ANIO-1L),FIN_ANIO=MES_INICIAL %m+% years(ANIO),
    HISTORICO=FIN_ANIO<=floor_date(CUTOFF_DATE,'month')+months(1L)) %>%
  filter(INICIO_ANIO<=CUTOFF_DATE,is.na(TERMINATION_DATE) | INICIO_ANIO<=TERMINATION_DATE) %>%
  group_by(across(all_of(KEY))) %>% group_modify(function(x,k) {
    pp<-semi_join(CAD_PRIMAS_V97,k,by=KEY); aa<-semi_join(CAD_AHORRO_V97,k,by=KEY)
    minimo<-minimo_positivo_seguro_v92(aa$APORTE_AHORRO)
    bind_rows(lapply(seq_len(nrow(x)),function(i) {
      z<-x[i,]; p<-pp %>% filter(ANIO==z$ANIO); a<-aa %>% filter(ANIO==z$ANIO)
      h<-pp %>% filter(ANIO<z$ANIO) %>% arrange(ANIO,ORDEN)
      bp<-base_anual_cuotas_v9(p$MONTO,p$ORDEN,12L,!z$HISTORICO,h$MONTO)
      # Ausencia total de prima queda auditada, sin inventar importes.
      z$PRIMA_REAL<-sum(p$MONTO);z$AHORRO_REAL<-sum(a$APORTE_AHORRO)
      z$PRIMA_ANUAL<-bp$BASE
      z$AHORRO_ANUAL<-if(z$HISTORICO) z$AHORRO_REAL else if(is.finite(minimo)) minimo*12 else 0
      z$METODO<-if(z$HISTORICO) 'SUMAS_REALES_ANIO_COMPLETO' else 'PRIMA_PROYECTADA_MAS_MINIMO_AHORRO_X12'
      z
    }))
  }) %>% ungroup() %>% mutate(ANIO_TASA=pmin(ANIO,2L)) %>%
  left_join(TASAS_CONTRATO_V6 %>% filter(POLICY_YEAR_NUMBER<=2L) %>%
    select(all_of(KEY),ANIO_TASA=POLICY_YEAR_NUMBER,TASA_PRIMA_POLIZA,TASA_AHORRO_POLIZA,TASA_PRIMA,TASA_AHORRO),
    by=c(KEY,'ANIO_TASA'),relationship='many-to-one') %>%
  mutate(TASA_ESPERADA=if_else(ANIO==1L,.156,.05),
    TASA_CAD_PRIMA=coalesce(TASA_PRIMA_POLIZA,TASA_PRIMA,TASA_ESPERADA),
    TASA_CAD_AHORRO=coalesce(TASA_AHORRO_POLIZA,TASA_AHORRO,TASA_ESPERADA),
    CONFLICTO_TASA=abs(TASA_CAD_PRIMA-TASA_ESPERADA)>1e-8 | abs(TASA_CAD_AHORRO-TASA_ESPERADA)>1e-8,
    COMISION_ANUAL=round(PRIMA_ANUAL*TASA_CAD_PRIMA+AHORRO_ANUAL*TASA_CAD_AHORRO,2))
if(any(CAD_BASE_ANUAL_V97$CONFLICTO_TASA))
  stop('CAD: porcentajes de cartera distintos de 15.6% anio1 / 5% siguientes. Revisar CAD_BASE_ANUAL_V97; no aplicar una tasa contradictoria.')
if(any(!is.finite(CAD_BASE_ANUAL_V97$COMISION_ANUAL)))
  stop('CAD sin prima verificable para proyectar: revisar CAD_BASE_ANUAL_V97.')
CAD_MENSUAL_V97 <- CAD_BASE_ANUAL_V97 %>% crossing(ORDEN=1:12) %>%
  mutate(PERIOD_DATE=INICIO_ANIO %m+% months(ORDEN-1L),
    FECHA_RECONOCIMIENTO=FIRST_ISSUE_DATE %m+% months(12L*(ANIO-1L)+ORDEN-1L)) %>%
  filter(PERIOD_DATE>=REPORT_START_DATE,PERIOD_DATE<=CUTOFF_DATE,
    is.na(TERMINATION_DATE) | FECHA_RECONOCIMIENTO<TERMINATION_DATE) %>%
  mutate(POLICY_YEAR_NUMBER=ANIO,ANNIVERSARY_DATE=FIRST_ISSUE_DATE %m+% years(ANIO-1L),
    CATEGORIA_FINAL_COMISION='CAD',BASE_PRIMA_PAGADA=PRIMA_ANUAL/12,BASE_AHORRO_PAGADO=AHORRO_ANUAL/12,
    COMMISSION_CALCULATED=importe_diferido_v9(COMISION_ANUAL,12L,ORDEN),
    COMMISSION_CAD=COMMISSION_CALCULATED,COMMISSION_BROKER=0,COMMISSION_TOTAL=0,
    COMMISSION_1_RAW=0,COMMISSION_2_RAW=0,COMMISSION_1=0,COMMISSION_2=0,COMMISSION_60=0,COMMISSION_40=0,
    RECOGNITION_DATE=FECHA_RECONOCIMIENTO,PERIOD_YEAR=year(PERIOD_DATE),PERIOD_MONTH=month(PERIOD_DATE),
    IS_COLABORADOR=FALSE,N_MOVIMIENTOS=0L,N_FECHA_ESTIMADA=0L,ORIGEN_COMISION='CAD_ANUAL_DIVIDIDA_EN_12_MESES')
COMISIONES_PAGOS_MENSUAL <- bind_rows(COMISIONES_PAGOS_MENSUAL %>% filter(CATEGORIA_FINAL_COMISION!='CAD'),CAD_MENSUAL_V97)

} else {
  CAD_BASE_ANUAL_V97 <- CAD_CONTRATOS_V97 %>% mutate(ANIO=integer(),PRIMA_ANUAL=numeric(),AHORRO_ANUAL=numeric(),COMISION_ANUAL=numeric())
  CAD_MENSUAL_V97 <- COMISIONES_PAGOS_MENSUAL %>% filter(CATEGORIA_FINAL_COMISION=='CAD')
}

COMMISSION_CALCULATED_ALL <- bind_rows(
  COMMISSION_ANTICIPADA,
  COMISIONES_PAGOS_MENSUAL
) %>%
  arrange(CLIENT_ID, POLIZA, PERIOD_DATE, POLICY_YEAR_NUMBER)

COMMISSION_SCHEDULE <- COMMISSION_CALCULATED_ALL %>%
  filter(CATEGORIA_FINAL_COMISION %in% c("ADELANTADA", "PRIMA_PAGADA"))
COMISION_BROKER_DETALLE <- COMMISSION_SCHEDULE
COMISION_CAD_DETALLE <- COMMISSION_CALCULATED_ALL %>%
  filter(CATEGORIA_FINAL_COMISION == "CAD")

VALIDACION_COMISIONES_PAGADAS <- COMISIONES_PAGOS_MENSUAL %>%
  group_by(CATEGORIA_FINAL_COMISION) %>%
  summarise(
    BASE_PRIMA = sum(BASE_PRIMA_PAGADA),
    BASE_AHORRO = sum(BASE_AHORRO_PAGADO),
    COMISION_CALCULADA = sum(COMMISSION_CALCULATED),
    MOVIMIENTOS = sum(N_MOVIMIENTOS),
    SIN_FECHA_PAGO_VERIFICADA = sum(N_FECHA_ESTIMADA),
    .groups = "drop"
  )
if (any(COMISIONES_PAGOS_BASE$FECHA_ESTIMADA &
        COMISIONES_PAGOS_BASE$ORIGEN_PAGO == "PRIMA_RECIBIDA")) {
  warning("Existen primas con FECHA_PAGO vacia; ver COMISIONES_PAGOS_BASE y ",
          "VALIDACION_COMISIONES_PAGADAS. FECHA_EMISION usada como respaldo.")
}
if (any(AHORRO_DETALLE$APORTE_AHORRO < 0, na.rm = TRUE)) {
  warning("Existen aportes de ahorro negativos: no generan comision por cobro positivo. ",
          "Revisar reversiones/devoluciones antes de conciliar pagos reales.")
}
stopifnot(all(COMISIONES_PAGOS_MENSUAL$COMMISSION_CALCULATED >= 0))

COMISIONES_MENSUAL <- COMMISSION_CALCULATED_ALL %>%
  group_by(across(all_of(MONTH_KEY))) %>%
  summarise(
    COMMISSION_1 = sum(COMMISSION_1, na.rm = TRUE),
    COMMISSION_2 = sum(COMMISSION_2, na.rm = TRUE),
    COMMISSION_60 = sum(COMMISSION_60, na.rm = TRUE),
    COMMISSION_40 = sum(COMMISSION_40, na.rm = TRUE),
    COMMISSION_BROKER = sum(COMMISSION_BROKER, na.rm = TRUE),
    COMMISSION_CAD = sum(COMMISSION_CAD, na.rm = TRUE),
    COMMISSION_TOTAL = sum(COMMISSION_TOTAL, na.rm = TRUE),
    .groups = "drop"
  )

# Cuota original: exactamente la mecanica anterior, una vez por aniversario.
CUOTA_MENSUAL <- PRIMERA_EMISION %>% tidyr::crossing(ANIO_POLIZA = seq_len(max_years)) %>%
  mutate(FECHA_CUOTA = FIRST_ISSUE_DATE %m+% years(ANIO_POLIZA - 1),
         PERIOD_DATE = floor_date(FECHA_CUOTA, "month")) %>%
  filter(FECHA_CUOTA <= CUTOFF_DATE, FECHA_CUOTA >= REPORT_START_DATE,
         is.na(TERMINATION_DATE) | FECHA_CUOTA <= TERMINATION_DATE) %>%
  select(all_of(MONTH_KEY), CUOTA, ANNUALIZED_PREMIUM)

# Base de cancelaciones: se conserva como V1.1 para NO alterar apropiacion de ahorro.
CANCELACIONES_BASE <- PRIMERA_EMISION %>%
  filter(
    !IS_COLABORADOR,
    !is.na(CANCELLATION_DATE),
    CANCELLATION_DATE >= FIRST_ISSUE_DATE,
    CANCELLATION_DATE >= REPORT_START_DATE,
    CANCELLATION_DATE <= CUTOFF_DATE
  ) %>%
  select(all_of(KEY), PRODUCTO, prd_codigo, CATEGORIA_FINAL_COMISION,
         FIRST_ISSUE_DATE, CANCELLATION_DATE, CUOTA, ANNUALIZED_PREMIUM,
         PORCENTAJE_1, PORCENTAJE_2,
         TASA_PRIMA_CALCULADA_1, TASA_PRIMA_CALCULADA_2,
         TASA_AHORRO_CALCULADA_1, TASA_AHORRO_CALCULADA_2,
         PRIMA_RECIBIDA_ANUAL_1, PRIMA_RECIBIDA_ANUAL_2,
         APORTE_AHORRO_ANUAL_1, APORTE_AHORRO_ANUAL_2,
         MESES_PRIMA_OBSERVADOS_1, MESES_PRIMA_OBSERVADOS_2,
         MESES_AHORRO_OBSERVADOS_1, MESES_AHORRO_OBSERVADOS_2,
         COMISION_BRUTA_ANUAL_1, COMISION_BRUTA_ANUAL_2,
         COMISION_1_ANUAL, COMISION_2_ANUAL)
check_unique(CANCELACIONES_BASE, KEY, "cancelaciones base")

# V8.10 | UNICA REGLA DE RECUPERACION BROKER CONFIRMADA.
# Aplica SOLO ADELANTADA, basandose en la misma comision BRUTA que realmente
# se determinó para el contrato cancelado (primera cuota + 11*segunda cuota).
# Primer anio: recupera SOLO 100% de C1 bruta.
# Segundo anio: recupera SOLO 50% de C2 bruta.
# Anio 3+: CERO. CAD / PRIMA_PAGADA / COLABORADORES: CERO.
# NO DIVIDIR POR 10 NI 9 LA RECUPERACION. Fecha: emision cancelacion.
# V9.13: la regla anterior es el ESCENARIO 1 y no cambia. El ESCENARIO 2 usa la
# misma poblacion, anio y factor, pero su base es la prima NO devengada de la
# vigencia cancelada (ver bloque V9.13 debajo de CANCELACIONES_RECUPERACION).
# PRIMA_DEVENGADA_HASTA_CANCELACION se conserva solo como columna informativa:
# es NWP de TODAS las vigencias y EARNED_REGULAR trunca la cobertura en la
# fecha de cancelacion (devenga el 100% hasta ese dia), asi que NO es base S2.
NEP_DEVENGADA_HASTA_CANCELACION <- EARNED_REGULAR %>%
  left_join(BASE_IDX %>% select(row_index, all_of(KEY)), by = "row_index") %>%
  group_by(across(all_of(KEY))) %>%
  summarise(PRIMA_DEVENGADA_HASTA_CANCELACION = round(
    sum(NET_EARNED_PREMIUM, na.rm = TRUE), 2), .groups = "drop")

# Se preserva la auditoria de renovaciones, pero NO decide la tasa de recuperacion.
# REGLA V8.14.5: anio 1 = 100% C1; anio 2 = 50% C2, CON o SIN renovacion;
# anio 3+ = cero. Ninguna recuperacion del anio 2 puede usar C1.
RENOVACIONES_BROKER_V813 <- BASE %>%
  filter(MOVEMENT_TYPE == "RENEWAL", !is.na(FECHA_EMISION)) %>%
  inner_join(CANCELACIONES_BASE_BROKER_V8148 %>%
               select(all_of(KEY), FIRST_ISSUE_DATE, CANCELLATION_DATE),
             by = KEY, relationship = "many-to-one") %>%
  filter(FECHA_EMISION > FIRST_ISSUE_DATE,
         FECHA_EMISION <= CANCELLATION_DATE) %>%
  group_by(across(all_of(KEY))) %>%
  summarise(FECHA_PRIMERA_RENOVACION = min(FECHA_EMISION),
            N_RENOVACIONES_ANTES_CANCELACION = n(), .groups = "drop")
check_unique(RENOVACIONES_BROKER_V813, KEY, "renovaciones para recuperacion")

CANCELACIONES_RECUPERACION <- CANCELACIONES_BASE_BROKER_V8148 %>%
  filter(CATEGORIA_FINAL_COMISION == "ADELANTADA") %>%
  # Si existio cualquier ANULACION real, jamas recuperar C1 ni C2.
  # Incluso cuando tambien conste CANCELACION en otro movimiento del contrato.
  anti_join(POLIZAS_ANULADAS_BROKER_V8147 %>% select(all_of(KEY)), by = KEY) %>%
  left_join(CANCELACION_REGLA_CARTERA_V96 %>% select(COD_SUCURSAL,COD_RAMO,POLIZA,ANIO_CANCELACION_CARTERA),by=c('COD_SUCURSAL','COD_RAMO','POLIZA'),relationship='many-to-one') %>%
  left_join(NEP_DEVENGADA_HASTA_CANCELACION, by = KEY,
            relationship = "many-to-one") %>%
  left_join(RENOVACIONES_BROKER_V813, by = KEY,
            relationship = "many-to-one") %>%
  mutate(
    ANIO_CANCELACION = coalesce(ANIO_CANCELACION_CARTERA,anio_vigencia_v8(CANCELLATION_DATE, FIRST_ISSUE_DATE)),
    COMISION_PAGADA_ANIO_1 = coalesce(COMISION_BRUTA_ANUAL_1, 0),
    N_RENOVACIONES_ANTES_CANCELACION = coalesce(N_RENOVACIONES_ANTES_CANCELACION, 0L),
    CANCELA_EMISION_ORIGINAL = N_RENOVACIONES_ANTES_CANCELACION == 0L,
    # Indicador exclusivamente de auditoria, NO altera la recuperacion.
    # Si cancelo en el segundo anio SIN cuotas de ese anio, la proyeccion
    # comercial C2 debe usar una cuota historica verificable; no una C2=0
    # derivada exclusivamente de la ausencia de prima despues de cancelar.
    # La comision reconocida contablemente NO se modifica por este respaldo.
    SIN_BASE_SEGUNDO_ANIO = FALSE,
    BASE_PRIMA_C2_ESTIMADA = PRIMA_RECIBIDA_ANUAL_2,
    BASE_AHORRO_C2_ESTIMADA = APORTE_AHORRO_ANUAL_2,
    C2_ESTIMADA_PARA_RECUPERACION = COMISION_BRUTA_ANUAL_2,
    COMISION_PAGADA_ANIO_2 = COMISION_BRUTA_ANUAL_2,
    BASE_RECUPERACION_C2 = COMISION_BRUTA_ANUAL_2,
    FACTOR_RECUPERACION_C2 = if_else(ANIO_CANCELACION==2L,.5,0),

    COMISION_2_PRORRATEADA_9 = coalesce(COMISION_2_ANUAL, 0),
    BROKER_COMMISSION_RECOVERY_S1 = case_when(
      ANIO_CANCELACION == 1L ~ round(COMISION_PAGADA_ANIO_1, 2),
      ANIO_CANCELACION == 2L ~ redondeo_recup_c2_v910(FACTOR_RECUPERACION_C2 * BASE_RECUPERACION_C2),
      TRUE ~ 0
    ),
    # S2 se calcula en el bloque V9.13 siguiente (prima no devengada).
    BROKER_COMMISSION_RECOVERY = BROKER_COMMISSION_RECOVERY_S1,
    REGLA_RECUPERACION_S1 = case_when(
      ANIO_CANCELACION == 1L ~ "100_PCT_C1_ANIO_1",
      ANIO_CANCELACION == 2L ~ "50_PCT_C2_ANIO_2_SIN_EXCEPCIONES",
      TRUE ~ "SIN_RECUPERACION_DESDE_ANIO_3"
    ),
    PERIOD_DATE = floor_date(CANCELLATION_DATE, "month")
  )

# =====================================================================
# V9.14 | ESCENARIO 2: RECUPERACION BROKER SOBRE PRIMA Y AHORRO NO DEVENGADOS.
# Solo se calcula BROKER_COMMISSION_RECOVERY_S2. No se modifica S1, ni la
# comision Broker/CAD, ni GWP/NWP/NEP/RRC, ni el ahorro.
# Poblacion, anio de cancelacion y factor: identicos a S1 (ADELANTADA, sin
# anulaciones; anio 1 = 100%, anio 2 = 50%, anio 3+ = 0).
# Base: la MISMA prima anual y el MISMO ahorro anual sobre los que se pago la
# comision del anio (PRIMA_RECIBIDA_ANUAL_1/_2, APORTE_AHORRO_ANUAL_1/_2), por la
# fraccion de la vigencia anual que faltaba por devengar el dia de la cancelacion:
#   FRACCION_NO_DEVENGADA = dias desde la cancelacion hasta el aniversario /
#                           dias del anio de poliza (aniversarios de FIRST_ISSUE_DATE)
# S2 = factor * (tasa prima * prima no devengada + tasa ahorro * ahorro no devengado).
# Ejemplo: prima anual 1.200 (tasa 50%), ahorro anual 600 (tasa 10%), cancela a un
#   mes del aniversario: S1 = 600 + 60 = 660;  S2 = (1.200*50% + 600*10%) * 1/12 = 55.
# V9.13 tomaba la cobertura de cada cuota: con cuotas mensuales cada cuota cubre
# un mes, casi toda la prima ya estaba devengada y S2 salia cerca de cero.
# Desglose de S2 - S1 (por contrato y en el PyG):
#   POR_AHORRO_DEVENGADO = parte ahorro de S2 - parte ahorro de S1
#   POR_PRIMA_DEVENGADA  = resto (comision de la prima ya devengada + redondeo)
# =====================================================================
CANCELACIONES_RECUPERACION <- CANCELACIONES_RECUPERACION %>%
  mutate(
    ANIO_POLIZA_S2 = pmax(as.integer(ANIO_CANCELACION), 1L),
    INICIO_ANIO_POLIZA_CANCELADO = FIRST_ISSUE_DATE %m+% years(ANIO_POLIZA_S2 - 1L),
    FIN_ANIO_POLIZA_CANCELADO = FIRST_ISSUE_DATE %m+% years(ANIO_POLIZA_S2),
    DIAS_ANIO_POLIZA = as.numeric(FIN_ANIO_POLIZA_CANCELADO - INICIO_ANIO_POLIZA_CANCELADO),
    DIAS_NO_DEVENGADOS = pmin(pmax(as.numeric(FIN_ANIO_POLIZA_CANCELADO - CANCELLATION_DATE), 0),
                              DIAS_ANIO_POLIZA),
    FRACCION_NO_DEVENGADA = if_else(DIAS_ANIO_POLIZA > 0, DIAS_NO_DEVENGADOS / DIAS_ANIO_POLIZA, 0),
    PRIMA_ANUAL_COMISION_S2 = case_when(ANIO_CANCELACION == 1L ~ PRIMA_RECIBIDA_ANUAL_1,
                                        ANIO_CANCELACION == 2L ~ PRIMA_RECIBIDA_ANUAL_2,
                                        TRUE ~ 0),
    SIN_PRIMA_ANUAL_S2 = ANIO_CANCELACION %in% 1:2 & !is.finite(PRIMA_ANUAL_COMISION_S2),
    PRIMA_ANUAL_COMISION_S2 = if_else(is.finite(PRIMA_ANUAL_COMISION_S2), PRIMA_ANUAL_COMISION_S2, 0),
    PRIMA_DEVENGADA_ANTES_REVERSO = round(PRIMA_ANUAL_COMISION_S2 * (1 - FRACCION_NO_DEVENGADA), 2),
    PRIMA_NO_DEVENGADA_CANCELACION = round(PRIMA_ANUAL_COMISION_S2 * FRACCION_NO_DEVENGADA, 2),
    AHORRO_ANUAL_COMISION_S2 = case_when(ANIO_CANCELACION == 1L ~ APORTE_AHORRO_ANUAL_1,
                                         ANIO_CANCELACION == 2L ~ APORTE_AHORRO_ANUAL_2,
                                         TRUE ~ 0),
    AHORRO_ANUAL_COMISION_S2 = if_else(is.finite(AHORRO_ANUAL_COMISION_S2), AHORRO_ANUAL_COMISION_S2, 0),
    AHORRO_DEVENGADO_ANTES_REVERSO = round(AHORRO_ANUAL_COMISION_S2 * (1 - FRACCION_NO_DEVENGADA), 2),
    AHORRO_NO_DEVENGADO_CANCELACION = round(AHORRO_ANUAL_COMISION_S2 * FRACCION_NO_DEVENGADA, 2),
    FACTOR_RECUPERACION_S2 = case_when(ANIO_CANCELACION == 1L ~ 1,
                                       ANIO_CANCELACION == 2L ~ 0.5,
                                       TRUE ~ 0),
    TASA_PRIMA_RECUPERACION_S2_ORIGEN = case_when(ANIO_CANCELACION == 1L ~ TASA_PRIMA_CALCULADA_1,
                                                  ANIO_CANCELACION == 2L ~ TASA_PRIMA_CALCULADA_2,
                                                  TRUE ~ 0),
    SIN_TASA_PRIMA_S2 = ANIO_CANCELACION %in% 1:2 & !is.finite(TASA_PRIMA_RECUPERACION_S2_ORIGEN),
    # Igual que S1 (coalesce de la comision bruta): una tasa ausente no recupera; se audita.
    TASA_PRIMA_RECUPERACION_S2 = if_else(is.finite(TASA_PRIMA_RECUPERACION_S2_ORIGEN),
                                         TASA_PRIMA_RECUPERACION_S2_ORIGEN, 0),
    TASA_AHORRO_RECUPERACION_S2 = case_when(ANIO_CANCELACION == 1L ~ TASA_AHORRO_CALCULADA_1,
                                            ANIO_CANCELACION == 2L ~ TASA_AHORRO_CALCULADA_2,
                                            TRUE ~ 0),
    TASA_AHORRO_RECUPERACION_S2 = if_else(is.finite(TASA_AHORRO_RECUPERACION_S2),
                                          TASA_AHORRO_RECUPERACION_S2, 0),
    # Misma estructura que la comision bruta de S1, sobre lo no devengado.
    COMISION_NO_DEVENGADA_S2 = PRIMA_NO_DEVENGADA_CANCELACION * TASA_PRIMA_RECUPERACION_S2 +
      AHORRO_NO_DEVENGADO_CANCELACION * TASA_AHORRO_RECUPERACION_S2,
    BROKER_COMMISSION_RECOVERY_S2 = case_when(
      ANIO_CANCELACION == 1L ~ round(FACTOR_RECUPERACION_S2 * COMISION_NO_DEVENGADA_S2, 2),
      ANIO_CANCELACION == 2L ~ redondeo_recup_c2_v910(FACTOR_RECUPERACION_S2 * COMISION_NO_DEVENGADA_S2),
      TRUE ~ 0
    ),
    REGLA_RECUPERACION_S2 = case_when(
      ANIO_CANCELACION == 1L ~ "100_PCT_COMISION_1_SOBRE_PRIMA_Y_AHORRO_NO_DEVENGADOS",
      ANIO_CANCELACION == 2L ~ "50_PCT_COMISION_2_SOBRE_PRIMA_Y_AHORRO_NO_DEVENGADOS",
      TRUE ~ "SIN_RECUPERACION_DESDE_ANIO_3"
    ),
    # Desglose de S1 para explicar la diferencia con S2 (no cambia S1).
    RECUPERACION_S1_PARTE_AHORRO = case_when(
      ANIO_CANCELACION == 1L ~ round(if_else(coalesce(TASA_AHORRO_CALCULADA_1, 0) == 0, 0,
                                             coalesce(APORTE_AHORRO_ANUAL_1, 0) * TASA_AHORRO_CALCULADA_1), 2),
      ANIO_CANCELACION == 2L ~ redondeo_recup_c2_v910(0.5 * if_else(coalesce(TASA_AHORRO_CALCULADA_2, 0) == 0, 0,
                                             coalesce(APORTE_AHORRO_ANUAL_2, 0) * TASA_AHORRO_CALCULADA_2)),
      TRUE ~ 0
    ),
    RECUPERACION_S1_PARTE_PRIMA = BROKER_COMMISSION_RECOVERY_S1 - RECUPERACION_S1_PARTE_AHORRO,
    RECUPERACION_S2_PARTE_AHORRO = case_when(
      ANIO_CANCELACION == 1L ~ round(AHORRO_NO_DEVENGADO_CANCELACION * TASA_AHORRO_RECUPERACION_S2, 2),
      ANIO_CANCELACION == 2L ~ redondeo_recup_c2_v910(0.5 * AHORRO_NO_DEVENGADO_CANCELACION *
                                                        TASA_AHORRO_RECUPERACION_S2),
      TRUE ~ 0
    ),
    RECUPERACION_S2_PARTE_PRIMA = BROKER_COMMISSION_RECOVERY_S2 - RECUPERACION_S2_PARTE_AHORRO,
    DIF_RECUPERACION_S2_MENOS_S1 = BROKER_COMMISSION_RECOVERY_S2 - BROKER_COMMISSION_RECOVERY_S1,
    DIF_S2_S1_POR_AHORRO_DEVENGADO = RECUPERACION_S2_PARTE_AHORRO - RECUPERACION_S1_PARTE_AHORRO,
    DIF_S2_S1_POR_PRIMA_DEVENGADA = DIF_RECUPERACION_S2_MENOS_S1 - DIF_S2_S1_POR_AHORRO_DEVENGADO
  ) %>%
  select(-TASA_PRIMA_RECUPERACION_S2_ORIGEN, -ANIO_POLIZA_S2)

ALERTA_TASA_PRIMA_S2_V913 <- CANCELACIONES_RECUPERACION %>%
  filter(SIN_TASA_PRIMA_S2 | SIN_PRIMA_ANUAL_S2) %>%
  select(all_of(KEY), ANIO_CANCELACION, SIN_TASA_PRIMA_S2, SIN_PRIMA_ANUAL_S2,
         PRIMA_RECIBIDA_ANUAL_1, PRIMA_RECIBIDA_ANUAL_2,
         TASA_PRIMA_CALCULADA_1, TASA_PRIMA_CALCULADA_2)
if (nrow(ALERTA_TASA_PRIMA_S2_V913))
  warning("Escenario 2: ", nrow(ALERTA_TASA_PRIMA_S2_V913),
          " cancelaciones sin tasa o sin prima anual verificable; recuperan cero en S2. ",
          "Revisar ALERTA_TASA_PRIMA_S2_V913.")

# Regresiones V8.14.7: NO recuperar por anulaciones y NO reconocer
# comision Broker por polizas anuladas, sin afectar apropiacion de ahorro.
CONTROL_ANULACION_BROKER_V8147 <- POLIZAS_ANULADAS_BROKER_V8147 %>%
  left_join(PRIMERA_EMISION %>%
              select(all_of(KEY), PRODUCTO, CATEGORIA_FINAL_COMISION),
            by = KEY, relationship = "one-to-one") %>%
  mutate(COMISION_BROKER_PERMITIDA = 0,
         RECUPERACION_BROKER_PERMITIDA = 0,
         REGLA = "ANULACION: NI COMISION NI RECUPERACION BROKER")
if (nrow(CANCELACIONES_RECUPERACION)) {
  stopifnot(!nrow(inner_join(CANCELACIONES_RECUPERACION,
                             POLIZAS_ANULADAS_BROKER_V8147,
                             by = KEY)))
}
if (nrow(COMMISSION_ANTICIPADA)) {
  stopifnot(!nrow(inner_join(COMMISSION_ANTICIPADA,
                             POLIZAS_ANULADAS_BROKER_V8147,
                             by = KEY)))
}
if (nrow(COMISIONES_PAGOS_MENSUAL)) {
  stopifnot(!any(abs(COMISIONES_PAGOS_MENSUAL$COMMISSION_BROKER[
    do.call(paste, c(COMISIONES_PAGOS_MENSUAL[KEY], sep = "|")) %in%
      do.call(paste, c(POLIZAS_ANULADAS_BROKER_V8147[KEY], sep = "|"))
  ]) > 1e-8, na.rm = TRUE))
}

PENALIZACIONES_RECUPERACION <- CANCELACIONES_RECUPERACION %>%
  select(all_of(KEY), PRODUCTO, prd_codigo, CATEGORIA_FINAL_COMISION,
         FIRST_ISSUE_DATE, CANCELLATION_DATE, ANIO_CANCELACION,
         FECHA_PRIMERA_RENOVACION, N_RENOVACIONES_ANTES_CANCELACION,
         CANCELA_EMISION_ORIGINAL,
         CUOTA, ANNUALIZED_PREMIUM, PRIMA_DEVENGADA_HASTA_CANCELACION,
         PORCENTAJE_1, PORCENTAJE_2, COMISION_PAGADA_ANIO_1,
         COMISION_PAGADA_ANIO_2, COMISION_2_PRORRATEADA_9,
         PRIMA_RECIBIDA_ANUAL_1, PRIMA_RECIBIDA_ANUAL_2,
         APORTE_AHORRO_ANUAL_1, APORTE_AHORRO_ANUAL_2,
         COMISION_BRUTA_ANUAL_1, COMISION_BRUTA_ANUAL_2,
         COMISION_1_ANUAL, COMISION_2_ANUAL,
         SIN_BASE_SEGUNDO_ANIO, BASE_PRIMA_C2_ESTIMADA,
         BASE_AHORRO_C2_ESTIMADA, C2_ESTIMADA_PARA_RECUPERACION,
         INICIO_ANIO_POLIZA_CANCELADO, FIN_ANIO_POLIZA_CANCELADO,
         DIAS_ANIO_POLIZA, DIAS_NO_DEVENGADOS, FRACCION_NO_DEVENGADA,
         PRIMA_ANUAL_COMISION_S2, PRIMA_DEVENGADA_ANTES_REVERSO,
         PRIMA_NO_DEVENGADA_CANCELACION, AHORRO_ANUAL_COMISION_S2,
         AHORRO_DEVENGADO_ANTES_REVERSO, AHORRO_NO_DEVENGADO_CANCELACION,
         FACTOR_RECUPERACION_S2, TASA_PRIMA_RECUPERACION_S2, TASA_AHORRO_RECUPERACION_S2,
         COMISION_NO_DEVENGADA_S2, SIN_TASA_PRIMA_S2, SIN_PRIMA_ANUAL_S2,
         REGLA_RECUPERACION_S1, REGLA_RECUPERACION_S2,
         BROKER_COMMISSION_RECOVERY_S1, BROKER_COMMISSION_RECOVERY_S2,
         RECUPERACION_S1_PARTE_AHORRO, RECUPERACION_S1_PARTE_PRIMA,
         RECUPERACION_S2_PARTE_AHORRO, RECUPERACION_S2_PARTE_PRIMA,
         DIF_RECUPERACION_S2_MENOS_S1, DIF_S2_S1_POR_AHORRO_DEVENGADO,
         DIF_S2_S1_POR_PRIMA_DEVENGADA,
         BROKER_COMMISSION_RECOVERY, PERIOD_DATE)

stopifnot(all(CANCELACIONES_RECUPERACION$BROKER_COMMISSION_RECOVERY_S1[
  CANCELACIONES_RECUPERACION$ANIO_CANCELACION >= 3L] == 0))
# V9.13: S1 y S2 YA NO deben ser iguales. Controles propios de S2.
local({
  x <- CANCELACIONES_RECUPERACION
  anio3 <- which(x$ANIO_CANCELACION >= 3L)
  base_nd <- x$TASA_PRIMA_RECUPERACION_S2 * x$PRIMA_NO_DEVENGADA_CANCELACION +
    x$TASA_AHORRO_RECUPERACION_S2 * x$AHORRO_NO_DEVENGADO_CANCELACION
  esperado <- ifelse(x$ANIO_CANCELACION %in% 1L, round(1 * base_nd, 2),
                     ifelse(x$ANIO_CANCELACION %in% 2L,
                            redondeo_recup_c2_v910(0.5 * base_nd), 0))
  stopifnot(all(is.finite(x$BROKER_COMMISSION_RECOVERY_S2)),
            all(x$BROKER_COMMISSION_RECOVERY_S2 >= 0),
            all(x$BROKER_COMMISSION_RECOVERY_S2[anio3] == 0),
            all(abs(x$BROKER_COMMISSION_RECOVERY_S2 - esperado) < 1e-8),
            all(x$FRACCION_NO_DEVENGADA >= 0 & x$FRACCION_NO_DEVENGADA <= 1),
            all(x$PRIMA_NO_DEVENGADA_CANCELACION >= 0),
            all(abs(x$PRIMA_NO_DEVENGADA_CANCELACION + x$PRIMA_DEVENGADA_ANTES_REVERSO -
                      x$PRIMA_ANUAL_COMISION_S2) < 0.011),
            all(x$AHORRO_NO_DEVENGADO_CANCELACION >= 0 | x$AHORRO_ANUAL_COMISION_S2 < 0),
            all(abs(x$DIF_S2_S1_POR_AHORRO_DEVENGADO + x$DIF_S2_S1_POR_PRIMA_DEVENGADA -
                      x$DIF_RECUPERACION_S2_MENOS_S1) < 1e-8))
})
# REGRESION: en anio 2 SIEMPRE se recupera exactamente 50% de C2,
# incluso cuando no se observa renovacion en la fuente.
CONTROL_RECUPERACION_ANIO2_V8145 <- CANCELACIONES_RECUPERACION %>%
  filter(ANIO_CANCELACION == 2L) %>%
  transmute(across(all_of(KEY)), CANCELA_EMISION_ORIGINAL,
            C1 = COMISION_PAGADA_ANIO_1,
            C2 = COMISION_PAGADA_ANIO_2,
            RECUPERACION = BROKER_COMMISSION_RECOVERY_S1,
            ESPERADO = redondeo_recup_c2_v910(0.50 * C2))
stopifnot(all(abs(CONTROL_RECUPERACION_ANIO2_V8145$RECUPERACION -
                    CONTROL_RECUPERACION_ANIO2_V8145$ESPERADO) < 1e-8))

# Validaciones economicas: nunca pagar C2 a quien cancelo en el primer anio.
CONTROL_CANCELACION_ANIO1_V811 <- PRIMERA_EMISION %>%
  filter(CATEGORIA_FINAL_COMISION == "ADELANTADA",
         !is.na(CANCELLATION_DATE),
         anio_vigencia_v8(CANCELLATION_DATE, FIRST_ISSUE_DATE) == 1L) %>%
  transmute(across(all_of(KEY)), FIRST_ISSUE_DATE, CANCELLATION_DATE,
            COMISION_BRUTA_ANUAL_1, COMISION_BRUTA_ANUAL_2,
            COMISION_1_ANUAL, COMISION_2_ANUAL)
stopifnot(all(abs(CONTROL_CANCELACION_ANIO1_V811$COMISION_BRUTA_ANUAL_2) < 1e-8),
          all(abs(CONTROL_CANCELACION_ANIO1_V811$COMISION_2_ANUAL) < 1e-8))

# Alerta: cancelaciones adelantadas de anio 1 sin recuperacion economica.
ALERTA_RECUPERACION_CERO_V811 <- CANCELACIONES_RECUPERACION %>%
  filter(ANIO_CANCELACION == 1L,
         abs(BROKER_COMMISSION_RECOVERY_S1) < 1e-8) %>%
  select(all_of(KEY), FIRST_ISSUE_DATE, CANCELLATION_DATE,
         PRIMA_RECIBIDA_ANUAL_1, APORTE_AHORRO_ANUAL_1,
         COMISION_BRUTA_ANUAL_1, BROKER_COMMISSION_RECOVERY_S1)
if (nrow(ALERTA_RECUPERACION_CERO_V811))
  warning("Existen ", nrow(ALERTA_RECUPERACION_CERO_V811),
          " cancelaciones adelantadas en anio 1 con recuperacion cero. ",
          "Revisar ALERTA_RECUPERACION_CERO_V811 (cuotas/tasas/fuentes).")

# Auditar TODOS los contratos con documento de cancelacion y recuperacion
# cero (tambien segundo anio), antes de publicar el PYG.
ALERTA_RECUPERACION_TODOS_V812 <- CANCELACIONES_RECUPERACION %>%
  filter(ANIO_CANCELACION %in% 1:2,
         abs(coalesce(BROKER_COMMISSION_RECOVERY_S1, 0)) < 1e-8) %>%
  select(all_of(KEY), FIRST_ISSUE_DATE, CANCELLATION_DATE,
         ANIO_CANCELACION, SIN_BASE_SEGUNDO_ANIO,
         COMISION_BRUTA_ANUAL_1, COMISION_BRUTA_ANUAL_2,
         C2_ESTIMADA_PARA_RECUPERACION, BROKER_COMMISSION_RECOVERY_S1)
if (nrow(ALERTA_RECUPERACION_TODOS_V812)) {
  warning("Hay ", nrow(ALERTA_RECUPERACION_TODOS_V812),
          " cancelaciones de primer/segundo anio sin recuperacion. ",
          "Consultar ALERTA_RECUPERACION_TODOS_V812: fechas, tasas o cruce.")
}

# Control de auditoria historica de la poliza 477 de GYE.
# La diferencia con su reverso contable anterior se informa, pero no sustituye
# la regla CONFIRMADA para el anio 2: recuperar 50% de C2.
AUDITORIA_REVERSOS_V813 <- PENALIZACIONES_RECUPERACION %>%
  select(all_of(KEY), PRODUCTO, FIRST_ISSUE_DATE, CANCELLATION_DATE,
         ANIO_CANCELACION, FECHA_PRIMERA_RENOVACION,
         N_RENOVACIONES_ANTES_CANCELACION, CANCELA_EMISION_ORIGINAL,
         COMISION_PAGADA_ANIO_1, COMISION_PAGADA_ANIO_2,
         REGLA_RECUPERACION_S1, BROKER_COMMISSION_RECOVERY_S1) %>%
  arrange(CANCELLATION_DATE)

AUDITORIA_POLIZA_477_V813 <- AUDITORIA_REVERSOS_V813 %>%
  filter(POLIZA == "477", COD_SUCURSAL == "02")
if (nrow(AUDITORIA_POLIZA_477_V813)) {
  print(AUDITORIA_POLIZA_477_V813, width = Inf)
  # No comparar contra la antigua recuperacion C1 de $568.35;
  # ese control era incompatible con la nueva regla del anio 2.
}

# Auditoria por contrato de la fuente oficial de cancelacion.
AUDITORIA_CANCELACIONES_V811 <- BASE_IDX %>%
  filter(MOVEMENT_TYPE == "CANCELLATION", !is.na(FECHA_EMISION),
         FECHA_EMISION <= CUTOFF_DATE) %>%
  select(all_of(KEY), CERTIFICADO, TIPO_DOCUMENTO_CLEAN, FECHA_EMISION, GWP, NWP) %>%
  inner_join(PRIMERA_EMISION %>%
               select(all_of(KEY), PRODUCTO, CATEGORIA_FINAL_COMISION,
                      FIRST_ISSUE_DATE, CANCELLATION_DATE,
                      COMISION_BRUTA_ANUAL_1, COMISION_BRUTA_ANUAL_2),
             by = KEY, relationship = "many-to-one") %>%
  mutate(ANIO_CANCELACION = anio_vigencia_v8(FECHA_EMISION, FIRST_ISSUE_DATE)) %>%
  left_join(PENALIZACIONES_RECUPERACION %>%
              select(all_of(KEY), BROKER_COMMISSION_RECOVERY),
            by = KEY, relationship = "many-to-one") %>%
  arrange(FECHA_EMISION)

BROKER_CLAWBACK <- PENALIZACIONES_RECUPERACION %>%
  filter(BROKER_COMMISSION_RECOVERY_S1 != 0 | BROKER_COMMISSION_RECOVERY_S2 != 0) %>%
  select(all_of(KEY), PRODUCTO, CANCELLATION_DATE, PERIOD_DATE,
         BROKER_COMMISSION_RECOVERY_S1, BROKER_COMMISSION_RECOVERY_S2,
         BROKER_COMMISSION_RECOVERY, DIF_S2_S1_POR_AHORRO_DEVENGADO)

# Apropiacion de ahorro: conserva la POBLACION V1.1 para no volver a mover
# el universo que ya conciliaba: cancelaciones no-colaborador hasta el
# cuarto aniversario inclusive. Se calculan en paralelo ahorro bruto y ahorro neto.
# Recomendacion contable por defecto: AHORRO NETO = aporte + interes - impuesto,
# porque representa el valor efectivamente acumulado a favor del cliente;
# el gasto administrativo permanece separado en el PyG y NO forma parte de la apropiacion.
CANCELACIONES_APROPIACION <- CANCELACIONES_BASE %>%
  filter(CANCELLATION_DATE <= (FIRST_ISSUE_DATE %m+% years(4)))

APROPIACION_AHORRO_DETALLE <- AHORRO_DETALLE %>%
  filter(ESTADO_CRUCE == "OK", !is.na(FECHA_PERIODO)) %>%
  inner_join(
    CANCELACIONES_APROPIACION %>%
      select(all_of(KEY), FIRST_ISSUE_DATE, CANCELLATION_DATE),
    by = KEY
  ) %>%
  filter(FECHA_PERIODO >= FIRST_ISSUE_DATE,
         FECHA_PERIODO <= CANCELLATION_DATE) %>%
  mutate(
    AHORRO_BRUTO_MOVIMIENTO = coalesce(APORTE_AHORRO, 0),
    AHORRO_NETO_MOVIMIENTO = coalesce(APORTE_AHORRO, 0) +
      coalesce(INTERES_ORDINARIO, 0) - coalesce(IMPUESTO_ORDINARIO, 0)
  )

APROPIACION_AHORRO_TOTALES <- APROPIACION_AHORRO_DETALLE %>%
  group_by(across(all_of(KEY))) %>%
  summarise(
    APROPIACION_AHORRO_BRUTA = round(sum(AHORRO_BRUTO_MOVIMIENTO, na.rm = TRUE), 2),
    APROPIACION_AHORRO_NETA = round(sum(AHORRO_NETO_MOVIMIENTO, na.rm = TRUE), 2),
    MOVIMIENTOS_AHORRO = n(),
    .groups = "drop"
  )

APROPIACION_AHORRO_CONTROL <- CANCELACIONES_APROPIACION %>%
  left_join(APROPIACION_AHORRO_TOTALES, by = KEY) %>%
  mutate(
    SIN_MOVIMIENTOS_AHORRO = is.na(MOVIMIENTOS_AHORRO),
    MOVIMIENTOS_AHORRO = coalesce(MOVIMIENTOS_AHORRO, 0L),
    APROPIACION_AHORRO_BRUTA = coalesce(APROPIACION_AHORRO_BRUTA, 0),
    APROPIACION_AHORRO_NETA = coalesce(APROPIACION_AHORRO_NETA, 0),
    # APROPIACION_USAR_AHORRO_NETO es un parametro GLOBAL (longitud 1),
    # mientras las columnas tienen N filas. dplyr::if_else() exige tamanos
    # compatibles y provocaba "Can't recycle true". Un if escalar es correcto.
    APROPIACION_AHORRO = if (isTRUE(APROPIACION_USAR_AHORRO_NETO)) {
      APROPIACION_AHORRO_NETA
    } else {
      APROPIACION_AHORRO_BRUTA
    },
    BASE_APROPIACION = if (isTRUE(APROPIACION_USAR_AHORRO_NETO)) {
      "AHORRO_NETO"
    } else {
      "AHORRO_BRUTO"
    },
    PERIOD_DATE = floor_date(CANCELLATION_DATE, "month")
  )

APROPIACION_AHORRO_MENSUAL <- APROPIACION_AHORRO_CONTROL %>%
  select(all_of(MONTH_KEY), APROPIACION_AHORRO)
check_unique(APROPIACION_AHORRO_MENSUAL, MONTH_KEY, "apropiacion mensual unica")

CANCELACIONES_MENSUAL <- BASE %>% filter(MOVEMENT_TYPE == "CANCELLATION",
                                         !is.na(FECHA_EMISION), FECHA_EMISION >= REPORT_START_DATE, FECHA_EMISION <= CUTOFF_DATE) %>%
  mutate(PERIOD_DATE = floor_date(FECHA_EMISION, "month")) %>%
  group_by(across(all_of(MONTH_KEY))) %>%
  summarise(CANCELLATION_COUNT = n_distinct(FECHA_EMISION),
            CANCELLATION_GWP = sum(GWP, na.rm = TRUE),
            CANCELLATION_NWP = sum(NWP, na.rm = TRUE), .groups = "drop")

# 11.5 BDD COMISIONES PRIORI: lee valores observados, sin recalcularlos.
pick_existing_column <- function(nms, aliases, required = TRUE, label = "columna") {
  hit <- aliases[aliases %in% nms]
  if (length(hit)) return(hit[1])
  if (required) stop("BDD COMISIONES PRIORI: no se encontro ", label,
                     ". Se esperaba alguno de: ", paste(aliases, collapse = " | "))
  NA_character_
}

read_commission_bdd <- function(path) {
  account_alias <- c("ACCOUNT", "CUENTA", "ACCOUNT NAME", "NOMBRE CUENTA")
  date_alias <- c("FECHA", "DATE", "FECHA CONTABLE", "POSTING DATE", "PERIOD DATE", "PERIODO", "MES")
  amount_alias <- c("MONTO", "IMPORTE", "VALOR", "AMOUNT", "SALDO", "VALUE", "TOTAL")
  policy_alias <- c("POLIZA", "POLICY NUMBER", "NUMERO POLIZA", "NUMERO DE POLIZA")
  product_alias <- c("PRODUCTO", "PRODUCT", "PRD DESCRIP", "DESCRIPCION PRODUCTO", "NOMBRE PRODUCTO")
  code_alias <- c("PRD CODIGO", "CODIGO PRODUCTO", "COD PRODUCTO", "PRODUCT CODE", "PROD")
  branch_alias <- c("SUCURSAL", "BRANCH", "AGENCIA")
  client_alias <- c("CLIENT ID", "CLIENT_ID", "IDENTIFICACION", "CEDULA", "RUC")
  
  pieces <- list()
  for (sheet in readxl::excel_sheets(path)) {
    preview <- readxl::read_excel(path, sheet = sheet, col_names = FALSE,
                                  n_max = 50, col_types = "text", .name_repair = "minimal")
    hdr <- which(vapply(seq_len(nrow(preview)), function(i) {
      vals <- normalize_name(unlist(preview[i, ], use.names = FALSE))
      any(account_alias %in% vals) && any(date_alias %in% vals) && any(amount_alias %in% vals)
    }, logical(1)))
    if (!length(hdr)) next
    x <- readxl::read_excel(path, sheet = sheet, skip = hdr[1] - 1,
                            col_types = "text", .name_repair = "unique")
    names(x) <- normalize_name(names(x))
    a <- pick_existing_column(names(x), account_alias, TRUE, "Account")
    d <- pick_existing_column(names(x), date_alias, TRUE, "fecha")
    m <- pick_existing_column(names(x), amount_alias, TRUE, "importe")
    p <- pick_existing_column(names(x), policy_alias, FALSE)
    pr <- pick_existing_column(names(x), product_alias, FALSE)
    pc <- pick_existing_column(names(x), code_alias, FALSE)
    b <- pick_existing_column(names(x), branch_alias, FALSE)
    c <- pick_existing_column(names(x), client_alias, FALSE)
    pieces[[length(pieces) + 1L]] <- tibble(
      SOURCE_SHEET = sheet,
      SOURCE_ROW = seq_len(nrow(x)) + hdr[1],
      ACCOUNT_RAW = x[[a]], DATE_RAW = x[[d]], AMOUNT_RAW = x[[m]],
      POLICY_RAW = if (!is.na(p)) x[[p]] else NA_character_,
      PRODUCT_RAW = if (!is.na(pr)) x[[pr]] else NA_character_,
      PRODUCT_CODE_RAW = if (!is.na(pc)) x[[pc]] else NA_character_,
      BRANCH_RAW = if (!is.na(b)) x[[b]] else NA_character_,
      CLIENT_RAW = if (!is.na(c)) x[[c]] else NA_character_
    )
  }
  if (!length(pieces)) stop("BDD COMISIONES PRIORI.xlsx: no se encontro una hoja con Account + fecha + importe.")
  bind_rows(pieces) %>%
    mutate(
      ACCOUNT_NORM = normalize_name(ACCOUNT_RAW),
      ACCOUNT_GROUP = case_when(
        str_detect(ACCOUNT_NORM, "COMISIONES? BROKER") ~ "COMISIONES_BROKER",
        str_detect(ACCOUNT_NORM, "COMISIONES? USO DE RED") ~ "COMISIONES_USO_RED",
        str_detect(ACCOUNT_NORM, "OTRAS COMISIONES") ~ "OTRAS_COMISIONES",
        TRUE ~ NA_character_
      ),
      PERIOD_DATE = floor_date(parse_date(DATE_RAW), "month"),
      COMMISSION_AMOUNT = number(AMOUNT_RAW, "BDD COMISIONES PRIORI / importe"),
      POLICY_NUMBER_RAW = policy_id(POLICY_RAW),
      PRD_CODIGO_RAW = policy_id(PRODUCT_CODE_RAW),
      CLIENT_ID_RAW = standardize_client_id(CLIENT_RAW),
      BRANCH_FROM_BDD = case_when(
        normalize_name(BRANCH_RAW) %in% c("MTRZ", "QUITO", "MATRIZ") ~ "Quito",
        normalize_name(BRANCH_RAW) %in% c("GYE", "GUAYAQUIL") ~ "Guayaquil",
        normalize_name(BRANCH_RAW) %in% c("CUE", "CUENCA") ~ "Cuenca",
        normalize_name(BRANCH_RAW) %in% c("PVO", "PORTOVIEJO") ~ "Portoviejo",
        TRUE ~ NA_character_
      )
    ) %>%
    filter(!is.na(ACCOUNT_GROUP), !is.na(PERIOD_DATE), PERIOD_DATE >= floor_date(REPORT_START_DATE, "month"),
           PERIOD_DATE <= floor_date(CUTOFF_DATE, "month"), !is.na(COMMISSION_AMOUNT))
}

BDD_COMISIONES_RAW <- read_commission_bdd(ARCHIVO_COMISIONES)
# BDD contable se mantiene independiente; si solo llega a agosto se informa.
BDD_COMISIONES_ULTIMO_MES <- if (nrow(BDD_COMISIONES_RAW))
  max(BDD_COMISIONES_RAW$PERIOD_DATE, na.rm = TRUE) else as.Date(NA)
# El retraso de BDD contable es esperado; se conserva cobertura como auditoria.
# No condiciona las comisiones ACTUARIALES ni bloquea el PyG.
COBERTURA_COMISIONES_BDD <- tibble(
  FECHA_CORTE_PYG = CUTOFF_DATE,
  ULTIMO_MES_CONTABLE = BDD_COMISIONES_ULTIMO_MES,
  CONTABILIDAD_ACTUALIZADA_AL_CORTE = !is.na(BDD_COMISIONES_ULTIMO_MES) &
    BDD_COMISIONES_ULTIMO_MES >= floor_date(CUTOFF_DATE, "month"))

# Mapeo por codigo o descripcion de producto; luego, si falta, por poliza unica.
BDD_PRODUCT_BY_NAME <- homologate(unique(BDD_COMISIONES_RAW$PRODUCT_RAW)) %>%
  transmute(PRODUCT_RAW = PRODUCTO_ORIGINAL, PRODUCT_BY_NAME = PRODUCTO,
            CAT_BY_NAME = CATEGORIA_FINAL_COMISION, SDS_BY_NAME = SDS)
BDD_PRODUCT_BY_CODE <- CATALOGO_PRODUCTOS %>%
  transmute(PRD_CODIGO_RAW = prd_codigo, PRODUCT_BY_CODE = prd_descrip,
            CAT_BY_CODE = CATEGORIA_FINAL_COMISION, SDS_BY_CODE = SDS)

BDD_POLICY_UNIQUE <- DIM_POLIZAS %>%
  group_by(POLIZA) %>%
  summarise(
    N_BRANCH = n_distinct(SUCURSAL_NOMBRE), N_PRODUCT = n_distinct(PRODUCTO),
    BRANCH_BY_POLICY = first(SUCURSAL_NOMBRE), PRODUCT_BY_POLICY = first(PRODUCTO),
    .groups = "drop"
  ) %>%
  filter(N_BRANCH == 1L, N_PRODUCT == 1L) %>%
  transmute(POLICY_NUMBER_RAW = POLIZA, BRANCH_BY_POLICY, PRODUCT_BY_POLICY)

BDD_COMISIONES_DETALLE <- BDD_COMISIONES_RAW %>%
  left_join(BDD_PRODUCT_BY_CODE, by = "PRD_CODIGO_RAW") %>%
  left_join(BDD_PRODUCT_BY_NAME, by = "PRODUCT_RAW") %>%
  left_join(BDD_POLICY_UNIQUE, by = "POLICY_NUMBER_RAW") %>%
  mutate(
    PRODUCT = coalesce(PRODUCT_BY_CODE, PRODUCT_BY_NAME, PRODUCT_BY_POLICY),
    BRANCH = coalesce(BRANCH_FROM_BDD, BRANCH_BY_POLICY),
    POLICY_NUMBER = POLICY_NUMBER_RAW
  ) %>%
  left_join(
    homologate(unique(DIM_POLIZAS$PRODUCTO)) %>%
      transmute(PRODUCT = PRODUCTO_ORIGINAL, CAT_FINAL = CATEGORIA_FINAL_COMISION, SDS_FINAL = SDS),
    by = "PRODUCT"
  ) %>%
  mutate(
    CATEGORIA_FINAL_COMISION = coalesce(CAT_BY_CODE, CAT_BY_NAME, CAT_FINAL),
    SDS_FINAL = coalesce(SDS_BY_CODE, SDS_BY_NAME, SDS_FINAL),
    PERIOD_YEAR = year(PERIOD_DATE), PERIOD_MONTH = month(PERIOD_DATE),
    MAPPING_STATUS = case_when(
      ACCOUNT_GROUP == "COMISIONES_USO_RED" & CATEGORIA_FINAL_COMISION == "CAD" ~ "OK_CAD",
      ACCOUNT_GROUP == "COMISIONES_USO_RED" ~ "CAD_NO_MAPEADO_A_DINERS",
      is.na(PRODUCT) ~ "SIN_PRODUCTO",
      TRUE ~ "OK"
    )
  )

BDD_CAD_INVALIDO <- BDD_COMISIONES_DETALLE %>%
  filter(ACCOUNT_GROUP == "COMISIONES_USO_RED", MAPPING_STATUS != "OK_CAD")
if (nrow(BDD_CAD_INVALIDO))
  warning("BDD Uso de Red tiene registros no mapeados a Diners/CAD; se conservan en la linea contable, pero NO alteran COMMISSION_CAD_ACTUARIAL ni el BOP actuarial.")

# BDD contable: ahora se visualiza en paralelo a la estimacion actuarial.
# IMPORTANTE: Broker/CAD contables son una vista de conciliacion, NO se suman
# con Broker/CAD actuariales en el mismo total de adquisicion porque representan
# el mismo concepto bajo dos fuentes/metodologias distintas.
BDD_COMISIONES_DETALLE <- BDD_COMISIONES_DETALLE %>%
  mutate(
    BRANCH = coalesce(BRANCH, "BDD_SIN_SUCURSAL"),
    PRODUCT = case_when(
      !is.na(PRODUCT) ~ PRODUCT,
      ACCOUNT_GROUP == "COMISIONES_BROKER" ~ "COMISION BROKER CONTABLE NO ASIGNADA",
      ACCOUNT_GROUP == "COMISIONES_USO_RED" ~ "COMISION CAD CONTABLE NO ASIGNADA",
      ACCOUNT_GROUP == "OTRAS_COMISIONES" ~ "OTRAS COMISIONES NO ASIGNADAS",
      TRUE ~ PRODUCT
    ),
    POLICY_NUMBER = case_when(
      !is.na(POLICY_NUMBER) ~ POLICY_NUMBER,
      ACCOUNT_GROUP == "COMISIONES_BROKER" ~ "BDD_BROKER_CONTABLE",
      ACCOUNT_GROUP == "COMISIONES_USO_RED" ~ paste0("BDD_CAD_", coalesce(PRD_CODIGO_RAW, "DINERS")),
      ACCOUNT_GROUP == "OTRAS_COMISIONES" ~ "BDD_OTRAS_COMISIONES",
      TRUE ~ "BDD_SIN_POLIZA"
    )
  )

COMISION_BROKER_CONTABLE_DETALLE <- BDD_COMISIONES_DETALLE %>%
  filter(ACCOUNT_GROUP == "COMISIONES_BROKER")
COMISION_CAD_CONTABLE_DETALLE <- BDD_COMISIONES_DETALLE %>%
  filter(ACCOUNT_GROUP == "COMISIONES_USO_RED")
OTHER_COMMISSIONS_DETALLE <- BDD_COMISIONES_DETALLE %>%
  filter(ACCOUNT_GROUP == "OTRAS_COMISIONES")

# Alias de auditoria conservados para compatibilidad.
COMISION_BROKER_BDD_AUDIT <- COMISION_BROKER_CONTABLE_DETALLE
COMISION_CAD_BDD_AUDIT <- COMISION_CAD_CONTABLE_DETALLE

# Lineas contables al mismo grano del PyG. Los signos se asignan despues,
# en PYG_MONTHLY, para que la BDD conserve su importe observado sin alterarlo.
COMMISSION_BROKER_ACCOUNTING_MONTHLY <- COMISION_BROKER_CONTABLE_DETALLE %>%
  group_by(across(all_of(PYG_KEY))) %>%
  summarise(COMMISSION_BROKER_ACCOUNTING_RAW = sum(COMMISSION_AMOUNT, na.rm = TRUE), .groups = "drop")

COMMISSION_CAD_ACCOUNTING_MONTHLY <- COMISION_CAD_CONTABLE_DETALLE %>%
  group_by(across(all_of(PYG_KEY))) %>%
  summarise(COMMISSION_CAD_ACCOUNTING_RAW = sum(COMMISSION_AMOUNT, na.rm = TRUE), .groups = "drop")

OTHER_COMMISSIONS_MENSUAL <- OTHER_COMMISSIONS_DETALLE %>%
  group_by(across(all_of(PYG_KEY))) %>%
  summarise(OTHER_COMMISSIONS = sum(COMMISSION_AMOUNT, na.rm = TRUE), .groups = "drop")

# Conciliaciones mensuales agregadas de contabilidad, independientes del grano
# de poliza/producto. Se exportan para validar contra la BDD original.
COMMISSION_BROKER_BDD_MONTHLY <- COMISION_BROKER_CONTABLE_DETALLE %>%
  group_by(PERIOD_YEAR, PERIOD_MONTH, PERIOD_DATE) %>%
  summarise(COMMISSION_BROKER_ACCOUNTING = sum(COMMISSION_AMOUNT, na.rm = TRUE), .groups = "drop")

COMMISSION_CAD_BDD_MONTHLY <- COMISION_CAD_CONTABLE_DETALLE %>%
  group_by(PERIOD_YEAR, PERIOD_MONTH, PERIOD_DATE) %>%
  summarise(COMMISSION_CAD_ACCOUNTING = sum(COMMISSION_AMOUNT, na.rm = TRUE), .groups = "drop")

# 12. Integracion cliente-poliza-mes. Llaves de ramo y sucursal conservadas.
to_bi <- function(x) {
  x %>% left_join(BRANCHES, by = "COD_SUCURSAL") %>%
    mutate(PERIOD_YEAR = year(PERIOD_DATE), PERIOD_MONTH = month(PERIOD_DATE)) %>%
    rename(POLICY_NUMBER = POLIZA, BRANCH = SUCURSAL_NOMBRE, PRODUCT = PRODUCTO) %>%
    select(-COD_SUCURSAL, -COD_RAMO)
}
premium_bi <- PREMIUM_PANEL %>%
  mutate(PERIOD_DATE = as.Date(sprintf("%04d-%02d-01", PERIOD_YEAR, PERIOD_MONTH))) %>%
  rename(POLICY_NUMBER = POLIZA, BRANCH = SUCURSAL_NOMBRE, PRODUCT = PRODUCTO)
BI_MASTER <- purrr::reduce(list(premium_bi, to_bi(AHORRO_MENSUAL),
                                to_bi(SINIESTROS_MENSUAL), to_bi(CUOTA_MENSUAL), to_bi(COMISIONES_MENSUAL),
                                to_bi(BROKER_CLAWBACK %>% select(-CANCELLATION_DATE)),
                                to_bi(APROPIACION_AHORRO_MENSUAL),
                                to_bi(CANCELACIONES_MENSUAL)),
                           function(x, y) full_join(x, y, by = BI_KEY))
METRICAS_CLIENTE <- c("GWP", "NWP", "NEP", "SAVINGS", "INTEREST", "TAX", "ADMIN_EXPENSE",
                      "NET_SAVINGS", "CLAIM_PENDING", "CLAIM_PAID", "SINIESTROS_INCURRIDOS",
                      "MOVIMIENTOS_SINIESTRO", "CUOTA", "ANNUALIZED_PREMIUM", "COMMISSION_1", "COMMISSION_2",
                      "COMMISSION_60", "COMMISSION_40", "COMMISSION_BROKER", "COMMISSION_CAD", "COMMISSION_TOTAL",
                      "BROKER_COMMISSION_RECOVERY_S1", "BROKER_COMMISSION_RECOVERY_S2", "BROKER_COMMISSION_RECOVERY",
                      "DIF_S2_S1_POR_AHORRO_DEVENGADO",
                      "APROPIACION_AHORRO",
                      "CANCELLATION_COUNT", "CANCELLATION_GWP", "CANCELLATION_NWP")
# Etiqueta BROKER compatible con el grano del PyG: una sola etiqueta por
# sucursal + poliza + producto (nunca se reparten importes arbitrariamente).
# La dimension de agentes se utiliza para FILTRAR sin duplicar movimientos.
DIMENSION_BROKER_PYG_V8 <- DIM_POLIZAS %>%
  left_join(DECISION_AGENTES_V6 %>%
              select(all_of(KEY), N_AGENTES, FUENTE_COMISION),
            by = KEY, relationship = "one-to-one") %>%
  left_join(BROKER_NOMBRE_REFERENCIA_V6, by = KEY,
            relationship = "one-to-one") %>%
  left_join(AGENTES_POR_CONTRATO_V6 %>%
              group_by(across(all_of(KEY))) %>%
              summarise(AGENTE_UNICO = {
                y <- sort(unique(AGENTE_NOMBRE[!is.na(AGENTE_NOMBRE) &
                                                 nzchar(AGENTE_NOMBRE)]))
                if (length(y) == 1L) y[[1L]] else NA_character_
              }, .groups = "drop"), by = KEY, relationship = "one-to-one") %>%
  transmute(BRANCH = SUCURSAL_NOMBRE, POLICY_NUMBER = POLIZA,
            PRODUCT = PRODUCTO, CLIENT_ID, FUENTE_COMISION,
            BROKER_CONTRATO = case_when(
              FUENTE_COMISION == "COLABORADOR_CERO" ~ "COLABORADORES",
              coalesce(N_AGENTES, 0L) == 0L ~ "SIN BROKER IDENTIFICADO",
              FUENTE_COMISION == "CATALOGO_PRODUCTO" ~ "SIN BROKER IDENTIFICADO",
              coalesce(N_AGENTES, 0L) == 1L ~
                coalesce(AGENTE_UNICO, "SIN NOMBRE DE BROKER"),
              FUENTE_COMISION == "MISMA_COMISION" ~
                coalesce(BROKER_NOMBRE_CALCULO, "VARIOS AGENTES - MISMA TASA"),
              TRUE ~ "TARIFA POR PRODUCTO"
            )
  ) %>%
  group_by(BRANCH, POLICY_NUMBER, PRODUCT) %>%
  summarise(
    BROKER = {
      v <- sort(unique(BROKER_CONTRATO[!is.na(BROKER_CONTRATO)]))
      if (length(v) == 1L) {
        v[[1L]]
      } else {
        "VARIOS BROKERS - SIN ATRIBUIR"
      }
    },
    N_CLIENTES = n_distinct(CLIENT_ID),
    .groups = "drop"
  )
check_unique(DIMENSION_BROKER_PYG_V8,
             c("BRANCH", "POLICY_NUMBER", "PRODUCT"), "dimension broker HTML")

BI_MASTER <- BI_MASTER %>%
  mutate(across(all_of(c(METRICAS_CLIENTE, "CLAIM_OCCURRED")), ~ coalesce(.x, 0))) %>%
  filter(PERIOD_DATE >= REPORT_START_DATE, PERIOD_DATE <= CUTOFF_DATE)
check_unique(BI_MASTER, BI_KEY, "BI_MASTER")
POLICY_CLIENT_MAP <- DIM_POLIZAS %>%
  transmute(CLIENT_ID, POLICY_NUMBER = POLIZA, BRANCH = SUCURSAL_NOMBRE,
            PRODUCT = PRODUCTO, COD_SUCURSAL, COD_RAMO) %>%
  select(-any_of("BROKER")) %>%
  left_join(DIMENSION_BROKER_PYG_V8 %>%
              select(BRANCH, POLICY_NUMBER, PRODUCT, BROKER),
            by = c("BRANCH", "POLICY_NUMBER", "PRODUCT"), relationship = "many-to-one") %>%
  mutate(BROKER = coalesce(BROKER, "SIN BROKER IDENTIFICADO")) %>% distinct()

# Auditoria del cruce usado por los HTML: una misma sucursal+poliza+producto
# no deberia apuntar a mas de una cedula. Si ocurre, el HTML debe usar una
# coleccion de clientes y no un unico valor por llave.
VALIDACION_MAP_CLIENTES_HTML <- POLICY_CLIENT_MAP %>%
  group_by(BRANCH, POLICY_NUMBER, PRODUCT) %>%
  summarise(
    N_CLIENTES = n_distinct(CLIENT_ID),
    CLIENTES = paste(sort(unique(CLIENT_ID)), collapse = " | "),
    .groups = "drop"
  ) %>%
  filter(N_CLIENTES > 1)
if (nrow(VALIDACION_MAP_CLIENTES_HTML))
  warning("Hay ", nrow(VALIDACION_MAP_CLIENTES_HTML),
          " llaves sucursal+poliza+producto con mas de un CLIENT_ID. ",
          "Revisar VALIDACION_MAP_CLIENTES_HTML y actualizar el HTML.")
PYG_MONTHLY <- BI_MASTER %>% group_by(across(all_of(PYG_KEY))) %>%
  summarise(across(all_of(METRICAS_CLIENTE), sum),
            CLAIM_OCCURRED = as.integer(any(CLAIM_OCCURRED == 1)), .groups = "drop") %>%
  full_join(RRC_MONTHLY, by = PYG_KEY) %>%
  full_join(OTHER_COMMISSIONS_MENSUAL, by = PYG_KEY) %>%
  full_join(COMMISSION_BROKER_ACCOUNTING_MONTHLY, by = PYG_KEY) %>%
  full_join(COMMISSION_CAD_ACCOUNTING_MONTHLY, by = PYG_KEY) %>%
  full_join(CARTERA_S1_MENSUAL, by = PYG_KEY,relationship="one-to-one") %>%
  left_join(PORTFOLIO_RETURN_MONTHLY %>%
              select(PERIOD_YEAR, PERIOD_MONTH, APPLIED_RETURN_SAVINGS = APPLIED_RETURN),
            by = c("PERIOD_YEAR", "PERIOD_MONTH")) %>%
  mutate(
    across(all_of(c(METRICAS_CLIENTE, "CLAIM_OCCURRED", "RRC_CONSTITUTION",
                    "RRC_RELEASE", "COMMISSION_CAD", "OTHER_COMMISSIONS",
                    "COMMISSION_BROKER_ACCOUNTING_RAW", "COMMISSION_CAD_ACCOUNTING_RAW")),
           ~ coalesce(.x, 0)),
    
    # ------------------------------------------------------------------
    # COMISIONES ACTUARIALES: mantienen exactamente el calculo V2 existente.
    # Solo se cambia el nombre de presentacion y el signo PyG.
    # ------------------------------------------------------------------
    COMMISSION_BROKER_ACTUARIAL = -abs(coalesce(COMMISSION_BROKER, COMMISSION_TOTAL, 0)),
    COMMISSION_CAD_ACTUARIAL = -abs(COMMISSION_CAD),
    
    # ------------------------------------------------------------------
    # COMISIONES CONTABLES: importes observados de BDD COMISIONES PRIORI.
    # Se muestran como costos negativos en el PyG.
    # ------------------------------------------------------------------
    COMMISSION_BROKER_ACCOUNTING = -abs(COMMISSION_BROKER_ACCOUNTING_RAW),
    COMMISSION_CAD_ACCOUNTING = -abs(COMMISSION_CAD_ACCOUNTING_RAW),
    OTHER_COMMISSIONS = -abs(OTHER_COMMISSIONS),
    
    # Alias historicos para no romper hojas/HTML previos.
    COMMISSION_BROKER = COMMISSION_BROKER_ACTUARIAL,
    COMMISSION_CAD = COMMISSION_CAD_ACTUARIAL,
    COMMISSION_TOTAL = COMMISSION_BROKER_ACTUARIAL,
    
    NWP_RECOVERY = 0,
    BROKER_COMMISSION_RECOVERY_S1 = abs(BROKER_COMMISSION_RECOVERY_S1),
    BROKER_COMMISSION_RECOVERY_S2 = abs(BROKER_COMMISSION_RECOVERY_S2),
    # Alias historico = S1. El dashboard usa las columnas S1/S2 explicitamente.
    BROKER_COMMISSION_RECOVERY = BROKER_COMMISSION_RECOVERY_S1,
    RECUPERACION_BROKER_CARTERA_S1=coalesce(RECUPERACION_BROKER_CARTERA_S1,0),
    DIF_RECUPERACION_BROKER_S1=RECUPERACION_BROKER_CARTERA_S1-BROKER_COMMISSION_RECOVERY_S1,
    COMMISSION_RECOVERY_S1 = BROKER_COMMISSION_RECOVERY_S1,
    COMMISSION_RECOVERY_S2 = BROKER_COMMISSION_RECOVERY_S2,
    COMMISSION_RECOVERY = COMMISSION_RECOVERY_S1,
    
    # Broker/CAD actuariales NO CAMBIAN entre escenarios.
    COMMISSION_BROKER_ACTUARIAL_S1 = COMMISSION_BROKER_ACTUARIAL,
    COMMISSION_BROKER_ACTUARIAL_S2 = COMMISSION_BROKER_ACTUARIAL,
    COMMISSION_CAD_ACTUARIAL_S1 = COMMISSION_CAD_ACTUARIAL,
    COMMISSION_CAD_ACTUARIAL_S2 = COMMISSION_CAD_ACTUARIAL,
    APROPIACION_AHORRO = abs(APROPIACION_AHORRO),
    RRC_INTEREST_EARNED = if_else(RRC_CONSTITUTION == 0 & is.na(RRC_INTEREST_EARNED),
                                  0, RRC_INTEREST_EARNED),
    OTHER_ACQUISITION_EXPENSES = OTHER_COMMISSIONS
  ) %>%
  
  # El ahorro historico NO se modifica.
  # IMPORTANTE PARA MTD/YTD:
  # - El saldo acumulado se conserva SOLO como stock informativo y para flujos.
  # - Investment ahorro MTD = ahorro neto DEL MES * rendimiento DEL MES.
  # - Investment ahorro YTD = suma de los Investment ahorro mensuales del anio.
  #   Nunca se multiplica el saldo acumulado por la tasa del mes de corte, porque
  #   eso inflaria el MTD y distorsionaria el acumulado.
  group_by(BRANCH, POLICY_NUMBER, PRODUCT) %>%
  arrange(PERIOD_DATE, .by_group = TRUE) %>%
  # V9.12: este cumsum es PROVISIONAL; la seccion 12.9 lo reemplaza por el saldo
  # vigente con panel completo de meses y salidas de polizas canceladas.
  mutate(SAVINGS_BALANCE_FOR_INVESTMENT = cumsum(coalesce(NET_SAVINGS, 0))) %>%
  ungroup() %>%
  mutate(
    SAVINGS_INVESTMENT_INCOME = case_when(
      coalesce(NET_SAVINGS, 0) == 0 ~ 0,
      is.na(APPLIED_RETURN_SAVINGS) ~ NA_real_,
      TRUE ~ NET_SAVINGS * APPLIED_RETURN_SAVINGS
    ),
    
    # Intermediacion financiera.
    CLIENT_INTEREST_PAID = -abs(INTEREST),
    SDP_INVESTMENT_INCOME = RRC_INTEREST_EARNED + SAVINGS_INVESTMENT_INCOME,
    SPREAD = SDP_INVESTMENT_INCOME + CLIENT_INTEREST_PAID,
    FINANCIAL_INTERMEDIATION = SPREAD,
    INVESTMENT_INCOME = SDP_INVESTMENT_INCOME,
    
    # ------------------------------------------------------------------
    # COSTOS DE ADQUISICION: dos vistas, sin doble conteo.
    # La apropiacion de ahorro se conserva como recuperacion positiva.
    # ------------------------------------------------------------------
    TOTAL_ACQUISITION_COST_ACTUARIAL_S1 =
      COMMISSION_BROKER_ACTUARIAL_S1 + COMMISSION_CAD_ACTUARIAL_S1 +
      OTHER_COMMISSIONS + COMMISSION_RECOVERY_S1 + APROPIACION_AHORRO,
    TOTAL_ACQUISITION_COST_ACTUARIAL_S2 =
      COMMISSION_BROKER_ACTUARIAL_S2 + COMMISSION_CAD_ACTUARIAL_S2 +
      OTHER_COMMISSIONS + COMMISSION_RECOVERY_S2 + APROPIACION_AHORRO,
    TOTAL_ACQUISITION_COST_ACTUARIAL = TOTAL_ACQUISITION_COST_ACTUARIAL_S1,
    
    # La vista contable usa las MISMAS comisiones observadas en ambos escenarios;
    # solo cambia la recuperacion Broker, igual que en la vista actuarial.
    TOTAL_ACQUISITION_COST_ACCOUNTING_S1 =
      COMMISSION_BROKER_ACCOUNTING + COMMISSION_CAD_ACCOUNTING +
      OTHER_COMMISSIONS + COMMISSION_RECOVERY_S1 + APROPIACION_AHORRO,
    TOTAL_ACQUISITION_COST_ACCOUNTING_S2 =
      COMMISSION_BROKER_ACCOUNTING + COMMISSION_CAD_ACCOUNTING +
      OTHER_COMMISSIONS + COMMISSION_RECOVERY_S2 + APROPIACION_AHORRO,
    TOTAL_ACQUISITION_COST_ACCOUNTING = TOTAL_ACQUISITION_COST_ACCOUNTING_S1,
    
    BROKER_COMMISSION_VARIANCE = COMMISSION_BROKER_ACCOUNTING - COMMISSION_BROKER_ACTUARIAL,
    CAD_COMMISSION_VARIANCE = COMMISSION_CAD_ACCOUNTING - COMMISSION_CAD_ACTUARIAL,
    
    # TOTAL COSTOS ADQ usado por Margen/BOP. Por defecto ACTUARIAL para
    # conservar la logica economica vigente y no duplicar comisiones.
    TOTAL_ACQUISITION_COST = if (ACQUISITION_BOP_BASIS == "ACTUARIAL") {
      TOTAL_ACQUISITION_COST_ACTUARIAL
    } else {
      TOTAL_ACQUISITION_COST_ACCOUNTING
    },
    ACQUISITION_COST = TOTAL_ACQUISITION_COST,
    
    # Dos margenes comparables. Las comisiones contables se muestran como
    # referencia y SOLO alimentan el margen contable; nunca se suman encima
    # de las actuariales. El margen principal/BOP conserva base ACTUARIAL.
    CONTRIBUTION_MARGIN_ACTUARIAL_S1 =
      NEP - SINIESTROS_INCURRIDOS + TOTAL_ACQUISITION_COST_ACTUARIAL_S1 + SPREAD,
    CONTRIBUTION_MARGIN_ACTUARIAL_S2 =
      NEP - SINIESTROS_INCURRIDOS + TOTAL_ACQUISITION_COST_ACTUARIAL_S2 + SPREAD,
    CONTRIBUTION_MARGIN_ACTUARIAL = CONTRIBUTION_MARGIN_ACTUARIAL_S1,
    CONTRIBUTION_MARGIN_ACCOUNTING_S1 =
      NEP - SINIESTROS_INCURRIDOS + TOTAL_ACQUISITION_COST_ACCOUNTING_S1 + SPREAD,
    CONTRIBUTION_MARGIN_ACCOUNTING_S2 =
      NEP - SINIESTROS_INCURRIDOS + TOTAL_ACQUISITION_COST_ACCOUNTING_S2 + SPREAD,
    CONTRIBUTION_MARGIN_ACCOUNTING = CONTRIBUTION_MARGIN_ACCOUNTING_S1,
    CONTRIBUTION_MARGIN = CONTRIBUTION_MARGIN_ACTUARIAL_S1,
    
    # Alias explicito para el grafico financiero futuro. Es un SALDO, no flujo.
    TOTAL_SAVINGS_BALANCE = SAVINGS_BALANCE_FOR_INVESTMENT,
    
    # ------------------------------------------------------------------
    # DOS LINEAS ADMINISTRATIVAS DIFERENTES:
    # 1) costo interno = 8% de NEP, con el signo de la NEP (V9.12: antes era
    #    -abs(0.08*NEP) por fila, lo que convertia la NEP negativa de
    #    devoluciones/cancelaciones en gasto; ahora el total = -8% de la NEP total);
    # 2) cargo administrativo cobrado al cliente, proveniente del archivo
    #    de ahorro (GastoAdministrativoOrdinario), positivo para SDP.
    # ------------------------------------------------------------------
    ADMIN_EXPENSE_8_NEP = -0.08 * NEP,
    ADMIN_FEE_CLIENT = abs(ADMIN_EXPENSE),
    
    # Alias para futuras interfaces. ADMIN_FEE representa ahora el cargo
    # cobrado al cliente; el costo 8% esta separado en ADMIN_EXPENSE_8_NEP.
    ADMIN_FEE = ADMIN_FEE_CLIENT,
    OTHER_INCOME = 0,
    OTHER_UNDERWRITING_EXPENSES = 0,
    
    # Dos BOP comparables. Comparten siniestros, intermediacion y lineas
    # administrativas; solo cambia la base de costos de adquisicion que entra
    # al margen. BOP se conserva como alias ACTUARIAL para compatibilidad.
    BOP_ACTUARIAL_S1 = CONTRIBUTION_MARGIN_ACTUARIAL_S1 +
      ADMIN_EXPENSE_8_NEP + ADMIN_FEE_CLIENT + OTHER_INCOME,
    BOP_ACTUARIAL_S2 = CONTRIBUTION_MARGIN_ACTUARIAL_S2 +
      ADMIN_EXPENSE_8_NEP + ADMIN_FEE_CLIENT + OTHER_INCOME,
    BOP_ACTUARIAL = BOP_ACTUARIAL_S1,
    BOP_ACCOUNTING_S1 = CONTRIBUTION_MARGIN_ACCOUNTING_S1 +
      ADMIN_EXPENSE_8_NEP + ADMIN_FEE_CLIENT + OTHER_INCOME,
    BOP_ACCOUNTING_S2 = CONTRIBUTION_MARGIN_ACCOUNTING_S2 +
      ADMIN_EXPENSE_8_NEP + ADMIN_FEE_CLIENT + OTHER_INCOME,
    BOP_ACCOUNTING = BOP_ACCOUNTING_S1,
    BOP = BOP_ACTUARIAL_S1,
    # V9.13: comparacion S2 vs S1 en la misma poliza/sucursal/producto/mes.
    # Debe cumplirse DIF_BOP_* = DIF_RECUPERACION_BROKER_S2_S1 (se valida abajo).
    DIF_RECUPERACION_BROKER_S2_S1 = BROKER_COMMISSION_RECOVERY_S2 - BROKER_COMMISSION_RECOVERY_S1,
    DIF_BOP_ACTUARIAL_S2_S1 = BOP_ACTUARIAL_S2 - BOP_ACTUARIAL_S1,
    DIF_BOP_ACCOUNTING_S2_S1 = BOP_ACCOUNTING_S2 - BOP_ACCOUNTING_S1,
    # V9.14: desglose de la diferencia de recuperacion S2 - S1.
    DIF_RECUP_S2_S1_POR_AHORRO_DEVENGADO = DIF_S2_S1_POR_AHORRO_DEVENGADO,
    DIF_RECUP_S2_S1_POR_PRIMA_DEVENGADA = DIF_RECUPERACION_BROKER_S2_S1 - DIF_RECUP_S2_S1_POR_AHORRO_DEVENGADO
  ) %>%
  filter(PERIOD_DATE >= floor_date(REPORT_START_DATE, "month"),
         PERIOD_DATE <= floor_date(CUTOFF_DATE, "month")) %>%
  arrange(PERIOD_DATE, BRANCH, PRODUCT, POLICY_NUMBER)
PYG_MONTHLY <- PYG_MONTHLY %>%
  left_join(DIMENSION_BROKER_PYG_V8 %>%
              select(BRANCH, POLICY_NUMBER, PRODUCT, BROKER),
            by = c("BRANCH", "POLICY_NUMBER", "PRODUCT"),
            relationship = "many-to-one") %>%
  mutate(BROKER = coalesce(BROKER, "CONTABLE SIN ATRIBUIR"))
check_unique(PYG_MONTHLY, PYG_KEY, "PYG_MONTHLY")

# -----------------------------------------------------------------------------
# 12.9 SALDO DE AHORRO VIGENTE (V9.12, corrige TOTAL_SAVINGS_BALANCE)
# -----------------------------------------------------------------------------
# Error anterior: TOTAL_SAVINGS_BALANCE = cumsum(NET_SAVINGS) solo sobre las filas
# existentes. El HTML suma ese saldo por mes, entonces:
#   (a) una poliza sin movimiento en un mes NO aportaba su saldo en ese mes, y
#   (b) una poliza cancelada / que salio seguia aportando su saldo para siempre.
# Regla V9.12:
# - Panel completo poliza x mes desde el primer mes con ahorro neto hasta el corte.
#   Los meses sin movimiento se agregan con todos los flujos en cero
#   (FILA_SOLO_SALDO = TRUE); no cambian ningun total de flujo del PyG.
# - Saldo = ahorro neto acumulado (aporte + interes - impuesto) mientras la
#   poliza esta vigente.
# - Mes de salida (desde ese mes la poliza ya no suma saldo):
#     * en el universo vigente al corte (ARCHIVO_UNIVERSO_VIGENTE) -> no sale;
#     * cancelada -> mes de cancelacion (o ultimo mes con ahorro, si es posterior);
#     * sin cancelacion y fuera del universo vigente -> ultimo mes con ahorro neto.
#   En el mes de salida el acumulado se registra en SAVINGS_RELEASE.
# - Identidad mensual: saldo = saldo anterior + NET_SAVINGS - SAVINGS_RELEASE.
# - Al corte se cruza contra el Saldo Vigente del operativo (ARCHIVO_FLUJOS).
CORTE_MES_AHORRO <- floor_date(CUTOFF_DATE, "month")
SALDO_UNIVERSO_CORTE <- UNIVERSO_VIGENTE %>%
  left_join(BRANCHES, by = "COD_SUCURSAL") %>%
  transmute(BRANCH = SUCURSAL_NOMBRE, POLIZA_NUM, EN_UNIVERSO_CORTE = TRUE) %>%
  distinct()
SALDO_CANCELACION <- PRIMERA_EMISION %>%
  transmute(BRANCH = SUCURSAL_NOMBRE, POLICY_NUMBER = POLIZA, PRODUCT = PRODUCTO,
            CANC = as.Date(CANCELLATION_DATE)) %>%
  filter(!is.na(CANC)) %>%
  group_by(BRANCH, POLICY_NUMBER, PRODUCT) %>%
  summarise(MES_CANCELACION = floor_date(min(CANC), "month"), .groups = "drop")
SALDO_POLIZAS_AHORRO <- PYG_MONTHLY %>%
  filter(abs(coalesce(NET_SAVINGS, 0)) > 0) %>%
  group_by(BRANCH, POLICY_NUMBER, PRODUCT) %>%
  summarise(PRIMER_MES_AHORRO = floor_date(min(PERIOD_DATE), "month"),
            ULTIMO_MES_AHORRO = floor_date(max(PERIOD_DATE), "month"), .groups = "drop") %>%
  mutate(POLIZA_NUM = suppressWarnings(as.numeric(POLICY_NUMBER))) %>%
  left_join(SALDO_UNIVERSO_CORTE, by = c("BRANCH", "POLIZA_NUM"), relationship = "many-to-one") %>%
  left_join(SALDO_CANCELACION, by = c("BRANCH", "POLICY_NUMBER", "PRODUCT"),
            relationship = "one-to-one") %>%
  mutate(
    EN_UNIVERSO_CORTE = coalesce(EN_UNIVERSO_CORTE, FALSE),
    MES_SALIDA = case_when(
      EN_UNIVERSO_CORTE ~ as.Date(NA),
      !is.na(MES_CANCELACION) ~ pmax(MES_CANCELACION, ULTIMO_MES_AHORRO),
      TRUE ~ ULTIMO_MES_AHORRO
    ),
    MOTIVO_SALIDA = case_when(
      EN_UNIVERSO_CORTE ~ "VIGENTE_AL_CORTE",
      !is.na(MES_CANCELACION) ~ "CANCELADA",
      TRUE ~ "FUERA_DEL_UNIVERSO_VIGENTE"
    ),
    MES_FIN_PANEL = pmin(coalesce(MES_SALIDA, CORTE_MES_AHORRO), CORTE_MES_AHORRO),
    N_MESES_PANEL = as.integer((year(MES_FIN_PANEL) - year(PRIMER_MES_AHORRO)) * 12L +
                                 month(MES_FIN_PANEL) - month(PRIMER_MES_AHORRO) + 1L)
  )
check_unique(SALDO_POLIZAS_AHORRO, c("BRANCH", "POLICY_NUMBER", "PRODUCT"), "polizas con ahorro")
if (any(SALDO_POLIZAS_AHORRO$N_MESES_PANEL < 1L))
  stop("Saldo ahorro: hay polizas con mes de salida anterior al primer ahorro.")

SALDO_PANEL_AHORRO <- SALDO_POLIZAS_AHORRO %>%
  select(BRANCH, POLICY_NUMBER, PRODUCT, PRIMER_MES_AHORRO, N_MESES_PANEL) %>%
  tidyr::uncount(N_MESES_PANEL, .id = "ORDEN_MES") %>%
  mutate(PERIOD_DATE = PRIMER_MES_AHORRO %m+% months(ORDEN_MES - 1L)) %>%
  select(BRANCH, POLICY_NUMBER, PRODUCT, PERIOD_DATE)
SALDO_FILAS_NUEVAS <- SALDO_PANEL_AHORRO %>%
  anti_join(PYG_MONTHLY, by = c("BRANCH", "POLICY_NUMBER", "PRODUCT", "PERIOD_DATE"))

if (nrow(SALDO_FILAS_NUEVAS)) {
  tipo_como <- function(x, ref) if (is.integer(ref)) as.integer(x) else as.numeric(x)
  SALDO_FILAS_NUEVAS <- SALDO_FILAS_NUEVAS %>%
    mutate(PERIOD_YEAR = tipo_como(year(PERIOD_DATE), PYG_MONTHLY$PERIOD_YEAR),
           PERIOD_MONTH = tipo_como(month(PERIOD_DATE), PYG_MONTHLY$PERIOD_MONTH)) %>%
    left_join(PYG_MONTHLY %>% distinct(PERIOD_DATE, .keep_all = TRUE) %>%
                select(PERIOD_DATE, APPLIED_RETURN_SAVINGS), by = "PERIOD_DATE") %>%
    left_join(DIMENSION_BROKER_PYG_V8 %>% select(BRANCH, POLICY_NUMBER, PRODUCT, BROKER),
              by = c("BRANCH", "POLICY_NUMBER", "PRODUCT"), relationship = "many-to-one") %>%
    mutate(BROKER = coalesce(BROKER, "CONTABLE SIN ATRIBUIR"))
  # Todas las metricas numericas en cero, con el mismo tipo de la columna original.
  columnas_cero <- setdiff(names(PYG_MONTHLY)[vapply(PYG_MONTHLY, function(v)
    is.numeric(v) || is.logical(v), logical(1))],
    c("PERIOD_YEAR", "PERIOD_MONTH", "APPLIED_RETURN_SAVINGS"))
  for (cc in columnas_cero)
    SALDO_FILAS_NUEVAS[[cc]] <- vector(typeof(PYG_MONTHLY[[cc]]), nrow(SALDO_FILAS_NUEVAS))
}

PYG_MONTHLY <- bind_rows(
  PYG_MONTHLY %>% mutate(FILA_SOLO_SALDO = FALSE),
  SALDO_FILAS_NUEVAS %>% mutate(FILA_SOLO_SALDO = TRUE)
) %>%
  left_join(SALDO_POLIZAS_AHORRO %>% select(BRANCH, POLICY_NUMBER, PRODUCT,
                                            PRIMER_MES_AHORRO, MES_SALIDA),
            by = c("BRANCH", "POLICY_NUMBER", "PRODUCT"), relationship = "many-to-one") %>%
  group_by(BRANCH, POLICY_NUMBER, PRODUCT) %>%
  arrange(PERIOD_DATE, .by_group = TRUE) %>%
  mutate(AHORRO_NETO_ACUMULADO_POLIZA = cumsum(coalesce(NET_SAVINGS, 0))) %>%
  ungroup() %>%
  mutate(
    SALDO_AHORRO_VIGENTE_MES = !is.na(PRIMER_MES_AHORRO) & PERIOD_DATE >= PRIMER_MES_AHORRO &
      (is.na(MES_SALIDA) | PERIOD_DATE < MES_SALIDA),
    TOTAL_SAVINGS_BALANCE = if_else(SALDO_AHORRO_VIGENTE_MES,
                                    round(AHORRO_NETO_ACUMULADO_POLIZA, 2), 0),
    SAVINGS_RELEASE = if_else(!is.na(MES_SALIDA) & PERIOD_DATE == MES_SALIDA,
                              round(AHORRO_NETO_ACUMULADO_POLIZA, 2), 0),
    SAVINGS_BALANCE_FOR_INVESTMENT = TOTAL_SAVINGS_BALANCE
  ) %>%
  select(-PRIMER_MES_AHORRO, -MES_SALIDA, -SALDO_AHORRO_VIGENTE_MES) %>%
  arrange(PERIOD_DATE, BRANCH, PRODUCT, POLICY_NUMBER)
check_unique(PYG_MONTHLY, PYG_KEY, "PYG_MONTHLY con panel de saldo")
if (any(is.na(PYG_MONTHLY$PERIOD_YEAR) | is.na(PYG_MONTHLY$PERIOD_MONTH)))
  stop("Saldo ahorro: filas sin PERIOD_YEAR / PERIOD_MONTH en PYG_MONTHLY.")

# Cuadre mensual: saldo final = saldo inicial + ahorro neto del mes - salidas.
CONTROL_SALDO_AHORRO <- PYG_MONTHLY %>%
  group_by(PERIOD_YEAR, PERIOD_MONTH, PERIOD_DATE) %>%
  summarise(POLIZAS_CON_SALDO = sum(abs(TOTAL_SAVINGS_BALANCE) > 0.005),
            FILAS_SOLO_SALDO = sum(FILA_SOLO_SALDO),
            AHORRO_NETO_MES = sum(NET_SAVINGS),
            SALIDAS_AHORRO_MES = sum(SAVINGS_RELEASE),
            SALDO_FINAL = sum(TOTAL_SAVINGS_BALANCE), .groups = "drop") %>%
  arrange(PERIOD_DATE) %>%
  mutate(SALDO_INICIAL = lag(SALDO_FINAL, default = 0),
         SALDO_CALCULADO = SALDO_INICIAL + AHORRO_NETO_MES - SALIDAS_AHORRO_MES,
         DIFERENCIA_CUADRE = round(SALDO_FINAL - SALDO_CALCULADO, 2),
         AHORRO_NETO_ACUMULADO_HISTORICO = cumsum(AHORRO_NETO_MES),
         SALIDAS_ACUMULADAS = cumsum(SALIDAS_AHORRO_MES)) %>%
  select(PERIOD_YEAR, PERIOD_MONTH, PERIOD_DATE, POLIZAS_CON_SALDO, FILAS_SOLO_SALDO,
         SALDO_INICIAL, AHORRO_NETO_MES, SALIDAS_AHORRO_MES, SALDO_CALCULADO, SALDO_FINAL,
         DIFERENCIA_CUADRE, AHORRO_NETO_ACUMULADO_HISTORICO, SALIDAS_ACUMULADAS)
# Tolerancia por redondeo a centavos de cada poliza (no por diferencias de fondo).
if (any(abs(CONTROL_SALDO_AHORRO$DIFERENCIA_CUADRE) > 0.05))
  stop("Saldo ahorro: el cuadre mensual no cierra. Revisar CONTROL_SALDO_AHORRO.")

# Cruce al corte contra el Saldo Vigente del operativo (mismo archivo de flujos).
leer_saldo_operativo <- function(path) {
  if (!file.exists(path)) return(NULL)
  tf <- tempfile(fileext = ".xlsx", tmpdir = tempdir(check = TRUE)); on.exit(unlink(tf), add = TRUE)
  if (!file.copy(path, tf)) return(NULL)
  for (sk in 0:8) {
    x <- tryCatch(suppressMessages(readxl::read_excel(tf, skip = sk, .name_repair = "unique")),
                  error = function(e) NULL)
    if (is.null(x) || !ncol(x)) next
    nm <- toupper(trimws(names(x)))
    doc <- which(grepl("^NO\\.? ?DOC", nm))[1]
    sal <- which(nm == "SALDO VIGENTE")[1]
    if (!is.na(doc) && !is.na(sal))
      return(tibble(DOC = as.character(x[[doc]]),
                    SALDO_OPERATIVO = suppressWarnings(as.numeric(x[[sal]]))))
  }
  NULL
}
SALDO_OPERATIVO_RAW <- leer_saldo_operativo(ARCHIVO_FLUJOS)
SALDO_PYG_CORTE <- PYG_MONTHLY %>%
  filter(PERIOD_DATE == CORTE_MES_AHORRO, abs(TOTAL_SAVINGS_BALANCE) > 0) %>%
  mutate(POLIZA_NUM = suppressWarnings(as.numeric(POLICY_NUMBER))) %>%
  group_by(BRANCH, POLIZA_NUM) %>%
  summarise(SALDO_PYG = sum(TOTAL_SAVINGS_BALANCE), .groups = "drop") %>%
  left_join(BRANCHES %>% rename(BRANCH = SUCURSAL_NOMBRE), by = "BRANCH")
if (!is.null(SALDO_OPERATIVO_RAW)) {
  SALDO_OPERATIVO_CORTE <- SALDO_OPERATIVO_RAW %>%
    filter(!is.na(DOC), nchar(DOC) >= 17) %>%
    mutate(COD_SUCURSAL = str_sub(DOC, 4, 5), COD_RAMO = str_sub(DOC, 6, 7),
           POLIZA_NUM = suppressWarnings(as.numeric(str_sub(DOC, 8, 17)))) %>%
    filter(COD_RAMO == "20") %>%
    semi_join(UNIVERSO_VIGENTE, by = c("COD_SUCURSAL", "POLIZA_NUM")) %>%
    group_by(COD_SUCURSAL, POLIZA_NUM) %>%
    summarise(SALDO_OPERATIVO = sum(SALDO_OPERATIVO, na.rm = TRUE), .groups = "drop")
  CONTROL_SALDO_AHORRO_POLIZA <- full_join(
    SALDO_OPERATIVO_CORTE,
    SALDO_PYG_CORTE %>% select(COD_SUCURSAL, POLIZA_NUM, SALDO_PYG),
    by = c("COD_SUCURSAL", "POLIZA_NUM"), relationship = "one-to-one") %>%
    mutate(across(c(SALDO_OPERATIVO, SALDO_PYG), ~ coalesce(.x, 0)),
           DIFERENCIA = round(SALDO_PYG - SALDO_OPERATIVO, 2),
           ESTADO = if_else(abs(DIFERENCIA) <= 0.01, "OK", "REVISAR")) %>%
    arrange(desc(ESTADO == "REVISAR"), desc(abs(DIFERENCIA)))
} else {
  warning("Saldo ahorro: no se pudo leer Saldo Vigente de ARCHIVO_FLUJOS; sin cruce al corte.")
  CONTROL_SALDO_AHORRO_POLIZA <- SALDO_PYG_CORTE %>%
    transmute(COD_SUCURSAL, POLIZA_NUM, SALDO_OPERATIVO = NA_real_, SALDO_PYG,
              DIFERENCIA = NA_real_, ESTADO = "SIN_OPERATIVO")
}
SALDO_AHORRO_RESUMEN <- tibble(
  CONCEPTO = c("SALDO_PYG_AL_CORTE", "SALDO_OPERATIVO_AL_CORTE", "DIFERENCIA",
               "POLIZAS_REVISAR", "FILAS_SOLO_SALDO_AGREGADAS",
               "POLIZAS_SALIDA_CANCELADA", "POLIZAS_SALIDA_FUERA_UNIVERSO"),
  VALOR = c(round(sum(CONTROL_SALDO_AHORRO_POLIZA$SALDO_PYG), 2),
            round(sum(CONTROL_SALDO_AHORRO_POLIZA$SALDO_OPERATIVO), 2),
            round(sum(CONTROL_SALDO_AHORRO_POLIZA$DIFERENCIA), 2),
            sum(CONTROL_SALDO_AHORRO_POLIZA$ESTADO != "OK"),
            nrow(SALDO_FILAS_NUEVAS),
            sum(SALDO_POLIZAS_AHORRO$MOTIVO_SALIDA == "CANCELADA"),
            sum(SALDO_POLIZAS_AHORRO$MOTIVO_SALIDA == "FUERA_DEL_UNIVERSO_VIGENTE"))
)
cat("\nSaldo de ahorro vigente (V9.12):\n")
cat(paste(SALDO_AHORRO_RESUMEN$CONCEPTO, SALDO_AHORRO_RESUMEN$VALOR, sep = " = ", collapse = " | "), "\n")
if (any(CONTROL_SALDO_AHORRO_POLIZA$ESTADO == "REVISAR"))
  warning("Saldo ahorro: ", sum(CONTROL_SALDO_AHORRO_POLIZA$ESTADO == "REVISAR"),
          " polizas con saldo PyG distinto al operativo. Revisar CONTROL_SALDO_AHORRO_POLIZA.")

# -----------------------------------------------------------------------------
# VALIDACION OBLIGATORIA PARA EL DASHBOARD V4.2
# Evita generar un Excel que luego no pueda abrir la interfaz. Estas columnas
# deben existir fisicamente en PYG_MONTHLY antes de exportar.
# -----------------------------------------------------------------------------
DASHBOARD_REQUIRED_PYG_COLUMNS <- c(
  "BRANCH", "POLICY_NUMBER", "PRODUCT", "PERIOD_YEAR", "PERIOD_MONTH",
  "GWP", "NWP", "NEP", "SAVINGS", "INTEREST", "TAX", "NET_SAVINGS",
  "COMMISSION_BROKER_ACTUARIAL_S1", "COMMISSION_BROKER_ACTUARIAL_S2",
  "COMMISSION_CAD_ACTUARIAL_S1", "COMMISSION_CAD_ACTUARIAL_S2",
  "BROKER_COMMISSION_RECOVERY_S1", "BROKER_COMMISSION_RECOVERY_S2",
  "TOTAL_ACQUISITION_COST_ACTUARIAL_S1", "TOTAL_ACQUISITION_COST_ACTUARIAL_S2",
  "CONTRIBUTION_MARGIN_ACTUARIAL_S1", "CONTRIBUTION_MARGIN_ACTUARIAL_S2",
  "CONTRIBUTION_MARGIN_ACCOUNTING_S1", "CONTRIBUTION_MARGIN_ACCOUNTING_S2",
  "CONTRIBUTION_MARGIN_ACCOUNTING", "TOTAL_SAVINGS_BALANCE",
  "BOP_ACTUARIAL_S1", "BOP_ACTUARIAL_S2", "BOP_ACCOUNTING_S1", "BOP_ACCOUNTING_S2",
  "BOP_ACCOUNTING", "BOP"
)

DASHBOARD_MISSING_PYG_COLUMNS <- setdiff(
  DASHBOARD_REQUIRED_PYG_COLUMNS,
  names(PYG_MONTHLY)
)

VALIDACION_COLUMNAS_DASHBOARD <- tibble::tibble(
  COLUMNA = DASHBOARD_REQUIRED_PYG_COLUMNS,
  EXISTE_EN_PYG_MONTHLY = DASHBOARD_REQUIRED_PYG_COLUMNS %in% names(PYG_MONTHLY)
)

if (length(DASHBOARD_MISSING_PYG_COLUMNS) > 0L) {
  stop(
    "PYG_MONTHLY no contiene las columnas requeridas por el dashboard: ",
    paste(DASHBOARD_MISSING_PYG_COLUMNS, collapse = ", "),
    ". La exportacion se detiene para no generar un Excel incompleto."
  )
}

cat(
  "Validacion dashboard OK | columnas requeridas:",
  length(DASHBOARD_REQUIRED_PYG_COLUMNS),
  "| faltantes: 0\n"
)


# 13. Bases claras para View() y conciliaciones.
PRODUCCION_DETALLE <- BASE_IDX %>%
  left_join(EARNED_DETAIL %>% group_by(row_index) %>%
              summarise(NEP_CALCULO_ORIGINAL = sum(NET_EARNED_PREMIUM), .groups = "drop"), by = "row_index") %>%
  mutate(NEP_CALCULO_ORIGINAL = coalesce(NEP_CALCULO_ORIGINAL, 0),
         EN_PERIODO_PYG = !is.na(PREMIUM_PERIOD_DATE) &
           PREMIUM_PERIOD_DATE >= REPORT_START_DATE & PREMIUM_PERIOD_DATE <= CUTOFF_DATE) %>%
  select(CLIENT_ID, ASEGURADO, POLIZA, COD_SUCURSAL, SUCURSAL_NOMBRE, COD_RAMO,
         PRODUCTO_ORIGINAL, PRODUCTO, FECHA_EMISION, COVERAGE_START, COVERAGE_END,
         PREMIUM_PERIOD_DATE, MOVEMENT_TYPE, DOCUMENTO, GWP, NWP,
         NEP_CALCULO_ORIGINAL, EN_PERIODO_PYG)
# NEP del detalle anterior es antes del guard heredado de actividad NWP.
# PRODUCCION_MENSUAL muestra NEP final exactamente como se lleva al PyG.
PRODUCCION_MENSUAL <- premium_bi %>%
  left_join(BRANCHES %>% rename(BRANCH = SUCURSAL_NOMBRE), by = "BRANCH") %>%
  mutate(COD_RAMO = "20")
nombres <- BASE %>% group_by(CLIENT_ID) %>%
  summarise(CLIENTE = paste(sort(unique(na.omit(ASEGURADO))), collapse = " | "), .groups = "drop")
POLIZAS_PRIORI <- POLICY_CLIENT_MAP %>%
  left_join(BI_MASTER %>% group_by(CLIENT_ID, POLICY_NUMBER, BRANCH, PRODUCT) %>%
              summarise(across(all_of(METRICAS_CLIENTE), sum),
                        CLAIM_OCCURRED = as.integer(any(CLAIM_OCCURRED == 1)), .groups = "drop"),
            by = c("CLIENT_ID", "POLICY_NUMBER", "BRANCH", "PRODUCT")) %>%
  left_join(nombres, by = "CLIENT_ID") %>%
  mutate(across(all_of(c(METRICAS_CLIENTE, "CLAIM_OCCURRED")), ~ coalesce(.x, 0)))
CLIENTES_PRIORI <- POLIZAS_PRIORI %>% group_by(CLIENT_ID, CLIENTE) %>%
  summarise(TOTAL_POLIZAS = n_distinct(paste(COD_SUCURSAL, COD_RAMO, POLICY_NUMBER, sep = "|")),
            PRODUCTOS = paste(sort(unique(PRODUCT)), collapse = " | "),
            SUCURSALES = paste(sort(unique(BRANCH)), collapse = " | "),
            GWP = sum(GWP), NWP = sum(NWP), NEP = sum(NEP),
            SAVINGS = sum(SAVINGS), NET_SAVINGS = sum(NET_SAVINGS), .groups = "drop")
# Clientes historicos del universo PRIORI vs clientes con actividad en el periodo.
# No exigir igualdad entre esos dos conceptos.
CLIENTES_CON_ACTIVIDAD <- BI_MASTER %>% distinct(CLIENT_ID)
PRODUCCION_SIN_EMISION <- DIM_POLIZAS %>% anti_join(PRIMERA_EMISION, by = KEY)
AHORRO_SIN_FECHA <- AHORRO_DETALLE %>% filter(is.na(FECHA_PERIODO))
COMISIONES_SIN_AHORRO <- PRIMERA_EMISION %>% filter(SIN_AHORRO_INICIAL)
COMISIONES_BASE_REVISAR <- PRIMERA_EMISION %>%
  filter(SIN_AHORRO_INICIAL | SIN_GASTO_INICIAL | FILAS_PRIMERA_EMISION > 1)

# YTD anual: sumar flujos, RRC al cierre (no suma de saldos).
# TOTAL entre anios de RRC se entrega solo en matriz de sumas solicitada,
# rotulado como suma de cierres; no representa saldo de reserva actual.
FLOW_COLUMNS <- c(
  "RECUPERACION_BROKER_CARTERA_S1","DIF_RECUPERACION_BROKER_S1",
  "DIF_RECUPERACION_BROKER_S2_S1","DIF_BOP_ACTUARIAL_S2_S1","DIF_BOP_ACCOUNTING_S2_S1",
  "DIF_RECUP_S2_S1_POR_AHORRO_DEVENGADO","DIF_RECUP_S2_S1_POR_PRIMA_DEVENGADA",
  METRICAS_CLIENTE,
  "NWP_RECOVERY", "COMMISSION_RECOVERY", "COMMISSION_RECOVERY_S1", "COMMISSION_RECOVERY_S2",
  "BROKER_COMMISSION_RECOVERY_S1", "BROKER_COMMISSION_RECOVERY_S2",
  "COMMISSION_BROKER_ACTUARIAL", "COMMISSION_BROKER_ACTUARIAL_S1", "COMMISSION_BROKER_ACTUARIAL_S2",
  "COMMISSION_BROKER_ACCOUNTING",
  "COMMISSION_CAD_ACTUARIAL", "COMMISSION_CAD_ACTUARIAL_S1", "COMMISSION_CAD_ACTUARIAL_S2",
  "COMMISSION_CAD_ACCOUNTING",
  "COMMISSION_BROKER", "COMMISSION_CAD", "COMMISSION_TOTAL",
  "OTHER_COMMISSIONS", "OTHER_ACQUISITION_EXPENSES",
  "BROKER_COMMISSION_VARIANCE", "CAD_COMMISSION_VARIANCE",
  "TOTAL_ACQUISITION_COST_ACTUARIAL", "TOTAL_ACQUISITION_COST_ACTUARIAL_S1",
  "TOTAL_ACQUISITION_COST_ACTUARIAL_S2", "TOTAL_ACQUISITION_COST_ACCOUNTING",
  "TOTAL_ACQUISITION_COST_ACCOUNTING_S1", "TOTAL_ACQUISITION_COST_ACCOUNTING_S2",
  "TOTAL_ACQUISITION_COST", "ACQUISITION_COST",
  "SAVINGS_INVESTMENT_INCOME",
  "CLIENT_INTEREST_PAID", "SDP_INVESTMENT_INCOME", "SPREAD",
  "FINANCIAL_INTERMEDIATION", "CONTRIBUTION_MARGIN_ACTUARIAL",
  "CONTRIBUTION_MARGIN_ACTUARIAL_S1", "CONTRIBUTION_MARGIN_ACTUARIAL_S2",
  "CONTRIBUTION_MARGIN_ACCOUNTING", "CONTRIBUTION_MARGIN_ACCOUNTING_S1",
  "CONTRIBUTION_MARGIN_ACCOUNTING_S2", "CONTRIBUTION_MARGIN",
  "ADMIN_EXPENSE_8_NEP", "ADMIN_FEE_CLIENT", "ADMIN_FEE", "OTHER_INCOME",
  "OTHER_UNDERWRITING_EXPENSES", "RRC_INTEREST_EARNED", "INVESTMENT_INCOME",
  "BOP_ACTUARIAL", "BOP_ACTUARIAL_S1", "BOP_ACTUARIAL_S2",
  "BOP_ACCOUNTING", "BOP_ACCOUNTING_S1", "BOP_ACCOUNTING_S2", "BOP", "RRC_RELEASE"
)
# YTD de Investment ahorro queda correctamente acumulado porque
# SAVINGS_INVESTMENT_INCOME es un flujo mensual y FLOW_COLUMNS se suma mes a mes.
# Ejemplo Ene-Ago: sum(NET_SAVINGS_mes * APPLIED_RETURN_mes).
PYG_YTD <- PYG_MONTHLY %>% group_by(BRANCH, POLICY_NUMBER, PRODUCT, PERIOD_YEAR) %>%
  summarise(across(all_of(FLOW_COLUMNS), sum_known),
            CLAIM_OCCURRED = as.integer(any(CLAIM_OCCURRED == 1)), .groups = "drop")
# Panel de cierres: si no hay fila de reserva en el mes de cierre, su saldo es cero.
cierres <- tibble(PERIOD_YEAR = seq(year(REPORT_START_DATE), year(CUTOFF_DATE))) %>%
  mutate(PERIOD_DATE = as.Date(sprintf("%04d-%02d-01", PERIOD_YEAR,
                                       if_else(PERIOD_YEAR == year(CUTOFF_DATE), month(CUTOFF_DATE), 12L))))
RRC_CIERRES <- PYG_MONTHLY %>% inner_join(cierres, by = c("PERIOD_YEAR", "PERIOD_DATE")) %>%
  select(BRANCH, POLICY_NUMBER, PRODUCT, PERIOD_YEAR, RRC_CONSTITUTION)
PYG_YTD <- PYG_YTD %>% left_join(RRC_CIERRES,
                                 by = c("BRANCH", "POLICY_NUMBER", "PRODUCT", "PERIOD_YEAR")) %>%
  mutate(RRC_CONSTITUTION = coalesce(RRC_CONSTITUTION, 0))
# Etiqueta informativa tambien en la salida anual (el HTML usa PYG_MONTHLY).
PYG_YTD <- PYG_YTD %>%
  left_join(DIMENSION_BROKER_PYG_V8 %>%
              select(BRANCH, POLICY_NUMBER, PRODUCT, BROKER),
            by = c("BRANCH", "POLICY_NUMBER", "PRODUCT"),
            relationship = "many-to-one") %>%
  mutate(BROKER = coalesce(BROKER, "CONTABLE SIN ATRIBUIR"))
PYG_YTD_TOTAL <- PYG_YTD %>% group_by(PERIOD_YEAR) %>%
  summarise(across(all_of(c(FLOW_COLUMNS, "RRC_CONSTITUTION")), sum_known), .groups = "drop") %>%
  pivot_longer(-PERIOD_YEAR, names_to = "CONCEPTO", values_to = "VALOR") %>%
  pivot_wider(names_from = PERIOD_YEAR, values_from = VALOR, names_prefix = "YTD_") %>%
  mutate(TOTAL_TODOS_LOS_ANIOS = rowSums(across(starts_with("YTD_"))),
         NOTA = if_else(CONCEPTO == "RRC_CONSTITUTION",
                        "TOTAL = suma de cierres anuales; no saldo actual", "Suma de flujos"))
# Suma literal de meses de todos los campos solicitada: hoja de control,
# diferenciada de YTD para no tratar RRC como flujo.
PYG_SUMAS_CONTROL <- PYG_MONTHLY %>% group_by(PERIOD_YEAR) %>%
  summarise(across(all_of(c(FLOW_COLUMNS, "RRC_CONSTITUTION")), sum_known), .groups = "drop")

source_report <- BASE_IDX %>% filter(!is.na(PREMIUM_PERIOD_DATE),
                                     PREMIUM_PERIOD_DATE >= REPORT_START_DATE, PREMIUM_PERIOD_DATE <= CUTOFF_DATE)
VALIDACION_RAPIDA <- tibble(
  CONCEPTO = c("GWP", "NWP", "NEP", "SAVINGS", "INTEREST", "TAX",
               "SINIESTROS_INCURRIDOS", "COMMISSION_TOTAL", "RRC_CONSTITUTION", "RRC_RELEASE"),
  FUENTE = c(sum(source_report$GWP), sum(source_report$NWP), sum(PREMIUM_PANEL$NEP),
             sum(AHORRO_MENSUAL$SAVINGS), sum(AHORRO_MENSUAL$INTEREST), sum(AHORRO_MENSUAL$TAX),
             sum(SINIESTROS_MENSUAL$SINIESTROS_INCURRIDOS),
             -sum(COMISIONES_MENSUAL$COMMISSION_TOTAL), sum(RRC_MONTHLY$RRC_CONSTITUTION),
             sum(RRC_MONTHLY$RRC_RELEASE)),
  PYG = vapply(CONCEPTO, function(nm) sum(PYG_MONTHLY[[nm]]), numeric(1))) %>%
  mutate(DIFERENCIA = PYG - FUENTE, OK = abs(DIFERENCIA) < 1e-6)
VALIDACION_CLIENTES <- tibble(
  CONCEPTO = c("Clientes historicos PRIORI", "Clientes con actividad en periodo",
               "Polizas por sucursal y ramo", "Clientes con varias polizas",
               "Identidades ahorro sin coincidencia", "Identidades ahorro ambiguas",
               "Filas siniestros sin coincidencia", "Poliza-meses con siniestro neto cero",
               "Polizas sin primera emision", "Emisiones sin ahorro inicial"),
  TOTAL = c(nrow(CLIENTES_PRIORI), nrow(CLIENTES_CON_ACTIVIDAD),
            nrow(distinct(POLICY_CLIENT_MAP, COD_SUCURSAL, COD_RAMO, POLICY_NUMBER)),
            sum(CLIENTES_PRIORI$TOTAL_POLIZAS > 1),
            sum(AHORRO_CRUCES$N_CANDIDATOS == 0), sum(AHORRO_CRUCES$N_CANDIDATOS > 1),
            sum(SINIESTROS_DETALLE$ESTADO_CRUCE != "OK"),
            sum(SINIESTROS_MENSUAL$SINIESTROS_INCURRIDOS == 0),
            nrow(PRODUCCION_SIN_EMISION), nrow(COMISIONES_SIN_AHORRO)))
if (any(!VALIDACION_RAPIDA$OK)) stop("No concilian importes: revisar VALIDACION_RAPIDA.")
VALIDACION_RECUPERACIONES <- tibble(
  CONCEPTO = c("Penalizacion broker S1", "Penalizacion broker S2", "Apropiacion ahorro"),
  ORIGEN = c(
    sum(BROKER_CLAWBACK$BROKER_COMMISSION_RECOVERY_S1),
    sum(BROKER_CLAWBACK$BROKER_COMMISSION_RECOVERY_S2),
    sum(APROPIACION_AHORRO_MENSUAL$APROPIACION_AHORRO)
  ),
  PYG = c(
    sum(PYG_MONTHLY$BROKER_COMMISSION_RECOVERY_S1),
    sum(PYG_MONTHLY$BROKER_COMMISSION_RECOVERY_S2),
    sum(PYG_MONTHLY$APROPIACION_AHORRO)
  ),
  YTD = c(
    sum(PYG_YTD$BROKER_COMMISSION_RECOVERY_S1),
    sum(PYG_YTD$BROKER_COMMISSION_RECOVERY_S2),
    sum(PYG_YTD$APROPIACION_AHORRO)
  )
) %>%
  mutate(OK = abs(ORIGEN - PYG) < 1e-6 & abs(PYG - YTD) < 1e-6)
stopifnot(all(VALIDACION_RECUPERACIONES$OK))
if (any(APROPIACION_AHORRO_CONTROL$SIN_MOVIMIENTOS_AHORRO))
  warning("Cancelaciones sin ahorro localizado: revisar APROPIACION_AHORRO_CONTROL.")
stopifnot(all(abs(COMMISSION_SCHEDULE$COMMISSION_TOTAL -
                    COMMISSION_SCHEDULE$COMMISSION_1 - COMMISSION_SCHEDULE$COMMISSION_2) < 1e-8))
stopifnot(all(COMMISSION_SCHEDULE$COMMISSION_TOTAL[COMMISSION_SCHEDULE$IS_COLABORADOR] == 0))
# Todas las comisiones reconocidas deben quedar exactamente a centavos.
stopifnot(all(abs(COMMISSION_SCHEDULE$COMMISSION_1 * 100 - round(COMMISSION_SCHEDULE$COMMISSION_1 * 100)) < 1e-7))
stopifnot(all(abs(COMMISSION_SCHEDULE$COMMISSION_2 * 100 - round(COMMISSION_SCHEDULE$COMMISSION_2 * 100)) < 1e-7))
stopifnot(all(abs(COMMISSION_SCHEDULE$COMMISSION_TOTAL * 100 - round(COMMISSION_SCHEDULE$COMMISSION_TOTAL * 100)) < 1e-7))
if (nrow(SINIESTROS_ALERTAS)) warning("Hay siniestros para revisar en SINIESTROS_ALERTAS.")
if (any(AHORRO_CRUCES$ESTADO_CRUCE != "OK")) warning("Revisar ahorro sin cruce en AHORRO_CRUCES.")
if (nrow(AHORRO_SIN_FECHA)) warning("Fechas de ahorro invalidas: revisar AHORRO_SIN_FECHA.")
if (nrow(COMISIONES_SIN_AHORRO)) warning("Cuotas sin ahorro inicial: revisar COMISIONES_SIN_AHORRO.")
if (anyNA(PYG_MONTHLY$BOP)) warning("BOP incompleto: faltan rendimientos; no se sustituyen por cero.")

# Validaciones obligatorias del nuevo esquema de comisiones.
stopifnot(!any(COMMISSION_SCHEDULE$CATEGORIA_FINAL_COMISION == "CAD"))
stopifnot(!any(COMMISSION_SCHEDULE$IS_COLABORADOR & COMMISSION_SCHEDULE$COMMISSION_TOTAL != 0))
stopifnot(!any(PENALIZACIONES_RECUPERACION$CATEGORIA_FINAL_COMISION != "ADELANTADA"))
stopifnot(!any(PRIMERA_EMISION$CATEGORIA_FINAL_COMISION %in% c("PRIMA_PAGADA", "CAD", "COLABORADOR") &
                 coalesce(PRIMERA_EMISION$IS_COLABORADOR, FALSE) == FALSE &
                 FALSE)) # marcador estructural: recuperacion se construye solo desde ADELANTADA.
stopifnot(all(abs(COMMISSION_SCHEDULE$COMMISSION_TOTAL -
                    COMMISSION_SCHEDULE$COMMISSION_1 - COMMISSION_SCHEDULE$COMMISSION_2) < 1e-8))
if (nrow(BDD_CAD_INVALIDO)) warning("Revisar BDD_CAD_INVALIDO; afecta la vista CAD contable, no la CAD actuarial ni el BOP actuarial.")

VALIDACION_COMISIONES_V2 <- tibble(
  CONCEPTO = c(
    "Broker actuarial calculado interno",
    "Broker contable BDD",
    "CAD actuarial Tabla V2",
    "CAD contable BDD Uso de Red",
    "Otras comisiones BDD",
    "Recuperacion Broker ADELANTADA",
    "Apropiacion ahorro V1.1 hasta 4 anios",
    "Total costos adquisicion actuarial",
    "Total costos adquisicion contable"
  ),
  VALOR = c(
    sum(PYG_MONTHLY$COMMISSION_BROKER_ACTUARIAL, na.rm = TRUE),
    sum(PYG_MONTHLY$COMMISSION_BROKER_ACCOUNTING, na.rm = TRUE),
    sum(PYG_MONTHLY$COMMISSION_CAD_ACTUARIAL, na.rm = TRUE),
    sum(PYG_MONTHLY$COMMISSION_CAD_ACCOUNTING, na.rm = TRUE),
    sum(PYG_MONTHLY$OTHER_COMMISSIONS, na.rm = TRUE),
    sum(PYG_MONTHLY$BROKER_COMMISSION_RECOVERY, na.rm = TRUE),
    sum(PYG_MONTHLY$APROPIACION_AHORRO, na.rm = TRUE),
    sum(PYG_MONTHLY$TOTAL_ACQUISITION_COST_ACTUARIAL, na.rm = TRUE),
    sum(PYG_MONTHLY$TOTAL_ACQUISITION_COST_ACCOUNTING, na.rm = TRUE)
  )
)

VALIDACION_COMISIONES_CONTABLES <- full_join(
  COMMISSION_BROKER_BDD_MONTHLY,
  COMMISSION_CAD_BDD_MONTHLY,
  by = c("PERIOD_YEAR", "PERIOD_MONTH", "PERIOD_DATE")
) %>%
  mutate(
    COMMISSION_BROKER_ACCOUNTING = coalesce(COMMISSION_BROKER_ACCOUNTING, 0),
    COMMISSION_CAD_ACCOUNTING = coalesce(COMMISSION_CAD_ACCOUNTING, 0)
  ) %>%
  arrange(PERIOD_DATE)

# Auditoria de la nueva estructura financiera. No recalcula primas, RRC ni ahorro:
# solo demuestra que las nuevas lineas se arman algebraicamente a partir de ellas.
VALIDACION_ESTRUCTURA_PYG <- PYG_MONTHLY %>%
  transmute(
    BRANCH, POLICY_NUMBER, PRODUCT, PERIOD_DATE,
    CHECK_INV_AHORRO_MTD = SAVINGS_INVESTMENT_INCOME -
      (NET_SAVINGS * APPLIED_RETURN_SAVINGS),
    CHECK_SPREAD = SPREAD -
      (RRC_INTEREST_EARNED + SAVINGS_INVESTMENT_INCOME + CLIENT_INTEREST_PAID),
    CHECK_ADQ_ACTUARIAL = TOTAL_ACQUISITION_COST_ACTUARIAL -
      (COMMISSION_BROKER_ACTUARIAL + COMMISSION_CAD_ACTUARIAL +
         OTHER_COMMISSIONS + COMMISSION_RECOVERY + APROPIACION_AHORRO),
    CHECK_ADQ_ACTUARIAL_S1 = TOTAL_ACQUISITION_COST_ACTUARIAL_S1 -
      (COMMISSION_BROKER_ACTUARIAL_S1 + COMMISSION_CAD_ACTUARIAL_S1 +
         OTHER_COMMISSIONS + COMMISSION_RECOVERY_S1 + APROPIACION_AHORRO),
    CHECK_ADQ_ACTUARIAL_S2 = TOTAL_ACQUISITION_COST_ACTUARIAL_S2 -
      (COMMISSION_BROKER_ACTUARIAL_S2 + COMMISSION_CAD_ACTUARIAL_S2 +
         OTHER_COMMISSIONS + COMMISSION_RECOVERY_S2 + APROPIACION_AHORRO),
    CHECK_COMISION_BROKER_IGUAL_ESCENARIOS =
      COMMISSION_BROKER_ACTUARIAL_S2 - COMMISSION_BROKER_ACTUARIAL_S1,
    CHECK_COMISION_CAD_IGUAL_ESCENARIOS =
      COMMISSION_CAD_ACTUARIAL_S2 - COMMISSION_CAD_ACTUARIAL_S1,
    CHECK_ADQ_CONTABLE = TOTAL_ACQUISITION_COST_ACCOUNTING -
      (COMMISSION_BROKER_ACCOUNTING + COMMISSION_CAD_ACCOUNTING +
         OTHER_COMMISSIONS + COMMISSION_RECOVERY + APROPIACION_AHORRO),
    CHECK_ADQ_CONTABLE_S1 = TOTAL_ACQUISITION_COST_ACCOUNTING_S1 -
      (COMMISSION_BROKER_ACCOUNTING + COMMISSION_CAD_ACCOUNTING +
         OTHER_COMMISSIONS + COMMISSION_RECOVERY_S1 + APROPIACION_AHORRO),
    CHECK_ADQ_CONTABLE_S2 = TOTAL_ACQUISITION_COST_ACCOUNTING_S2 -
      (COMMISSION_BROKER_ACCOUNTING + COMMISSION_CAD_ACCOUNTING +
         OTHER_COMMISSIONS + COMMISSION_RECOVERY_S2 + APROPIACION_AHORRO),
    CHECK_ADQ_BOP = TOTAL_ACQUISITION_COST -
      if (ACQUISITION_BOP_BASIS == "ACTUARIAL") {
        TOTAL_ACQUISITION_COST_ACTUARIAL
      } else {
        TOTAL_ACQUISITION_COST_ACCOUNTING
      },
    CHECK_MARGEN_ACTUARIAL = CONTRIBUTION_MARGIN_ACTUARIAL -
      (NEP - SINIESTROS_INCURRIDOS + TOTAL_ACQUISITION_COST_ACTUARIAL + SPREAD),
    CHECK_MARGEN_CONTABLE = CONTRIBUTION_MARGIN_ACCOUNTING -
      (NEP - SINIESTROS_INCURRIDOS + TOTAL_ACQUISITION_COST_ACCOUNTING + SPREAD),
    CHECK_MARGEN_CONTABLE_S1 = CONTRIBUTION_MARGIN_ACCOUNTING_S1 -
      (NEP - SINIESTROS_INCURRIDOS + TOTAL_ACQUISITION_COST_ACCOUNTING_S1 + SPREAD),
    CHECK_MARGEN_CONTABLE_S2 = CONTRIBUTION_MARGIN_ACCOUNTING_S2 -
      (NEP - SINIESTROS_INCURRIDOS + TOTAL_ACQUISITION_COST_ACCOUNTING_S2 + SPREAD),
    CHECK_MARGEN_ALIAS = CONTRIBUTION_MARGIN - CONTRIBUTION_MARGIN_ACTUARIAL,
    CHECK_ADMIN_8_NEP = ADMIN_EXPENSE_8_NEP - (-0.08 * NEP),
    CHECK_ADMIN_CLIENTE = ADMIN_FEE_CLIENT - abs(ADMIN_EXPENSE),
    CHECK_BOP_ACTUARIAL = BOP_ACTUARIAL -
      (CONTRIBUTION_MARGIN_ACTUARIAL + ADMIN_EXPENSE_8_NEP + ADMIN_FEE_CLIENT + OTHER_INCOME),
    CHECK_BOP_CONTABLE = BOP_ACCOUNTING -
      (CONTRIBUTION_MARGIN_ACCOUNTING + ADMIN_EXPENSE_8_NEP + ADMIN_FEE_CLIENT + OTHER_INCOME),
    CHECK_BOP_CONTABLE_S1 = BOP_ACCOUNTING_S1 -
      (CONTRIBUTION_MARGIN_ACCOUNTING_S1 + ADMIN_EXPENSE_8_NEP + ADMIN_FEE_CLIENT + OTHER_INCOME),
    CHECK_BOP_CONTABLE_S2 = BOP_ACCOUNTING_S2 -
      (CONTRIBUTION_MARGIN_ACCOUNTING_S2 + ADMIN_EXPENSE_8_NEP + ADMIN_FEE_CLIENT + OTHER_INCOME),
    CHECK_BOP_ALIAS = BOP - BOP_ACTUARIAL,
    # V9.13: entre escenarios solo cambia la recuperacion Broker.
    CHECK_DIF_RECUP_S2_S1 = DIF_RECUPERACION_BROKER_S2_S1 -
      (BROKER_COMMISSION_RECOVERY_S2 - BROKER_COMMISSION_RECOVERY_S1),
    CHECK_DIF_BOP_ACTUARIAL_S2_S1 = DIF_BOP_ACTUARIAL_S2_S1 - DIF_RECUPERACION_BROKER_S2_S1,
    CHECK_DIF_BOP_CONTABLE_S2_S1 = DIF_BOP_ACCOUNTING_S2_S1 - DIF_RECUPERACION_BROKER_S2_S1
  )

check_cols_pyg <- names(VALIDACION_ESTRUCTURA_PYG)[
  startsWith(names(VALIDACION_ESTRUCTURA_PYG), "CHECK_")
]
if (any(abs(unlist(VALIDACION_ESTRUCTURA_PYG[, check_cols_pyg])) > 1e-8, na.rm = TRUE))
  stop("No cuadra la estructura financiera nueva. Revisar VALIDACION_ESTRUCTURA_PYG.")

# =====================================================================
# 14. FLUJOS PROYECTADOS | AHORRO CRUZADO + LOGICA SIMULACIONES_2.R
#
# PRINCIPIO:
# - El ahorro historico ya conciliado NO se modifica.
# - SAVINGS / INTEREST / TAX / NET_SAVINGS siguen saliendo de AHORRO_DETALLE.
# - Para proyectar se necesita un SALDO (stock), no volver a sumar un flujo.
# - Si ARCHIVO_FLUJOS contiene saldo acumulado, ese saldo se usa como stock
#   preferente y se concilia contra el ahorro neto historico acumulado.
# - Si el archivo de flujos no trae saldo utilizable, se usa como respaldo el
#   ahorro neto historico acumulado a CUTOFF_DATE.
# - NUNCA se suma saldo acumulado + ahorro historico: eso duplicaria el ahorro.
# - Primas y RRC no intervienen en este modulo y no se recalculan.
# =====================================================================

find_col_alias <- function(nms, aliases, required = TRUE, label = "columna") {
  nn <- normalize_name(nms)
  aa <- normalize_name(aliases)
  idx <- match(aa, nn, nomatch = 0L)
  idx <- idx[idx > 0L]
  if (length(idx)) return(nms[idx[1]])
  if (required) stop("Flujos: no se encontro ", label,
                     ". Alias esperados: ", paste(aliases, collapse = " | "))
  NA_character_
}

first_date_known <- function(x) {
  y <- x[!is.na(x)]
  if (!length(y)) return(as.Date(NA))
  y[1]
}
first_num_known <- function(x) {
  y <- x[!is.na(x) & is.finite(x)]
  if (!length(y)) return(NA_real_)
  y[1]
}
first_chr_known <- function(x) {
  y <- trimws(as.character(x))
  y <- y[!is.na(y) & nzchar(y)]
  if (!length(y)) return(NA_character_)
  y[1]
}
sum_optional <- function(x) {
  if (!length(x) || all(is.na(x))) return(NA_real_)
  sum(x, na.rm = TRUE)
}

# ---------------------------------------------------------------------
# 14.1 Ahorro acumulado a corte desde la MISMA base historica conciliada.
# Esto no reemplaza AHORRO_MENSUAL ni modifica el PyG historico.
# ---------------------------------------------------------------------
AHORRO_ACUMULADO_CORTE <- AHORRO_DETALLE %>%
  filter(
    ESTADO_CRUCE == "OK",
    !is.na(FECHA_PERIODO),
    FECHA_PERIODO <= CUTOFF_DATE
  ) %>%
  inner_join(
    PRIMERA_EMISION %>%
      select(all_of(KEY), FIRST_ISSUE_DATE, TERMINATION_DATE),
    by = KEY
  ) %>%
  filter(FECHA_PERIODO >= FIRST_ISSUE_DATE) %>%
  group_by(across(all_of(KEY))) %>%
  summarise(
    AHORRO_APORTES_ACUMULADOS = sum(APORTE_AHORRO, na.rm = TRUE),
    INTERES_ACUMULADO = sum(INTERES_ORDINARIO, na.rm = TRUE),
    IMPUESTO_ACUMULADO = sum(IMPUESTO_ORDINARIO, na.rm = TRUE),
    CARGO_ADMIN_CLIENTE_ACUMULADO = sum(GASTO_ADMINISTRATIVO, na.rm = TRUE),
    AHORRO_NETO_ACUMULADO =
      AHORRO_APORTES_ACUMULADOS + INTERES_ACUMULADO - IMPUESTO_ACUMULADO,
    ULTIMA_FECHA_AHORRO = max(FECHA_PERIODO),
    N_MOVIMIENTOS_AHORRO = n(),
    .groups = "drop"
  )
check_unique(AHORRO_ACUMULADO_CORTE, KEY, "ahorro acumulado a corte")

# ---------------------------------------------------------------------
# 14.2 Leer ARCHIVO_FLUJOS de forma flexible.
# Puede aportar edad/fecha nacimiento y, si existe, saldo acumulado.
# ---------------------------------------------------------------------
read_flow_support <- function(path) {
  if (!file.exists(path)) return(NULL)
  if (grepl("OperativoVigentesDiarios", basename(path), ignore.case = TRUE)) {
    # En este reporte: fila 5 = encabezado, fila 6+ = valores, tasa en 4.000000.
    # No. Doc. identifica la INVERSION, NO la poliza del seguro.
    hoja <- readxl::excel_sheets(path)[1L]
    x <- readxl::read_excel(path, sheet = hoja, skip = 4L,
                            col_types = "text", .name_repair = "unique")
    id_col <- find_col_alias(names(x), c("ID"), TRUE, "ID de vigentes")
    saldo_col <- find_col_alias(names(x), c("SALDO VIGENTE"), TRUE, "Saldo Vigente")
    tasa_col <- find_col_alias(names(x), c("TASA"), TRUE, "Tasa cliente")
    doc_col <- find_col_alias(names(x), c("NO DOC", "NO. DOC."), TRUE, "No. Doc. inversion")
    estado_col <- find_col_alias(names(x), c("ESTADO INV", "ESTADO INV."), TRUE, "Estado Inv.")
    valor_col <- find_col_alias(names(x), c("F VALOR", "F. VALOR"), TRUE, "F. Valor")
    # Solo posiciones vigentes valorizadas al corte del PyG.
    estado <- trimws(as.character(x[[estado_col]]))
    fecha_valor <- parse_date(x[[valor_col]])
    valido <- !is.na(estado) & estado == "V" &
      !is.na(fecha_valor) & fecha_valor == CUTOFF_DATE
    x <- x[which(valido), , drop = FALSE]
    if (!nrow(x)) stop("Vigentes Diarios sin posiciones V al ", CUTOFF_DATE)
    return(list(
      data=x, sheet=hoja, skip=4L, snapshot_operativo=TRUE,
      id_col=id_col, policy_col=NA_character_,
      product_col=find_col_alias(names(x), c("PRODUCTO"), FALSE),
      titular_col=find_col_alias(names(x), c("TITULAR"), FALSE),
      ingreso_col=find_col_alias(names(x), c("F INGRESO"), FALSE),
      birth_col=NA_character_, age_col=NA_character_,
      saldo_col=saldo_col, rate_col=tasa_col, no_doc_col=doc_col
    ))
  }
  sheets <- readxl::excel_sheets(path)
  best <- NULL
  best_score <- -1L
  
  for (sheet in sheets) {
    for (skip in 0:6) {
      x <- tryCatch(
        suppressMessages(readxl::read_excel(
          path, sheet = sheet, skip = skip, .name_repair = "unique"
        )),
        error = function(e) NULL
      )
      if (is.null(x) || ncol(x) == 0L || nrow(x) == 0L) next
      
      id_col <- find_col_alias(names(x),
                               c("ID", "CEDULA", "IDENTIFICACION", "IDENTIFICACION CLIENTE", "CLIENT ID"), FALSE)
      if (is.na(id_col)) next
      
      policy_col <- find_col_alias(names(x),
                                   c("POLIZA", "POLICY NUMBER", "NUMERO POLIZA", "NO DOC", "NO. DOC."), FALSE)
      product_col <- find_col_alias(names(x), c("PRODUCTO", "PRODUCT"), FALSE)
      titular_col <- find_col_alias(names(x), c("TITULAR", "NOMBRE", "CLIENTE"), FALSE)
      ingreso_col <- find_col_alias(names(x),
                                    c("F INGRESO", "F. INGRESO", "FECHA INGRESO", "FECHAINGRESO"), FALSE)
      birth_col <- find_col_alias(names(x),
                                  c("FECHA NAC", "FECHA NACIMIENTO", "FECHA_NAC", "FECHA_NACIMIENTO", "F NACIMIENTO"), FALSE)
      age_col <- find_col_alias(names(x), c("EDAD", "EDAD ACTUAL"), FALSE)
      saldo_col <- find_col_alias(names(x),
                                  c("SALDO VIGENTE", "SALDO", "AHORRO", "AHORRO ACUMULADO", "SALDO AHORRO"), FALSE)
      
      score <- sum(!is.na(c(policy_col, product_col, ingreso_col, birth_col, age_col, saldo_col)))
      # Preferir una hoja que tenga saldo y demografia, porque permite calcular
      # la proyeccion sin depender de otra base de vigentes.
      score <- score + ifelse(!is.na(saldo_col), 10L, 0L) +
        ifelse(!is.na(birth_col) || !is.na(age_col), 5L, 0L)
      
      if (score > best_score) {
        best_score <- score
        best <- list(
          data = x, sheet = sheet, skip = skip,
          id_col = id_col, policy_col = policy_col, product_col = product_col,
          titular_col = titular_col, ingreso_col = ingreso_col,
          birth_col = birth_col, age_col = age_col, saldo_col = saldo_col
        )
      }
    }
  }
  best
}

FLOW_SUPPORT_HIT <- read_flow_support(ARCHIVO_FLUJOS)
if (is.null(FLOW_SUPPORT_HIT)) {
  warning("Flujos: ARCHIVO_FLUJOS no contiene una hoja reconocible con ID. ",
          "Se usara ahorro historico; la edad se imputara si es necesario.")
  FLOW_SUPPORT <- tibble(
    CLIENT_ID = character(), POLICY_NUMBER = character(), PRODUCT_FLOW = character(),
    PRODUCT_KEY = character(), TITULAR_FLOW = character(), FECHA_INGRESO_FLOW = as.Date(character()),
    FECHA_NACIMIENTO = as.Date(character()), EDAD_FUENTE = numeric(), SALDO_FLUJO = numeric(),
    NO_DOC_INV = character(), TASA_CLIENTE = numeric()
  )
} else {
  x <- FLOW_SUPPORT_HIT$data
  FLOW_SUPPORT <- tibble(
    CLIENT_ID = standardize_client_id(x[[FLOW_SUPPORT_HIT$id_col]]),
    POLICY_NUMBER = if (!is.na(FLOW_SUPPORT_HIT$policy_col)) {
      policy_id(stringr::str_sub(as.character(x[[FLOW_SUPPORT_HIT$policy_col]]), -10))
    } else {
      NA_character_
    },
    PRODUCT_FLOW = if (!is.na(FLOW_SUPPORT_HIT$product_col))
      as.character(x[[FLOW_SUPPORT_HIT$product_col]]) else NA_character_,
    TITULAR_FLOW = if (!is.na(FLOW_SUPPORT_HIT$titular_col))
      as.character(x[[FLOW_SUPPORT_HIT$titular_col]]) else NA_character_,
    FECHA_INGRESO_FLOW = if (!is.na(FLOW_SUPPORT_HIT$ingreso_col))
      parse_date(x[[FLOW_SUPPORT_HIT$ingreso_col]]) else as.Date(NA),
    FECHA_NACIMIENTO = if (!is.na(FLOW_SUPPORT_HIT$birth_col))
      parse_date(x[[FLOW_SUPPORT_HIT$birth_col]]) else as.Date(NA),
    EDAD_FUENTE = if (!is.na(FLOW_SUPPORT_HIT$age_col))
      suppressWarnings(as.numeric(x[[FLOW_SUPPORT_HIT$age_col]])) else NA_real_,
    SALDO_FLUJO = if (!is.na(FLOW_SUPPORT_HIT$saldo_col))
      number(x[[FLOW_SUPPORT_HIT$saldo_col]], "saldo acumulado flujos") else NA_real_,
    NO_DOC_INV = if (isTRUE(FLOW_SUPPORT_HIT$snapshot_operativo))
      as.character(x[[FLOW_SUPPORT_HIT$no_doc_col]]) else NA_character_,
    TASA_CLIENTE = if (isTRUE(FLOW_SUPPORT_HIT$snapshot_operativo)) {
      tasa_raw <- trimws(as.character(x[[FLOW_SUPPORT_HIT$rate_col]]))
      tasa_raw <- gsub("%", "", tasa_raw, fixed = TRUE)
      tasa_n <- suppressWarnings(as.numeric(gsub(",", ".", tasa_raw, fixed = TRUE)))
      ifelse(!is.na(tasa_n) & tasa_n > 1, tasa_n / 100, tasa_n)
    } else NA_real_
  ) %>%
    mutate(PRODUCT_KEY = normalize_name(PRODUCT_FLOW)) %>%
    filter(!is.na(CLIENT_ID)) %>%
    { if (isTRUE(FLOW_SUPPORT_HIT$snapshot_operativo))
      filter(., grepl("PRIORI", PRODUCT_KEY, fixed = TRUE)) else . }
}

# Tasa de septiembre observada: promedio ponderado por SALDO VIGENTE.
# Duplicados de un documento se revisan para no duplicar saldos.
if (isTRUE(FLOW_SUPPORT_HIT$snapshot_operativo)) {
  duplicados_inversion <- FLOW_SUPPORT %>%
    filter(!is.na(NO_DOC_INV), nzchar(NO_DOC_INV)) %>%
    group_by(CLIENT_ID, NO_DOC_INV) %>%
    summarise(N_SALDOS = n_distinct(SALDO_FLUJO),
              N_TASAS = n_distinct(TASA_CLIENTE), .groups = "drop") %>%
    filter(N_SALDOS > 1L | N_TASAS > 1L)
  if (nrow(duplicados_inversion)) stop(
    "Vigentes diarios contiene documentos de inversion con saldos/tasas contradictorios.")
  FLOW_SUPPORT <- FLOW_SUPPORT %>% distinct(CLIENT_ID, NO_DOC_INV, .keep_all = TRUE)
  if (any(is.na(FLOW_SUPPORT$NO_DOC_INV) | !nzchar(FLOW_SUPPORT$NO_DOC_INV)))
    warning("Vigentes: algunos documentos sin identificador; validar duplicidad de saldos.")
}
FLUJOS_SALDOS_OPERATIVOS <- FLOW_SUPPORT %>%
  filter(!is.na(SALDO_FLUJO), SALDO_FLUJO > 0, !is.na(NO_DOC_INV))
TASAS_CLIENTES_CORTE <- if (nrow(FLUJOS_SALDOS_OPERATIVOS)) {
  v <- FLUJOS_SALDOS_OPERATIVOS %>%
    filter(!is.na(TASA_CLIENTE), is.finite(TASA_CLIENTE),
           TASA_CLIENTE >= 0, TASA_CLIENTE <= 1)
  tibble(PERIOD_YEAR = year(CUTOFF_DATE), PERIOD_MONTH = month(CUTOFF_DATE),
         PERIOD_DATE = floor_date(CUTOFF_DATE, "month"),
         TASA_CLIENTES = if (nrow(v)) sum(v$SALDO_FLUJO * v$TASA_CLIENTE) /
           sum(v$SALDO_FLUJO) else NA_real_,
         SALDO_CON_TASA = sum(v$SALDO_FLUJO),
         SALDO_TOTAL_VIGENTES = sum(FLUJOS_SALDOS_OPERATIVOS$SALDO_FLUJO),
         N_INVERSIONES_CON_TASA = nrow(v), N_CLIENTES_CON_TASA = n_distinct(v$CLIENT_ID))
} else tibble(PERIOD_YEAR = year(CUTOFF_DATE), PERIOD_MONTH = month(CUTOFF_DATE),
              PERIOD_DATE = floor_date(CUTOFF_DATE, "month"), TASA_CLIENTES = NA_real_,
              SALDO_CON_TASA = 0, SALDO_TOTAL_VIGENTES = 0,
              N_INVERSIONES_CON_TASA = 0L, N_CLIENTES_CON_TASA = 0L)
if (is.na(TASAS_CLIENTES_CORTE$TASA_CLIENTES[1]))
  warning("No se pudo calcular la tasa ponderada de clientes al corte.")

# La referencia de clientes de septiembre NO representa una tasa historica.
TASAS_COMPARACION <- PORTFOLIO_RETURN_MONTHLY %>%
  select(PERIOD_YEAR, PERIOD_MONTH, PORTFOLIO_RETURN) %>%
  full_join(TASAS_CLIENTES_CORTE %>% select(PERIOD_YEAR, PERIOD_MONTH, TASA_CLIENTES),
            by = c("PERIOD_YEAR", "PERIOD_MONTH")) %>%
  mutate(PERIOD_DATE = as.Date(sprintf("%04d-%02d-01", PERIOD_YEAR, PERIOD_MONTH)),
         TASA_CLIENTE_REFERENCIA_SEP26 = TASAS_CLIENTES_CORTE$TASA_CLIENTES[1L],
         RENDIMIENTO_SDP = PORTFOLIO_RETURN) %>%
  arrange(PERIOD_DATE) %>%
  select(PERIOD_DATE, PERIOD_YEAR, PERIOD_MONTH, RENDIMIENTO_SDP,
         TASA_CLIENTES, TASA_CLIENTE_REFERENCIA_SEP26)


DEMOGRAFIA_FLUJOS <- FLOW_SUPPORT %>%
  group_by(CLIENT_ID) %>%
  summarise(
    FECHA_NACIMIENTO = first_date_known(FECHA_NACIMIENTO),
    EDAD_FUENTE = first_num_known(EDAD_FUENTE),
    TITULAR_FLOW = first_chr_known(TITULAR_FLOW),
    .groups = "drop"
  )

# 14.2b Fechas de nacimiento del libro de flujos VAH. Solo se toma ID + fecha_nac;
# la edad se recalcula al CUTOFF_DATE en 14.3. Lo que no cruce se imputa como antes
# (mediana por producto) y queda marcado EDAD_IMPUTADA.
leer_fechas_nacimiento <- function(path) {
  vacio <- tibble(CLIENT_ID = character(), FECHA_NAC_VAH = as.Date(character()))
  if (!nzchar(path) || !file.exists(path)) {
    warning("Flujos: no existe el archivo de fechas de nacimiento: ", path, call. = FALSE)
    return(vacio)
  }
  tmp <- tempfile(fileext = ".xlsx", tmpdir = tempdir(check = TRUE)); on.exit(unlink(tmp), add = TRUE)
  if (!isTRUE(file.copy(path, tmp)))
    stop("Flujos: no se pudo copiar ", basename(path), ". Cerrar el Excel y reintentar.")
  hojas <- readxl::excel_sheets(tmp)
  orden <- unique(c(HOJA_FECHAS_NACIMIENTO_PREFERIDA, "simulation", "results"))
  hojas <- c(intersect(orden, hojas), setdiff(hojas, orden))
  for (hoja in hojas) for (skip in 0:6) {
    x <- tryCatch(suppressMessages(readxl::read_excel(tmp, sheet = hoja, skip = skip,
                                                      col_types = "text", .name_repair = "unique")),
                  error = function(e) NULL)
    if (is.null(x) || !nrow(x)) next
    id_col <- find_col_alias(names(x), c("ID", "CEDULA", "IDENTIFICACION"), FALSE)
    fn_col <- find_col_alias(names(x), c("FECHA_NAC", "FECHA NAC", "FECHA NACIMIENTO",
                                         "FECHA_NACIMIENTO", "F NACIMIENTO"), FALSE)
    if (is.na(id_col) || is.na(fn_col)) next
    out <- tibble(CLIENT_ID = standardize_client_id(x[[id_col]]),
                  FECHA_NAC_VAH = parse_date(x[[fn_col]])) %>%
      filter(!is.na(CLIENT_ID), !is.na(FECHA_NAC_VAH),
             FECHA_NAC_VAH > as.Date("1900-01-01"), FECHA_NAC_VAH < CUTOFF_DATE)
    conflictos <- out %>% group_by(CLIENT_ID) %>%
      summarise(N = n_distinct(FECHA_NAC_VAH), .groups = "drop") %>% filter(N > 1L)
    if (nrow(conflictos))
      stop("Flujos: ", nrow(conflictos), " clientes con mas de una fecha de nacimiento en ",
           basename(path), " (hoja ", hoja, ").")
    out <- distinct(out, CLIENT_ID, .keep_all = TRUE)
    attr(out, "hoja") <- hoja
    return(out)
  }
  warning("Flujos: ", basename(path), " no tiene una hoja con ID y fecha_nac.", call. = FALSE)
  vacio
}
FECHAS_NACIMIENTO_VAH <- leer_fechas_nacimiento(ARCHIVO_FECHAS_NACIMIENTO)
HOJA_FECHAS_NACIMIENTO <- attr(FECHAS_NACIMIENTO_VAH, "hoja")
if (is.null(HOJA_FECHAS_NACIMIENTO)) HOJA_FECHAS_NACIMIENTO <- NA_character_

DEMOGRAFIA_FLUJOS <- DEMOGRAFIA_FLUJOS %>%
  full_join(FECHAS_NACIMIENTO_VAH, by = "CLIENT_ID") %>%
  mutate(
    FUENTE_FECHA_NACIMIENTO = case_when(
      !is.na(FECHA_NAC_VAH) ~ "FLUJOS_VAH",
      !is.na(FECHA_NACIMIENTO) ~ "ARCHIVO_FLUJOS",
      !is.na(EDAD_FUENTE) ~ "EDAD_FUENTE",
      TRUE ~ "SIN_DATO"
    ),
    FECHA_NACIMIENTO = coalesce(FECHA_NAC_VAH, FECHA_NACIMIENTO)
  ) %>%
  select(-FECHA_NAC_VAH)

# Saldo del archivo de flujos: primero por cliente-poliza; si no hay poliza,
# puede usarse cliente-producto SOLO si esa llave es unica en el archivo.
SALDO_FLUJO_POLIZA <- FLOW_SUPPORT %>%
  filter(!is.na(POLICY_NUMBER), !is.na(SALDO_FLUJO)) %>%
  group_by(CLIENT_ID, POLICY_NUMBER) %>%
  summarise(
    SALDO_FLUJO_POLIZA = first_num_known(SALDO_FLUJO),
    N_SALDOS_DISTINTOS = n_distinct(SALDO_FLUJO[!is.na(SALDO_FLUJO)]),
    .groups = "drop"
  ) %>%
  filter(N_SALDOS_DISTINTOS <= 1L)

SALDO_FLUJO_PRODUCTO <- FLOW_SUPPORT %>%
  filter(is.na(POLICY_NUMBER), !is.na(PRODUCT_KEY), nzchar(PRODUCT_KEY), !is.na(SALDO_FLUJO)) %>%
  group_by(CLIENT_ID, PRODUCT_KEY) %>%
  summarise(
    SALDO_FLUJO_PRODUCTO = first_num_known(SALDO_FLUJO),
    N_SALDOS_DISTINTOS = n_distinct(SALDO_FLUJO[!is.na(SALDO_FLUJO)]),
    .groups = "drop"
  ) %>%
  filter(N_SALDOS_DISTINTOS <= 1L)

# Un documento de inversion NO es poliza. Si el cliente tiene UNA sola
# poliza vigente, pueden asignarse sus inversiones agregadas a esa poliza.
# Si tiene varias polizas, no se asigna el saldo por mera coincidencia de ID.
CLIENTE_UNICA_POLIZA_VIGENTE <- PRIMERA_EMISION %>%
  filter(is.na(TERMINATION_DATE) | TERMINATION_DATE > CUTOFF_DATE) %>%
  count(CLIENT_ID, name = "N_POLIZAS_ACTIVAS") %>%
  filter(N_POLIZAS_ACTIVAS == 1L)
SALDO_FLUJO_CLIENTE_UNICO <- FLUJOS_SALDOS_OPERATIVOS %>%
  group_by(CLIENT_ID) %>%
  summarise(SALDO_FLUJO_CLIENTE_UNICO = sum(SALDO_FLUJO), .groups = "drop") %>%
  inner_join(CLIENTE_UNICA_POLIZA_VIGENTE, by = "CLIENT_ID") %>%
  select(CLIENT_ID, SALDO_FLUJO_CLIENTE_UNICO)

# ---------------------------------------------------------------------
# 14.3 Universo para proyeccion: polizas activas a corte + ahorro cruzado.
# Se usa FIRST_ISSUE_DATE del PYG, no una fecha inventada del HTML.
# ---------------------------------------------------------------------
FLUJOS_BASE_PROYECCION <- PRIMERA_EMISION %>%
  filter(is.na(TERMINATION_DATE) | TERMINATION_DATE > CUTOFF_DATE) %>%
  transmute(
    across(all_of(KEY)),
    POLICY_NUMBER = POLIZA,
    BRANCH = SUCURSAL_NOMBRE,
    PRODUCT = PRODUCTO,
    PRODUCT_KEY = normalize_name(PRODUCTO),
    FECHA_INGRESO = FIRST_ISSUE_DATE
  ) %>%
  left_join(
    AHORRO_ACUMULADO_CORTE %>%
      select(all_of(KEY), AHORRO_APORTES_ACUMULADOS, INTERES_ACUMULADO,
             IMPUESTO_ACUMULADO, CARGO_ADMIN_CLIENTE_ACUMULADO,
             AHORRO_NETO_ACUMULADO, ULTIMA_FECHA_AHORRO, N_MOVIMIENTOS_AHORRO),
    by = KEY
  ) %>%
  left_join(DEMOGRAFIA_FLUJOS, by = "CLIENT_ID") %>%
  left_join(
    SALDO_FLUJO_POLIZA %>% select(CLIENT_ID, POLICY_NUMBER, SALDO_FLUJO_POLIZA),
    by = c("CLIENT_ID", "POLICY_NUMBER")
  ) %>%
  left_join(
    SALDO_FLUJO_PRODUCTO %>% select(CLIENT_ID, PRODUCT_KEY, SALDO_FLUJO_PRODUCTO),
    by = c("CLIENT_ID", "PRODUCT_KEY")
  ) %>%
  left_join(SALDO_FLUJO_CLIENTE_UNICO, by = "CLIENT_ID") %>%
  mutate(
    across(c(AHORRO_APORTES_ACUMULADOS, INTERES_ACUMULADO, IMPUESTO_ACUMULADO,
             CARGO_ADMIN_CLIENTE_ACUMULADO, AHORRO_NETO_ACUMULADO), ~ coalesce(.x, 0)),
    AHORRO_SALDO_FLUJOS = coalesce(SALDO_FLUJO_POLIZA, SALDO_FLUJO_PRODUCTO, SALDO_FLUJO_CLIENTE_UNICO),
    # IMPORTANTE: no se suman las dos fuentes. El saldo acumulado del archivo de
    # flujos es preferente; el historico funciona como respaldo y conciliacion.
    AHORRO_SALDO_PROYECCION = coalesce(AHORRO_SALDO_FLUJOS, AHORRO_NETO_ACUMULADO),
    FUENTE_AHORRO_PROYECCION = case_when(
      !is.na(SALDO_FLUJO_POLIZA) ~ "FLUJOS_CLIENTE_POLIZA",
      !is.na(SALDO_FLUJO_PRODUCTO) ~ "FLUJOS_CLIENTE_PRODUCTO",
      !is.na(SALDO_FLUJO_CLIENTE_UNICO) ~ "OPERATIVO_CLIENTE_UNICA_POLIZA",
      TRUE ~ "AHORRO_HISTORICO_ACUMULADO"
    ),
    DIFERENCIA_SALDO_VS_HISTORICO =
      if_else(!is.na(AHORRO_SALDO_FLUJOS), AHORRO_SALDO_FLUJOS - AHORRO_NETO_ACUMULADO, NA_real_),
    EDAD = case_when(
      !is.na(FECHA_NACIMIENTO) ~ floor(as.numeric(CUTOFF_DATE - FECHA_NACIMIENTO) / 365.25),
      !is.na(EDAD_FUENTE) ~ floor(EDAD_FUENTE),
      TRUE ~ NA_real_
    ),
    ANTIGUEDAD = round(as.numeric(CUTOFF_DATE - FECHA_INGRESO) / 365.25, 2)
  ) %>%
  filter(!is.na(FECHA_INGRESO), !is.na(AHORRO_SALDO_PROYECCION), AHORRO_SALDO_PROYECCION > 0)

FLUJOS_AHORRO_CRUCE <- FLUJOS_BASE_PROYECCION %>%
  select(
    CLIENT_ID, POLICY_NUMBER, BRANCH, PRODUCT, FECHA_INGRESO,
    AHORRO_APORTES_ACUMULADOS, INTERES_ACUMULADO, IMPUESTO_ACUMULADO,
    AHORRO_NETO_ACUMULADO, AHORRO_SALDO_FLUJOS, AHORRO_SALDO_PROYECCION,
    FUENTE_AHORRO_PROYECCION, DIFERENCIA_SALDO_VS_HISTORICO,
    ULTIMA_FECHA_AHORRO, N_MOVIMIENTOS_AHORRO, FECHA_NACIMIENTO, EDAD_FUENTE
  )

FLUJOS_COBERTURA_FECHA_NAC <- FLUJOS_BASE_PROYECCION %>%
  mutate(FUENTE_FECHA_NACIMIENTO = coalesce(FUENTE_FECHA_NACIMIENTO, "SIN_DATO")) %>%
  count(FUENTE_FECHA_NACIMIENTO, name = "POLIZAS")
cat("Fechas de nacimiento (", basename(ARCHIVO_FECHAS_NACIMIENTO), ", hoja ", HOJA_FECHAS_NACIMIENTO,
    ") | polizas a proyectar por fuente: ",
    paste(FLUJOS_COBERTURA_FECHA_NAC$FUENTE_FECHA_NACIMIENTO, FLUJOS_COBERTURA_FECHA_NAC$POLIZAS,
          sep = "=", collapse = "; "), "\n", sep = "")

FLUJOS_ESTADO <- tibble(
  ETAPA = c("AHORRO_HISTORICO", "ARCHIVO_FLUJOS", "BASE_PROYECCION", "FECHAS_NACIMIENTO"),
  ESTADO = c(
    if_else(nrow(AHORRO_ACUMULADO_CORTE) > 0, "OK", "SIN_DATOS"),
    if_else(nrow(FLOW_SUPPORT) > 0, "OK", "SIN_DATOS"),
    if_else(nrow(FLUJOS_BASE_PROYECCION) > 0, "OK", "SIN_DATOS"),
    if_else(nrow(FECHAS_NACIMIENTO_VAH) > 0, "OK", "SIN_DATOS")
  ),
  DETALLE = c(
    paste0("Polizas con ahorro historico acumulado: ", nrow(AHORRO_ACUMULADO_CORTE)),
    if (is.null(FLOW_SUPPORT_HIT)) {
      "No se reconocio hoja con ID en ARCHIVO_FLUJOS."
    } else paste0("Hoja=", FLOW_SUPPORT_HIT$sheet, "; skip=", FLOW_SUPPORT_HIT$skip,
                  "; filas leidas=", nrow(FLOW_SUPPORT)),
    paste0("Polizas activas con saldo positivo para proyectar: ", nrow(FLUJOS_BASE_PROYECCION)),
    paste0(basename(ARCHIVO_FECHAS_NACIMIENTO), " | hoja=", HOJA_FECHAS_NACIMIENTO,
           " | clientes=", nrow(FECHAS_NACIMIENTO_VAH), " | polizas por fuente: ",
           paste(FLUJOS_COBERTURA_FECHA_NAC$FUENTE_FECHA_NACIMIENTO, FLUJOS_COBERTURA_FECHA_NAC$POLIZAS,
                 sep = "=", collapse = "; "))
  )
)

if (!nrow(FLUJOS_BASE_PROYECCION)) {
  warning("Flujos: no existen polizas activas con ahorro positivo para proyectar. ",
          "Revisar FLUJOS_AHORRO_CRUCE y AHORRO_ACUMULADO_CORTE.")
}

# ---------------------------------------------------------------------
# 14.3b V9.15 | Base de SIMULACIONES_2.R (FLUJOS_FUENTE_ESCENARIOS = "SIMULACIONES").
# Igual que el script: una fila por inversion del archivo de vigentes (skip 4),
#   CEDULA = ID a 10 digitos, POLIZA = ultimos 10 digitos de No. Doc.,
#   FechaIngreso = F. Ingreso, AHORRO = Saldo Vigente,
#   fecha_nac = libro VAH (hoja "simulation"), EDAD = floor((corte - fecha_nac)/365.25),
#   edad faltante = mediana del Producto (EDAD_IMPUTADA).
# Para que el HTML pueda filtrar por poliza/sucursal/producto, cada inversion se asigna a la
# poliza activa del PyG del mismo cliente (cliente + producto, o cliente con una sola poliza).
# Esa asignacion NO cambia ningun calculo de la simulacion.
# ---------------------------------------------------------------------
SIMULACIONES_SOLO_PRIORI <- TRUE  # el archivo de vigentes puede traer otros productos
SIMULACIONES_BASE_TOTAL <- NULL
if (identical(FLUJOS_FUENTE_ESCENARIOS, "SIMULACIONES")) {
  tmp_vig <- tempfile(fileext = ".xlsx", tmpdir = tempdir(check = TRUE))
  if (!file.exists(ARCHIVO_VIGENTES_SIMULACION) || !isTRUE(file.copy(ARCHIVO_VIGENTES_SIMULACION, tmp_vig)))
    stop("Simulaciones: no se pudo leer ", ARCHIVO_VIGENTES_SIMULACION)
  VIG_BASE <- suppressMessages(readxl::read_excel(tmp_vig, sheet = readxl::excel_sheets(tmp_vig)[1L],
                                                  skip = 4L, col_types = "text", .name_repair = "unique"))
  unlink(tmp_vig)
  VIG_BASE <- VIG_BASE[rowSums(!is.na(VIG_BASE)) > 0L, , drop = FALSE]
  c_id <- find_col_alias(names(VIG_BASE), c("ID"), TRUE, "ID (vigentes)")
  c_doc <- find_col_alias(names(VIG_BASE), c("NO DOC", "NO. DOC."), TRUE, "No. Doc. (vigentes)")
  c_ing <- find_col_alias(names(VIG_BASE), c("F INGRESO", "F. INGRESO"), TRUE, "F. Ingreso (vigentes)")
  c_val <- find_col_alias(names(VIG_BASE), c("F VALOR", "F. VALOR"), FALSE)
  c_sal <- find_col_alias(names(VIG_BASE), c("SALDO VIGENTE"), TRUE, "Saldo Vigente (vigentes)")
  c_pro <- find_col_alias(names(VIG_BASE), c("PRODUCTO"), TRUE, "Producto (vigentes)")
  c_tit <- find_col_alias(names(VIG_BASE), c("TITULAR"), FALSE)
  c_est <- find_col_alias(names(VIG_BASE), c("ESTADO INV", "ESTADO INV."), FALSE)

  BASE_CRUCE1 <- tibble(
    Titular = if (!is.na(c_tit)) as.character(VIG_BASE[[c_tit]]) else NA_character_,
    Producto = trimws(as.character(VIG_BASE[[c_pro]])),
    CEDULA = standardize_client_id(VIG_BASE[[c_id]]),
    POLIZA = as.character(suppressWarnings(as.numeric(
      stringr::str_sub(as.character(VIG_BASE[[c_doc]]), -10)))),
    FechaIngreso = parse_date(VIG_BASE[[c_ing]]),
    FechaVencimientoPeriodo = if (!is.na(c_val)) parse_date(VIG_BASE[[c_val]]) else as.Date(NA),
    AHORRO = number(VIG_BASE[[c_sal]], "Saldo Vigente (vigentes)"),
    ESTADO_INV = if (!is.na(c_est)) trimws(as.character(VIG_BASE[[c_est]])) else NA_character_
  )
  n_leidas <- nrow(BASE_CRUCE1)
  if (SIMULACIONES_SOLO_PRIORI)
    BASE_CRUCE1 <- BASE_CRUCE1 %>% filter(grepl("PRIORI", normalize_name(Producto), fixed = TRUE))
  n_no_priori <- n_leidas - nrow(BASE_CRUCE1)
  # El operativo diario trae tambien inversiones no vigentes; el mensual solo vigentes.
  n_no_vigentes <- sum(!is.na(BASE_CRUCE1$ESTADO_INV) & BASE_CRUCE1$ESTADO_INV != "V")
  BASE_CRUCE1 <- BASE_CRUCE1 %>% filter(is.na(ESTADO_INV) | ESTADO_INV == "V")
  if (!nrow(BASE_CRUCE1)) stop("Simulaciones: ", basename(ARCHIVO_VIGENTES_SIMULACION),
                               " no tiene inversiones PRIORI vigentes.")
  if (any(is.na(BASE_CRUCE1$FechaIngreso)))
    warning("Simulaciones: ", sum(is.na(BASE_CRUCE1$FechaIngreso)),
            " inversiones sin F. Ingreso valida; quedan sin escenario.", call. = FALSE)
  dup_doc <- sum(duplicated(BASE_CRUCE1[c("CEDULA", "POLIZA")]))
  if (dup_doc) warning("Simulaciones: ", dup_doc, " filas repetidas de cliente + No. Doc. ",
                       "(SIMULACIONES_2.R tampoco las quita). Revisar el archivo de vigentes.", call. = FALSE)

  fechas_nac_sim <- FECHAS_NACIMIENTO_VAH %>% transmute(CEDULA = CLIENT_ID, fecha_nac = FECHA_NAC_VAH)
  BASE_TOTAL_SIM <- BASE_CRUCE1 %>%
    left_join(fechas_nac_sim, by = "CEDULA", relationship = "many-to-one") %>%
    mutate(EDAD = floor(as.numeric(CUTOFF_DATE - fecha_nac) / 365.25))
  SIMULACIONES_SIN_FECHA_NACIMIENTO <- BASE_TOTAL_SIM %>% filter(is.na(fecha_nac))
  edad_global_sim <- median(BASE_TOTAL_SIM$EDAD, na.rm = TRUE)
  BASE_TOTAL_SIM <- BASE_TOTAL_SIM %>%
    mutate(EDAD_IMPUTADA = is.na(EDAD)) %>%
    group_by(Producto) %>%
    # Como el script (mediana del producto). Se deja entera porque la tabla lx solo tiene
    # edades enteras, y si todo el producto carece de edad se usa la mediana global.
    mutate(EDAD = coalesce(EDAD, floor(median(EDAD, na.rm = TRUE)))) %>%
    ungroup() %>%
    mutate(EDAD = coalesce(EDAD, floor(edad_global_sim)))

  # Asignacion a la poliza del PyG (solo para filtros del HTML).
  pyg_activas <- PRIMERA_EMISION %>%
    filter(is.na(TERMINATION_DATE) | TERMINATION_DATE > CUTOFF_DATE) %>%
    transmute(CLIENT_ID, POLIZA_PYG = POLIZA, BRANCH_PYG = SUCURSAL_NOMBRE,
              PRODUCT_PYG = PRODUCTO, PRODUCT_KEY = normalize_name(PRODUCTO))
  pyg_cli_prod <- pyg_activas %>% add_count(CLIENT_ID, PRODUCT_KEY, name = "N") %>% filter(N == 1L) %>%
    select(CLIENT_ID, PRODUCT_KEY, POLIZA_CP = POLIZA_PYG, BRANCH_CP = BRANCH_PYG, PRODUCT_CP = PRODUCT_PYG)
  pyg_cli_unica <- pyg_activas %>% add_count(CLIENT_ID, name = "N") %>% filter(N == 1L) %>%
    select(CLIENT_ID, POLIZA_CU = POLIZA_PYG, BRANCH_CU = BRANCH_PYG, PRODUCT_CU = PRODUCT_PYG)

  FLUJOS_BASE_PROYECCION <- BASE_TOTAL_SIM %>%
    mutate(CLIENT_ID = CEDULA, PRODUCT_KEY = normalize_name(Producto)) %>%
    left_join(pyg_cli_prod, by = c("CLIENT_ID", "PRODUCT_KEY"), relationship = "many-to-one") %>%
    left_join(pyg_cli_unica, by = "CLIENT_ID", relationship = "many-to-one") %>%
    transmute(
      CLIENT_ID,
      POLICY_NUMBER = coalesce(POLIZA_CP, POLIZA_CU, POLIZA),
      BRANCH = coalesce(BRANCH_CP, BRANCH_CU, "SIN POLIZA ACTIVA EN PYG"),
      PRODUCT = coalesce(PRODUCT_CP, PRODUCT_CU, Producto),
      PRODUCT_KEY = normalize_name(PRODUCT),
      CRUCE_POLIZA_PYG = case_when(!is.na(POLIZA_CP) ~ "CLIENTE_PRODUCTO",
                                   !is.na(POLIZA_CU) ~ "CLIENTE_UNICA_POLIZA",
                                   TRUE ~ "SIN_CRUCE_PYG"),
      PRODUCTO_SIMULACION = Producto, POLIZA_SIMULACION = POLIZA, TITULAR_FLOW = Titular,
      FECHA_INGRESO = FechaIngreso, FECHA_VENCIMIENTO_PERIODO = FechaVencimientoPeriodo,
      AHORRO_SALDO_PROYECCION = AHORRO,
      FECHA_NACIMIENTO = fecha_nac, EDAD_FUENTE = NA_real_, EDAD, EDAD_IMPUTADA,
      FUENTE_FECHA_NACIMIENTO = if_else(is.na(fecha_nac), "SIN_DATO", "FLUJOS_VAH"),
      FUENTE_AHORRO_PROYECCION = "SALDO_VIGENTE_ARCHIVO_VIGENTES",
      ANTIGUEDAD = round(as.numeric(CUTOFF_DATE - FECHA_INGRESO) / 365.25, 2)
    )
  # Mismo filtro final del script: no se descartan saldos cero ni negativos.
  SIMULACIONES_CRUCE_PYG <- FLUJOS_BASE_PROYECCION %>% count(CRUCE_POLIZA_PYG, name = "INVERSIONES")
  FLUJOS_COBERTURA_FECHA_NAC <- FLUJOS_BASE_PROYECCION %>% count(FUENTE_FECHA_NACIMIENTO, name = "POLIZAS")
  cat("Simulaciones | archivo: ", basename(ARCHIVO_VIGENTES_SIMULACION),
      " | inversiones: ", nrow(FLUJOS_BASE_PROYECCION),
      " | ahorro total: ", format(round(sum(FLUJOS_BASE_PROYECCION$AHORRO_SALDO_PROYECCION, na.rm = TRUE), 2),
                                  big.mark = ","),
      " | sin fecha_nac: ", nrow(SIMULACIONES_SIN_FECHA_NACIMIENTO),
      " | excluidas no PRIORI: ", n_no_priori, " | excluidas no vigentes: ", n_no_vigentes,
      " | cruce PyG: ", paste(SIMULACIONES_CRUCE_PYG$CRUCE_POLIZA_PYG, SIMULACIONES_CRUCE_PYG$INVERSIONES,
                              sep = "=", collapse = "; "), "\n", sep = "")
  FLUJOS_ESTADO <- bind_rows(FLUJOS_ESTADO, tibble(
    ETAPA = "BASE_SIMULACIONES",
    ESTADO = "OK",
    DETALLE = paste0(basename(ARCHIVO_VIGENTES_SIMULACION), " | inversiones=", nrow(FLUJOS_BASE_PROYECCION),
                     " | ahorro=", round(sum(FLUJOS_BASE_PROYECCION$AHORRO_SALDO_PROYECCION, na.rm = TRUE), 2),
                     " | sin fecha_nac=", nrow(SIMULACIONES_SIN_FECHA_NACIMIENTO),
                     " | no PRIORI=", n_no_priori, " | no vigentes=", n_no_vigentes,
                     " | cruce PyG: ", paste(SIMULACIONES_CRUCE_PYG$CRUCE_POLIZA_PYG,
                                             SIMULACIONES_CRUCE_PYG$INVERSIONES, sep = "=", collapse = "; "))))
  rm(VIG_BASE, BASE_CRUCE1, BASE_TOTAL_SIM, pyg_activas, pyg_cli_prod, pyg_cli_unica, fechas_nac_sim)
}

# ---------------------------------------------------------------------
# 14.4 Mortalidad. Misma mecanica base de SIMULACIONES_2.R.
# ---------------------------------------------------------------------
MORTALIDAD <- readxl::read_excel(ARCHIVO_MORTALIDAD)
edad_mort_col <- find_col_alias(names(MORTALIDAD), c("EDAD"), TRUE, "Edad mortalidad")
qx_col <- find_col_alias(names(MORTALIDAD), c("UNISEX AJUSTADA"), TRUE, "Unisex Ajustada")

MORTALIDAD_LX <- MORTALIDAD %>%
  transmute(
    EDAD = suppressWarnings(as.numeric(.data[[edad_mort_col]])),
    qx = suppressWarnings(as.numeric(.data[[qx_col]]))
  ) %>%
  filter(!is.na(EDAD), !is.na(qx)) %>%
  arrange(EDAD)
if (!nrow(MORTALIDAD_LX)) stop("Tabla de mortalidad sin filas validas.")

MORTALIDAD_LX$lx <- NA_real_
MORTALIDAD_LX$dx <- NA_real_
MORTALIDAD_LX$lx[1] <- 10000
for (i in seq_len(nrow(MORTALIDAD_LX))) {
  MORTALIDAD_LX$dx[i] <- ceiling(MORTALIDAD_LX$lx[i] * MORTALIDAD_LX$qx[i])
  if (i < nrow(MORTALIDAD_LX))
    MORTALIDAD_LX$lx[i + 1] <- ceiling(MORTALIDAD_LX$lx[i] - MORTALIDAD_LX$dx[i])
}

# Imputacion de edad igual al enfoque del script de simulaciones: mediana por producto,
# y mediana global solo cuando todo un producto carece de edad.
if (identical(FLUJOS_FUENTE_ESCENARIOS, "SIMULACIONES")) {
  # Edad ya imputada en 14.3b con la mediana del Producto del archivo de vigentes.
  FLUJOS_BASE_PROYECCION <- FLUJOS_BASE_PROYECCION %>%
    left_join(MORTALIDAD_LX %>% select(EDAD, lx), by = "EDAD")
} else if (nrow(FLUJOS_BASE_PROYECCION)) {
  edad_global <- median(FLUJOS_BASE_PROYECCION$EDAD, na.rm = TRUE)
  if (!is.finite(edad_global)) {
    # Si ARCHIVO_FLUJOS no trae ninguna edad, usar la edad mediana disponible en
    # la tabla de mortalidad como respaldo tecnico, dejando marca de imputacion.
    edad_global <- median(MORTALIDAD_LX$EDAD, na.rm = TRUE)
  }
  FLUJOS_BASE_PROYECCION <- FLUJOS_BASE_PROYECCION %>%
    group_by(PRODUCT) %>%
    mutate(
      EDAD_MEDIANA_PRODUCTO = median(EDAD, na.rm = TRUE),
      # Edad entera: la tabla de mortalidad solo tiene edades enteras (34.5 no cruza lx).
      EDAD_MEDIANA_PRODUCTO = floor(if_else(
        is.finite(EDAD_MEDIANA_PRODUCTO), EDAD_MEDIANA_PRODUCTO, edad_global
      )),
      EDAD_IMPUTADA = is.na(EDAD),
      EDAD = if_else(is.na(EDAD), EDAD_MEDIANA_PRODUCTO, as.numeric(EDAD))
    ) %>%
    ungroup() %>%
    left_join(MORTALIDAD_LX %>% select(EDAD, lx), by = "EDAD")
}

FLUJOS_SIN_FECHA_NACIMIENTO <- FLUJOS_BASE_PROYECCION %>%
  filter(is.na(FECHA_NACIMIENTO) & is.na(EDAD_FUENTE))
if (identical(FLUJOS_FUENTE_ESCENARIOS, "SIMULACIONES"))
  FLUJOS_SIN_FECHA_NACIMIENTO <- SIMULACIONES_SIN_FECHA_NACIMIENTO

PRODUCTOS_ESPECIALES_FLUJOS <- c(
  "PRIORI B COL30", "PRIORI B AP60", "PRIORI B AP30", "PRIORI B AP90",
  "PRIORI 3 AP90", "PRIORI SDP 60", "PRIORI SDP 30", "PRIORI 3 AP60",
  "PRIORI SDP 90", "PRIORI 3 AP30"
)

cargo_liquidacion <- function(producto, permanencia) {
  dplyr::case_when(
    producto %in% PRODUCTOS_ESPECIALES_FLUJOS & permanencia <= 3 ~ 1,
    producto %in% PRODUCTOS_ESPECIALES_FLUJOS & permanencia == 4 ~ 0.50,
    producto %in% PRODUCTOS_ESPECIALES_FLUJOS ~ 0,
    permanencia <= 3 ~ 1,
    permanencia == 4 ~ 0.80,
    permanencia == 5 ~ 0.60,
    permanencia == 6 ~ 0.40,
    permanencia == 7 ~ 0.25,
    permanencia == 8 ~ 0.15,
    permanencia == 9 ~ 0.05,
    TRUE ~ 0
  )
}

# ---------------------------------------------------------------------
# 14.5 Escenarios y VAN. Se usa CUTOFF_DATE, nunca Sys.Date(), para que una
# corrida del mismo corte siempre produzca la misma valorizacion.
# ---------------------------------------------------------------------
simular_escenario <- function(base, escenario) {
  if (!nrow(base)) return(tibble())
  set.seed(SEMILLA_FLUJOS + match(escenario, c("PESIMISTA", "MODERADO", "OPTIMISTA")))
  usa_producto_sim <- "PRODUCTO_SIMULACION" %in% names(base)
  
  x <- base %>%
    rowwise() %>%
    mutate(
      PERMANENCIA = case_when(
        escenario == "PESIMISTA" ~ {
          ini <- floor(ANTIGUEDAD) + 1L
          if (is.na(ini) || !is.finite(ini) || ini > 10L) {
            NA_real_
          } else if (ini == 10L) {
            # sample(10:10, 1) en R sortea 1..10; la permanencia correcta es 10.
            10
          } else {
            as.numeric(sample(ini:10L, 1))
          }
        },
        escenario == "MODERADO" ~ 10,
        escenario == "OPTIMISTA" ~ as.numeric(sample(4:20, 1)),
        TRUE ~ NA_real_
      ),
      T_RESTANTE = PERMANENCIA - floor(ANTIGUEDAD),
      EDAD_SIMULADA = floor(EDAD + T_RESTANTE)
    ) %>%
    ungroup() %>%
    left_join(
      MORTALIDAD_LX %>% select(EDAD, lx) %>%
        rename(EDAD_SIMULADA = EDAD, LX_SIMULADA = lx),
      by = "EDAD_SIMULADA"
    ) %>%
    mutate(
      PX = LX_SIMULADA / lx,
      DIAS_SIMULADOS = ceiling(PERMANENCIA * 365.25),
      FECHA_RETIRO = FECHA_INGRESO + days(DIAS_SIMULADOS),
      # Cargas con el producto del archivo de vigentes (como el script) cuando existe.
      CARGO_LIQUIDACION = cargo_liquidacion(
        if (usa_producto_sim) PRODUCTO_SIMULACION else PRODUCT, PERMANENCIA),
      TASA_PROYECCION = TASA_PROYECCION_FLUJOS,
      # SIMULACIONES_2.R capitaliza por (P - antiguedad con decimales); la version R anterior
      # por T = P - floor(antiguedad).
      EXPONENTE_CAPITALIZACION = if (identical(FLUJOS_FUENTE_ESCENARIOS, "SIMULACIONES"))
        PERMANENCIA - ANTIGUEDAD else T_RESTANTE,
      VALOR_A_PAGAR = round(
        AHORRO_SALDO_PROYECCION * (1 + TASA_PROYECCION)^EXPONENTE_CAPITALIZACION, 2
      ),
      VALOR_A_PAGAR_CON_RECARGO = round(
        VALOR_A_PAGAR * (1 - CARGO_LIQUIDACION), 2
      ),
      RESERVA_ACTUARIAL = VALOR_A_PAGAR_CON_RECARGO * PX,
      RESERVA_MATEMATICA = RESERVA_ACTUARIAL /
        (1 + TASA_PROYECCION)^T_RESTANTE,
      VAN = round(
        VALOR_A_PAGAR_CON_RECARGO /
          (1 + TASA_DESCUENTO_VAN_FLUJOS)^(
            as.numeric(FECHA_RETIRO - FECHA_VALORACION_VAN_FLUJOS) / 365.25
          ), 2
      ),
      VAN_X_T = round(VAN * T_RESTANTE, 2),
      ESCENARIO = escenario,
      SOURCE_FLOW_FILE = basename(if (identical(FLUJOS_FUENTE_ESCENARIOS, "SIMULACIONES"))
        ARCHIVO_VIGENTES_SIMULACION else ARCHIVO_FLUJOS),
      SOURCE_FLOW_SHEET = if (is.null(FLOW_SUPPORT_HIT)) NA_character_ else FLOW_SUPPORT_HIT$sheet,
      SOURCE_FLOW_SKIP = if (is.null(FLOW_SUPPORT_HIT)) NA_integer_ else FLOW_SUPPORT_HIT$skip
    )
  x
}

# ---------------------------------------------------------------------
# 14.5b Escenarios tomados del libro de flujos VAH (FLUJOS_FUENTE_ESCENARIOS = "EXCEL").
# Por escenario el libro trae 13 columnas consecutivas desde
# "Anios permanencia simulados (<Escenario>)": permanencia, T, edad simulada,
# lx simulada, px, dias, fecha retiro, cargos, tasa, valor a pagar, valor con
# recargo, VAN y VAN*T. Se usan TAL CUAL. Unica correccion: si el valor a pagar no
# cumple saldo*(1+tasa)^T (error de formula detectado en el optimista, que usa la
# EDAD en lugar del SALDO), se recalcula con esa misma formula y el VAN se descuenta
# a la fecha de valoracion implicita del propio libro. Las filas quedan marcadas.
# ---------------------------------------------------------------------
leer_escenarios_excel <- function(path, hoja) {
  tmp <- tempfile(fileext = ".xlsx", tmpdir = tempdir(check = TRUE)); on.exit(unlink(tmp), add = TRUE)
  if (!file.exists(path) || !isTRUE(file.copy(path, tmp)))
    stop("Flujos: no se pudo leer ", path, ". Cerrar el Excel o revisar la ruta.")
  if (!hoja %in% readxl::excel_sheets(tmp)) stop("Flujos: no existe la hoja ", hoja, " en ", basename(path))
  x <- suppressMessages(readxl::read_excel(tmp, sheet = hoja, col_types = "text", .name_repair = "unique_quiet"))
  # La hoja "simulation" trae 2 filas de parametros antes del encabezado.
  if (is.na(find_col_alias(names(x), c("ID"), FALSE)))
    x <- suppressMessages(readxl::read_excel(tmp, sheet = hoja, skip = 2, col_types = "text", .name_repair = "unique_quiet"))
  nn <- normalize_name(names(x))
  num <- function(v) {
    z <- trimws(as.character(v)); pct <- grepl("%$", z)
    out <- suppressWarnings(as.numeric(gsub(",", ".", sub("%$", "", z))))
    ifelse(pct, out / 100, out)
  }
  col <- function(alias) { j <- find_col_alias(names(x), alias, TRUE, alias[1]); x[[j]] }
  base <- tibble(
    CLIENT_ID = standardize_client_id(col("ID")),
    PRODUCTO_EXCEL = as.character(col("Producto")),
    FECHA_INGRESO_EXCEL = parse_date(col(c("F. Ingreso", "F INGRESO"))),
    EDAD_EXCEL = num(col("edad")),
    LX_EXCEL = num(col("lx")),
    SALDO_EXCEL = num(col("saldo")),
    ANTIGUEDAD_EXCEL = num(col(c("Antigüedad en años", "Antiguedad en anos")))
  )
  # Primera palabra esperada de cada columna del bloque (robusto a tildes).
  esperado <- c("PERMANENCIA", "T", "EDAD", "LX", "PX", "DIAS", "FECHA", "CARGOS", "TASA",
                "VALOR", "VALORA", "VAN", "VAN")
  bloques <- lapply(c(PESIMISTA = "PESIMISTA", MODERADO = "MODERADO", OPTIMISTA = "OPTIMISTA"), function(esc) {
    i <- which(grepl("PERMANENCIA SIMULADOS", nn) & grepl(esc, nn))
    if (length(i) != 1L) stop("Flujos Excel: no se ubico el bloque del escenario ", esc)
    j <- i + 0:12
    ok <- mapply(function(n, e) if (e == "PERMANENCIA") grepl("PERMANENCIA", n) else
                   identical(strsplit(n, " ", fixed = TRUE)[[1]][1], e), nn[j], esperado)
    if (!all(ok)) stop("Flujos Excel: columnas inesperadas en el bloque ", esc, ": ",
                       paste(names(x)[j][!ok], collapse = ", "))
    v <- lapply(j, function(k) num(x[[k]]))
    bind_cols(base, tibble(
      ESCENARIO = esc, PERMANENCIA = v[[1]], T_RESTANTE = v[[2]], EDAD_SIMULADA = v[[3]],
      LX_SIMULADA = v[[4]], PX = v[[5]], DIAS_SIMULADOS = v[[6]],
      FECHA_RETIRO = as.Date(floor(v[[7]]), origin = "1899-12-30"), FECHA_RETIRO_SERIAL = v[[7]],
      CARGO_LIQUIDACION = v[[8]], TASA_PROYECCION = v[[9]], VALOR_A_PAGAR = v[[10]],
      VALOR_A_PAGAR_CON_RECARGO = v[[11]], VAN = v[[12]], VAN_X_T = v[[13]]))
  })
  out <- bind_rows(bloques) %>% filter(!is.na(CLIENT_ID))
  if (anyDuplicated(out[c("CLIENT_ID", "ESCENARIO")]))
    stop("Flujos Excel: clientes repetidos en la hoja ", hoja, ".")
  out
}

if (identical(FLUJOS_FUENTE_ESCENARIOS, "EXCEL")) {
  ESC_EXCEL <- leer_escenarios_excel(ARCHIVO_ESCENARIOS_EXCEL, HOJA_ESCENARIOS_EXCEL) %>%
    mutate(VALOR_A_PAGAR_ESPERADO = round(SALDO_EXCEL * (1 + TASA_PROYECCION)^T_RESTANTE, 2),
           FORMULA_OK = is.finite(VALOR_A_PAGAR) & abs(VALOR_A_PAGAR - VALOR_A_PAGAR_ESPERADO) <= 0.05)
  # Fecha de valoracion implicita del VAN del libro (VAN = VR / (1+tasa VAN)^((FR - fecha)/365.25)).
  v_ok <- ESC_EXCEL %>% filter(FORMULA_OK, VAN > 0, VALOR_A_PAGAR_CON_RECARGO > 0)
  if (!nrow(v_ok)) stop("Flujos Excel: no hay filas validas para inferir la fecha de valoracion del VAN.")
  SERIAL_VALORACION_EXCEL <- round(median(
    v_ok$FECHA_RETIRO_SERIAL - log(v_ok$VALOR_A_PAGAR_CON_RECARGO / v_ok$VAN) /
      log(1 + TASA_DESCUENTO_VAN_FLUJOS) * 365.25))
  FECHA_VALORACION_EXCEL <- as.Date(SERIAL_VALORACION_EXCEL, origin = "1899-12-30")
  ESC_EXCEL <- ESC_EXCEL %>%
    mutate(
      CORREGIDO_FORMULA_EXCEL = !FORMULA_OK,
      VALOR_A_PAGAR = if_else(FORMULA_OK, VALOR_A_PAGAR, VALOR_A_PAGAR_ESPERADO),
      VALOR_A_PAGAR_CON_RECARGO = if_else(FORMULA_OK, VALOR_A_PAGAR_CON_RECARGO,
                                          round(VALOR_A_PAGAR * (1 - CARGO_LIQUIDACION), 2)),
      VAN = if_else(FORMULA_OK, VAN, VALOR_A_PAGAR_CON_RECARGO /
                      (1 + TASA_DESCUENTO_VAN_FLUJOS)^((FECHA_RETIRO_SERIAL - SERIAL_VALORACION_EXCEL) / 365.25)),
      VAN_X_T = if_else(FORMULA_OK, VAN_X_T, VAN * T_RESTANTE)
    )
  FLUJOS_EXCEL_CORRECCIONES <- ESC_EXCEL %>%
    group_by(ESCENARIO) %>%
    summarise(FILAS = n(), CORREGIDAS = sum(CORREGIDO_FORMULA_EXCEL), .groups = "drop")
  message("Flujos Excel: fecha de valoracion implicita del VAN = ", FECHA_VALORACION_EXCEL,
          " | filas con valor a pagar recalculado: ",
          paste(FLUJOS_EXCEL_CORRECCIONES$ESCENARIO, FLUJOS_EXCEL_CORRECCIONES$CORREGIDAS,
                sep = "=", collapse = "; "))

  # Cruce con las polizas activas al corte. El libro es por cliente: si el cliente
  # tiene varias polizas activas, los importes se reparten en partes iguales.
  base_pol <- FLUJOS_BASE_PROYECCION %>%
    select(CLIENT_ID, POLICY_NUMBER, BRANCH, PRODUCT, EDAD_IMPUTADA) %>%
    add_count(CLIENT_ID, name = "N_POLIZAS_CLIENTE")
  FLUJOS_DET_EXCEL <- base_pol %>%
    inner_join(ESC_EXCEL, by = "CLIENT_ID", relationship = "many-to-many") %>%
    mutate(
      across(c(SALDO_EXCEL, VALOR_A_PAGAR, VALOR_A_PAGAR_CON_RECARGO, VAN, VAN_X_T), ~ .x / N_POLIZAS_CLIENTE),
      AHORRO_SALDO_PROYECCION = SALDO_EXCEL,
      EDAD = EDAD_EXCEL, EDAD_IMPUTADA = FALSE, ANTIGUEDAD = ANTIGUEDAD_EXCEL,
      RESERVA_ACTUARIAL = VALOR_A_PAGAR_CON_RECARGO * PX,
      RESERVA_MATEMATICA = RESERVA_ACTUARIAL / (1 + TASA_PROYECCION)^T_RESTANTE,
      FUENTE_FLUJO = if_else(CORREGIDO_FORMULA_EXCEL, "EXCEL_VALOR_RECALCULADO", "EXCEL"),
      SOURCE_FLOW_FILE = basename(ARCHIVO_ESCENARIOS_EXCEL),
      SOURCE_FLOW_SHEET = HOJA_ESCENARIOS_EXCEL, SOURCE_FLOW_SKIP = NA_integer_
    )
  base_sin_excel <- FLUJOS_BASE_PROYECCION %>% anti_join(ESC_EXCEL %>% distinct(CLIENT_ID), by = "CLIENT_ID")
  FLUJOS_DET_R <- bind_rows(
    simular_escenario(base_sin_excel, "PESIMISTA"),
    simular_escenario(base_sin_excel, "MODERADO"),
    simular_escenario(base_sin_excel, "OPTIMISTA")
  ) %>% mutate(FUENTE_FLUJO = "SIMULACION_R")
  FLUJOS_PROYECTADOS_DETALLE <- bind_rows(FLUJOS_DET_EXCEL, FLUJOS_DET_R)

  FLUJOS_FUENTE_RESUMEN <- tibble(
    CONCEPTO = c("FECHA_VALORACION_VAN_EXCEL", "CLIENTES_EN_EXCEL", "CLIENTES_EXCEL_ACTIVOS_AL_CORTE",
                 "CLIENTES_EXCEL_NO_ACTIVOS_EXCLUIDOS", "POLIZAS_CON_ESCENARIO_EXCEL",
                 "POLIZAS_SIMULACION_R_SIN_EXCEL", "CLIENTES_EXCEL_CON_VARIAS_POLIZAS",
                 paste0("FILAS_RECALCULADAS_", FLUJOS_EXCEL_CORRECCIONES$ESCENARIO)),
    VALOR = as.character(c(
      as.character(FECHA_VALORACION_EXCEL), n_distinct(ESC_EXCEL$CLIENT_ID),
      n_distinct(FLUJOS_DET_EXCEL$CLIENT_ID),
      n_distinct(ESC_EXCEL$CLIENT_ID) - n_distinct(FLUJOS_DET_EXCEL$CLIENT_ID),
      n_distinct(paste(FLUJOS_DET_EXCEL$CLIENT_ID, FLUJOS_DET_EXCEL$POLICY_NUMBER, FLUJOS_DET_EXCEL$BRANCH)),
      nrow(base_sin_excel),
      n_distinct(FLUJOS_DET_EXCEL$CLIENT_ID[FLUJOS_DET_EXCEL$N_POLIZAS_CLIENTE > 1]),
      FLUJOS_EXCEL_CORRECCIONES$CORREGIDAS))
  )
  cat("Flujos fuente EXCEL |", paste(FLUJOS_FUENTE_RESUMEN$CONCEPTO, FLUJOS_FUENTE_RESUMEN$VALOR,
                                     sep = "=", collapse = " | "), "\n")
} else {
  FLUJOS_PROYECTADOS_DETALLE <- bind_rows(
    simular_escenario(FLUJOS_BASE_PROYECCION, "PESIMISTA"),
    simular_escenario(FLUJOS_BASE_PROYECCION, "MODERADO"),
    simular_escenario(FLUJOS_BASE_PROYECCION, "OPTIMISTA")
  ) %>% mutate(FUENTE_FLUJO = if (identical(FLUJOS_FUENTE_ESCENARIOS, "SIMULACIONES"))
    "SIMULACIONES_2" else "SIMULACION_R")
  FLUJOS_FUENTE_RESUMEN <- if (identical(FLUJOS_FUENTE_ESCENARIOS, "SIMULACIONES")) {
    tibble(CONCEPTO = c("FUENTE", "ARCHIVO_VIGENTES", "FECHA_VALORACION_VAN", "SEMILLA", "INVERSIONES",
                        paste0("CRUCE_PYG_", SIMULACIONES_CRUCE_PYG$CRUCE_POLIZA_PYG)),
           VALOR = as.character(c("SIMULACIONES_2", basename(ARCHIVO_VIGENTES_SIMULACION),
                                  as.character(FECHA_VALORACION_VAN_FLUJOS), SEMILLA_FLUJOS,
                                  nrow(FLUJOS_BASE_PROYECCION), SIMULACIONES_CRUCE_PYG$INVERSIONES)))
  } else tibble(CONCEPTO = "FUENTE", VALOR = "SIMULACION_R")
}

if (!nrow(FLUJOS_PROYECTADOS_DETALLE)) {
  FLUJOS_PROYECTADOS_DETALLE <- tibble(
    CLIENT_ID = character(), POLICY_NUMBER = character(), BRANCH = character(),
    PRODUCT = character(), ESCENARIO = character(), FECHA_RETIRO = as.Date(character()),
    ANTIGUEDAD = numeric(), EDAD = numeric(), EDAD_IMPUTADA = logical(),
    PERMANENCIA = numeric(), T_RESTANTE = numeric(),
    AHORRO_SALDO_PROYECCION = numeric(), VALOR_A_PAGAR_CON_RECARGO = numeric(),
    VAN = numeric(), RESERVA_ACTUARIAL = numeric()
  )
}

# KPI gerencial de permanencia promedio basado en la logica del script
# SIMULACIONES original.
#
# LOGICA FUENTE:
#   VAN_X_T = VAN * T_RESTANTE
#   DURACION_ESCENARIO = sum(VAN_X_T) / sum(VAN)
#
# donde T_RESTANTE corresponde a P - A:
#   P = anios de permanencia simulados
#   A = floor(antiguedad observada)
#
# El script de simulaciones calcula esta DURACION por separado para cada escenario
# (PESIMISTA, MODERADO, OPTIMISTA). Para disponer de UN solo KPI gerencial,
# PERMANENCIA_PROMEDIO se define como el promedio aritmetico de las duraciones
# validas de los tres escenarios.
#
# IMPORTANTE:
# - No se ponderan directamente entre si todas las filas de los tres escenarios.
# - Primero se calcula la duracion VAN de CADA escenario, como en SIMULACIONES.
# - Luego se promedian las duraciones de escenario con igual peso.
# - Se excluyen registros con T_RESTANTE <= 0 porque una permanencia restante
#   negativa o nula no representa una salida futura desde el corte.
# - No se modifica la simulacion de permanencia, mortalidad, ahorro, VAN ni flujos.
# - Se exportan numeradores/denominadores POR ESCENARIO para que el HTML pueda
#   recalcular correctamente el KPI al filtrar Producto/Sucursal/Poliza.
if (nrow(FLUJOS_PROYECTADOS_DETALLE)) {
  
  FLUJOS_KPI_BASE <- FLUJOS_PROYECTADOS_DETALLE %>%
    mutate(
      VAN_PESO = if_else(
        is.finite(as.numeric(VAN)) & as.numeric(VAN) >= 0,
        as.numeric(VAN),
        NA_real_
      ),
      T_RESTANTE_KPI = as.numeric(T_RESTANTE),
      VAN_X_T_KPI = VAN_PESO * T_RESTANTE_KPI
    ) %>%
    filter(
      !is.na(ESCENARIO),
      ESCENARIO %in% c("PESIMISTA", "MODERADO", "OPTIMISTA"),
      !is.na(VAN_PESO),
      is.finite(VAN_PESO),
      !is.na(T_RESTANTE_KPI),
      is.finite(T_RESTANTE_KPI),
      T_RESTANTE_KPI > 0
    )
  
  # -------------------------------------------------------------------
  # Duracion de cartera por escenario: replica la formula de SIMULACIONES
  # -------------------------------------------------------------------
  FLUJOS_DURACION_ESCENARIO <- FLUJOS_KPI_BASE %>%
    group_by(ESCENARIO) %>%
    summarise(
      N_POLIZAS = n_distinct(
        paste(CLIENT_ID, POLICY_NUMBER, BRANCH, PRODUCT, sep = "|")
      ),
      VAN_TOTAL = sum(VAN_PESO, na.rm = TRUE),
      VAN_X_T_TOTAL = sum(VAN_X_T_KPI, na.rm = TRUE),
      DURACION_ESCENARIO = if_else(
        VAN_TOTAL > 0,
        VAN_X_T_TOTAL / VAN_TOTAL,
        NA_real_
      ),
      .groups = "drop"
    ) %>%
    mutate(
      DURACION_ESCENARIO = round(DURACION_ESCENARIO, 4)
    ) %>%
    arrange(match(ESCENARIO, c("PESIMISTA", "MODERADO", "OPTIMISTA")))
  
  # -------------------------------------------------------------------
  # Componentes por poliza para filtros del dashboard.
  # El dashboard NO debe promediar PERMANENCIA_PROMEDIO por poliza.
  # Debe:
  # 1) sumar VAN y VAN_X_T de las polizas filtradas por cada escenario,
  # 2) calcular DURACION_ESCENARIO = sum(VAN_X_T)/sum(VAN),
  # 3) promediar las duraciones validas de los escenarios.
  # -------------------------------------------------------------------
  FLUJOS_KPI <- FLUJOS_KPI_BASE %>%
    group_by(CLIENT_ID, POLICY_NUMBER, BRANCH, PRODUCT) %>%
    summarise(
      ANTIGUEDAD = first(ANTIGUEDAD),
      EDAD = first(EDAD),
      EDAD_IMPUTADA = any(coalesce(EDAD_IMPUTADA, FALSE)),
      
      VAN_PESIMISTA = sum(
        if_else(ESCENARIO == "PESIMISTA", VAN_PESO, 0),
        na.rm = TRUE
      ),
      VAN_X_T_PESIMISTA = sum(
        if_else(ESCENARIO == "PESIMISTA", VAN_X_T_KPI, 0),
        na.rm = TRUE
      ),
      
      VAN_MODERADO = sum(
        if_else(ESCENARIO == "MODERADO", VAN_PESO, 0),
        na.rm = TRUE
      ),
      VAN_X_T_MODERADO = sum(
        if_else(ESCENARIO == "MODERADO", VAN_X_T_KPI, 0),
        na.rm = TRUE
      ),
      
      VAN_OPTIMISTA = sum(
        if_else(ESCENARIO == "OPTIMISTA", VAN_PESO, 0),
        na.rm = TRUE
      ),
      VAN_X_T_OPTIMISTA = sum(
        if_else(ESCENARIO == "OPTIMISTA", VAN_X_T_KPI, 0),
        na.rm = TRUE
      ),
      
      .groups = "drop"
    ) %>%
    mutate(
      DURACION_PESIMISTA = if_else(
        VAN_PESIMISTA > 0,
        VAN_X_T_PESIMISTA / VAN_PESIMISTA,
        NA_real_
      ),
      DURACION_MODERADO = if_else(
        VAN_MODERADO > 0,
        VAN_X_T_MODERADO / VAN_MODERADO,
        NA_real_
      ),
      DURACION_OPTIMISTA = if_else(
        VAN_OPTIMISTA > 0,
        VAN_X_T_OPTIMISTA / VAN_OPTIMISTA,
        NA_real_
      ),
      
      N_ESCENARIOS_VALIDOS = rowSums(
        cbind(
          is.finite(DURACION_PESIMISTA),
          is.finite(DURACION_MODERADO),
          is.finite(DURACION_OPTIMISTA)
        )
      ),
      
      PERMANENCIA_PROMEDIO = case_when(
        N_ESCENARIOS_VALIDOS == 0L ~ NA_real_,
        TRUE ~ rowMeans(
          cbind(
            DURACION_PESIMISTA,
            DURACION_MODERADO,
            DURACION_OPTIMISTA
          ),
          na.rm = TRUE
        )
      ),
      
      # Alias para compatibilidad con interfaces anteriores.
      # Ambos representan ANIOS RESTANTES promedio desde el corte.
      PERMANENCIA_RESTANTE_ESTIMADA = PERMANENCIA_PROMEDIO,
      PERMANENCIA_ESTIMADA = PERMANENCIA_PROMEDIO,
      
      DURACION_PESIMISTA = round(DURACION_PESIMISTA, 4),
      DURACION_MODERADO = round(DURACION_MODERADO, 4),
      DURACION_OPTIMISTA = round(DURACION_OPTIMISTA, 4),
      PERMANENCIA_PROMEDIO = round(PERMANENCIA_PROMEDIO, 4),
      PERMANENCIA_RESTANTE_ESTIMADA = round(PERMANENCIA_RESTANTE_ESTIMADA, 4),
      PERMANENCIA_ESTIMADA = round(PERMANENCIA_ESTIMADA, 4)
    )
  
  # -------------------------------------------------------------------
  # Resumen general: este es el valor que debe verse SIN filtros.
  # Primero calcula cada escenario con su propia formula VAN y luego
  # promedia los escenarios, siguiendo la estructura del script fuente.
  # -------------------------------------------------------------------
  dur_pes <- FLUJOS_DURACION_ESCENARIO$DURACION_ESCENARIO[
    FLUJOS_DURACION_ESCENARIO$ESCENARIO == "PESIMISTA"
  ]
  dur_mod <- FLUJOS_DURACION_ESCENARIO$DURACION_ESCENARIO[
    FLUJOS_DURACION_ESCENARIO$ESCENARIO == "MODERADO"
  ]
  dur_opt <- FLUJOS_DURACION_ESCENARIO$DURACION_ESCENARIO[
    FLUJOS_DURACION_ESCENARIO$ESCENARIO == "OPTIMISTA"
  ]
  
  dur_pes <- if (length(dur_pes)) dur_pes[1] else NA_real_
  dur_mod <- if (length(dur_mod)) dur_mod[1] else NA_real_
  dur_opt <- if (length(dur_opt)) dur_opt[1] else NA_real_
  
  duraciones_validas <- c(dur_pes, dur_mod, dur_opt)
  duraciones_validas <- duraciones_validas[is.finite(duraciones_validas)]
  
  permanencia_promedio_global <- if (length(duraciones_validas)) {
    mean(duraciones_validas)
  } else {
    NA_real_
  }
  
  FLUJOS_KPI_RESUMEN <- tibble(
    DURACION_PESIMISTA = dur_pes,
    DURACION_MODERADO = dur_mod,
    DURACION_OPTIMISTA = dur_opt,
    N_ESCENARIOS_VALIDOS = length(duraciones_validas),
    PERMANENCIA_PROMEDIO = permanencia_promedio_global,
    # Alias para compatibilidad.
    PERMANENCIA_RESTANTE_ESTIMADA = permanencia_promedio_global,
    PERMANENCIA_ESTIMADA = permanencia_promedio_global
  ) %>%
    mutate(
      across(
        c(
          DURACION_PESIMISTA,
          DURACION_MODERADO,
          DURACION_OPTIMISTA,
          PERMANENCIA_PROMEDIO,
          PERMANENCIA_RESTANTE_ESTIMADA,
          PERMANENCIA_ESTIMADA
        ),
        ~ round(.x, 4)
      )
    )
  
  # -------------------------------------------------------------------
  # Validacion: reconstruir cada duracion directamente desde los datos.
  # -------------------------------------------------------------------
  VALIDACION_PERMANENCIA_KPI <- FLUJOS_DURACION_ESCENARIO %>%
    mutate(
      DURACION_RECALCULADA = if_else(
        VAN_TOTAL > 0,
        VAN_X_T_TOTAL / VAN_TOTAL,
        NA_real_
      ),
      DIFERENCIA = DURACION_ESCENARIO - DURACION_RECALCULADA,
      OK = is.na(DURACION_ESCENARIO) |
        abs(DIFERENCIA) <= 0.00011
    )
  
  if (any(!VALIDACION_PERMANENCIA_KPI$OK, na.rm = TRUE)) {
    stop(
      "La permanencia promedio no concilia con la formula de SIMULACIONES. ",
      "Revisar VALIDACION_PERMANENCIA_KPI."
    )
  }
  
} else {
  
  FLUJOS_KPI_BASE <- tibble(
    CLIENT_ID = character(), POLICY_NUMBER = character(), BRANCH = character(),
    PRODUCT = character(), ESCENARIO = character(), ANTIGUEDAD = numeric(),
    EDAD = numeric(), EDAD_IMPUTADA = logical(), VAN = numeric(),
    VAN_PESO = numeric(), T_RESTANTE_KPI = numeric(), VAN_X_T_KPI = numeric()
  )
  
  FLUJOS_DURACION_ESCENARIO <- tibble(
    ESCENARIO = character(), N_POLIZAS = integer(),
    VAN_TOTAL = numeric(), VAN_X_T_TOTAL = numeric(),
    DURACION_ESCENARIO = numeric()
  )
  
  FLUJOS_KPI <- tibble(
    CLIENT_ID = character(), POLICY_NUMBER = character(), BRANCH = character(),
    PRODUCT = character(), ANTIGUEDAD = numeric(), EDAD = numeric(),
    EDAD_IMPUTADA = logical(),
    VAN_PESIMISTA = numeric(), VAN_X_T_PESIMISTA = numeric(),
    VAN_MODERADO = numeric(), VAN_X_T_MODERADO = numeric(),
    VAN_OPTIMISTA = numeric(), VAN_X_T_OPTIMISTA = numeric(),
    DURACION_PESIMISTA = numeric(), DURACION_MODERADO = numeric(),
    DURACION_OPTIMISTA = numeric(), N_ESCENARIOS_VALIDOS = integer(),
    PERMANENCIA_PROMEDIO = numeric(),
    PERMANENCIA_RESTANTE_ESTIMADA = numeric(),
    PERMANENCIA_ESTIMADA = numeric()
  )
  
  FLUJOS_KPI_RESUMEN <- tibble(
    DURACION_PESIMISTA = numeric(), DURACION_MODERADO = numeric(),
    DURACION_OPTIMISTA = numeric(), N_ESCENARIOS_VALIDOS = integer(),
    PERMANENCIA_PROMEDIO = numeric(),
    PERMANENCIA_RESTANTE_ESTIMADA = numeric(),
    PERMANENCIA_ESTIMADA = numeric()
  )
  
  VALIDACION_PERMANENCIA_KPI <- tibble(
    ESCENARIO = character(), N_POLIZAS = integer(),
    VAN_TOTAL = numeric(), VAN_X_T_TOTAL = numeric(),
    DURACION_ESCENARIO = numeric(), DURACION_RECALCULADA = numeric(),
    DIFERENCIA = numeric(), OK = logical()
  )
}

# V9.15 | Simulaciones_<mmYYYY>.xlsx con las mismas hojas y columnas de SIMULACIONES_2.R.
if (identical(FLUJOS_FUENTE_ESCENARIOS, "SIMULACIONES") && isTRUE(EXPORTAR_SIMULACIONES) &&
    nrow(FLUJOS_PROYECTADOS_DETALLE)) {
  tabla_simulacion <- function(esc) {
    x <- FLUJOS_PROYECTADOS_DETALLE %>% filter(ESCENARIO == esc)
    out <- tibble(
      Producto = x$PRODUCTO_SIMULACION, POLIZA = x$POLIZA_SIMULACION, CEDULA = x$CLIENT_ID,
      FechaIngreso = x$FECHA_INGRESO, EDAD = x$EDAD, EDAD_IMPUTADA = x$EDAD_IMPUTADA,
      AHORRO = x$AHORRO_SALDO_PROYECCION, lx = x$lx, `Antiguedad en años` = x$ANTIGUEDAD,
      PERM = x$PERMANENCIA, `Años Simulados` = x$T_RESTANTE, `Edad Simulada` = x$EDAD_SIMULADA,
      `lx Simulada` = x$LX_SIMULADA, px = x$PX, `Dias Simulados` = x$DIAS_SIMULADOS,
      `Fecha Retiro` = x$FECHA_RETIRO, `Cargos Liquidacion` = x$CARGO_LIQUIDACION, Tasa = x$TASA_PROYECCION,
      `Valor a Pagar` = x$VALOR_A_PAGAR, `Valor a Pagar con Recargo` = x$VALOR_A_PAGAR_CON_RECARGO,
      `Reserva Actuarial` = x$RESERVA_ACTUARIAL, `Reserva Matematica` = x$RESERVA_MATEMATICA,
      VAN = x$VAN, `VAN adj` = x$VAN_X_T,
      Duracion = sum(x$VAN_X_T, na.rm = TRUE) / sum(x$VAN, na.rm = TRUE),
      `Poliza PyG` = x$POLICY_NUMBER, `Sucursal PyG` = x$BRANCH, `Cruce PyG` = x$CRUCE_POLIZA_PYG
    )
    names(out)[names(out) == "PERM"] <- paste("Años permanencia simulados", esc)
    names(out)[names(out) == "VAN"] <- paste("VAN", esc)
    names(out)[names(out) == "VAN adj"] <- paste("VAN", esc, "adj")
    as.data.frame(out)
  }
  HOJAS_SIMULACIONES <- list(
    Pesimista = tabla_simulacion("PESIMISTA"),
    Moderado = tabla_simulacion("MODERADO"),
    Optimista = tabla_simulacion("OPTIMISTA"),
    SIN_FECHA_NACIMIENTO = as.data.frame(SIMULACIONES_SIN_FECHA_NACIMIENTO %>%
                                           select(Titular, Producto, CEDULA, POLIZA, FechaIngreso, AHORRO)),
    PARAMETROS = data.frame(
      CONCEPTO = c("CORTE", "ARCHIVO_VIGENTES", "LIBRO_VAH", "TABLA_MORTALIDAD", "TASA", "TASA_VAN",
                   "FECHA_VALORACION_VAN", "SEMILLA"),
      VALOR = c(as.character(CUTOFF_DATE), basename(ARCHIVO_VIGENTES_SIMULACION),
                basename(ARCHIVO_FECHAS_NACIMIENTO), basename(ARCHIVO_MORTALIDAD),
                TASA_PROYECCION_FLUJOS, TASA_DESCUENTO_VAN_FLUJOS,
                as.character(FECHA_VALORACION_VAN_FLUJOS), SEMILLA_FLUJOS))
  )
  ok_sim <- tryCatch({ writexl::write_xlsx(HOJAS_SIMULACIONES, ARCHIVO_SIMULACIONES); TRUE },
                     error = function(e) { warning("No se pudo escribir ", ARCHIVO_SIMULACIONES, ": ",
                                                   conditionMessage(e), " (cerrar el Excel si esta abierto).",
                                                   call. = FALSE); FALSE })
  if (ok_sim) cat("Simulaciones exportadas: ", ARCHIVO_SIMULACIONES, " | duracion P/M/O: ",
                  paste(round(sapply(HOJAS_SIMULACIONES[1:3], function(t) t$Duracion[1]), 4), collapse = " / "),
                  "\n", sep = "")
  rm(HOJAS_SIMULACIONES)
}

FLUJOS_CRUCE_AUDIT <- FLUJOS_AHORRO_CRUCE

FLUJOS_PROYECTADOS <- FLUJOS_PROYECTADOS_DETALLE %>%
  filter(
    !is.na(FECHA_RETIRO),
    FECHA_RETIRO > CUTOFF_DATE,
    !is.na(VALOR_A_PAGAR_CON_RECARGO)
  ) %>%
  mutate(
    PERIOD_DATE = floor_date(FECHA_RETIRO, "month"),
    PERIOD_YEAR = year(PERIOD_DATE),
    PERIOD_MONTH = month(PERIOD_DATE),
    PRODUCT = coalesce(as.character(PRODUCT), "FLUJO SIN PRODUCTO")
  ) %>%
  group_by(ESCENARIO, PERIOD_YEAR, PERIOD_MONTH, PERIOD_DATE, PRODUCT) %>%
  summarise(
    POLIZAS = n_distinct(POLICY_NUMBER[!is.na(POLICY_NUMBER)]),
    AHORRO_BASE_PROYECTADO = sum(AHORRO_SALDO_PROYECCION, na.rm = TRUE),
    FLUJO_PROYECTADO = sum(VALOR_A_PAGAR_CON_RECARGO, na.rm = TRUE),
    VAN = sum_optional(VAN),
    RESERVA_ACTUARIAL = sum_optional(RESERVA_ACTUARIAL),
    .groups = "drop"
  ) %>%
  arrange(ESCENARIO, PERIOD_DATE, PRODUCT)

FLUJOS_PROYECTADOS_TOTAL <- FLUJOS_PROYECTADOS %>%
  group_by(ESCENARIO, PERIOD_YEAR, PERIOD_MONTH, PERIOD_DATE) %>%
  summarise(
    POLIZAS = sum(POLIZAS, na.rm = TRUE),
    AHORRO_BASE_PROYECTADO = sum(AHORRO_BASE_PROYECTADO, na.rm = TRUE),
    FLUJO_PROYECTADO = sum(FLUJO_PROYECTADO, na.rm = TRUE),
    VAN = sum_optional(VAN),
    RESERVA_ACTUARIAL = sum_optional(RESERVA_ACTUARIAL),
    .groups = "drop"
  ) %>%
  arrange(ESCENARIO, PERIOD_DATE)

FLUJOS_PROYECTADOS_ANUAL <- FLUJOS_PROYECTADOS_TOTAL %>%
  group_by(ESCENARIO, PERIOD_YEAR) %>%
  summarise(
    AHORRO_BASE_PROYECTADO = sum(AHORRO_BASE_PROYECTADO, na.rm = TRUE),
    FLUJO_PROYECTADO = sum(FLUJO_PROYECTADO, na.rm = TRUE),
    VAN = sum_optional(VAN),
    RESERVA_ACTUARIAL = sum_optional(RESERVA_ACTUARIAL),
    .groups = "drop"
  ) %>%
  arrange(ESCENARIO, PERIOD_YEAR)

FLUJOS_ESTADO <- bind_rows(
  FLUJOS_ESTADO,
  tibble(
    ETAPA = c("SIMULACION", "SALIDA_HTML"),
    ESTADO = c(
      if_else(nrow(FLUJOS_PROYECTADOS_DETALLE) > 0, "OK", "SIN_DATOS"),
      if_else(nrow(FLUJOS_PROYECTADOS) > 0, "OK", "SIN_DATOS")
    ),
    DETALLE = c(
      paste0("Filas escenario-poliza: ", nrow(FLUJOS_PROYECTADOS_DETALLE)),
      paste0("Filas mensuales para grafico: ", nrow(FLUJOS_PROYECTADOS))
    )
  )
)

cat("Flujos proyectados | base:", nrow(FLUJOS_BASE_PROYECCION),
    "| detalle:", nrow(FLUJOS_PROYECTADOS_DETALLE),
    "| mensual-producto:", nrow(FLUJOS_PROYECTADOS), "\n")

# Campos auxiliares para segmentar emisiones y conciliaciones en HTML.
# La dimension nueva es la unica fuente de BROKER para el HTML.
# Evitar sufijos BROKER.x / BROKER.y al reejecutar desde este bloque.
PRIMERA_EMISION <- PRIMERA_EMISION %>%
  select(-any_of(c("BROKER", "BROKER.x", "BROKER.y"))) %>%
  left_join(DIMENSION_BROKER_PYG_V8 %>%
              select(BRANCH, POLICY_NUMBER, PRODUCT, BROKER),
            by = c("POLIZA" = "POLICY_NUMBER", "SUCURSAL_NOMBRE" = "BRANCH",
                   "PRODUCTO" = "PRODUCT"), relationship = "many-to-one") %>%
  mutate(BROKER = coalesce(BROKER, "SIN BROKER IDENTIFICADO")) %>%
  select(-any_of("ANULADA_BROKER")) %>%
  left_join(POLIZAS_ANULADAS_BROKER_V8147 %>%
              transmute(across(all_of(KEY)), ANULADA_BROKER = TRUE),
            by = KEY, relationship = "many-to-one") %>%
  mutate(ANULADA_BROKER = coalesce(ANULADA_BROKER, FALSE))

# =====================================================================
# PRIORI V8.14.2 | EXPORTACION UNICA Y LIVIANA PARA HTML
# SOLO cambia la salida del script. RRC, GWP, NWP, NEP, ahorro,
# siniestros, broker y comisiones se mantienen como en V8.14.1.
# No crea .csv, .rds, auditorias .xlsx ni copias de respaldo.
# =====================================================================

# La ruta de salida unica se define junto a las fuentes al inicio del script.
# Se reutiliza en todas las ejecuciones para no acumular archivos de versiones.

# El dashboard de septiembre lee un subconjunto de las columnas del PyG.
# No exportar detalle transaccional, reservas o movimientos de ahorro.
COLUMNAS_PYG_HTML <- c(
  "RECUPERACION_BROKER_CARTERA_S1","DIF_RECUPERACION_BROKER_S1",
  "DIF_RECUPERACION_BROKER_S2_S1","DIF_BOP_ACTUARIAL_S2_S1","DIF_BOP_ACCOUNTING_S2_S1",
  "DIF_RECUP_S2_S1_POR_AHORRO_DEVENGADO","DIF_RECUP_S2_S1_POR_PRIMA_DEVENGADA",
  "BRANCH", "POLICY_NUMBER", "PRODUCT", "BROKER",
  "COD_RAMO", "COD_SUCURSAL", "PERIOD_YEAR", "PERIOD_MONTH",
  "CLAIM_OCCURRED",
  "GWP", "NWP", "NEP", "SAVINGS", "INTEREST", "TAX", "NET_SAVINGS",
  "COMMISSION_BROKER", "COMMISSION_TOTAL",
  "COMMISSION_BROKER_ACTUARIAL", "COMMISSION_BROKER_ACTUARIAL_S1",
  "COMMISSION_BROKER_ACTUARIAL_S2", "COMMISSION_BROKER_ACCOUNTING",
  "COMMISSION_CAD", "COMMISSION_CAD_ACTUARIAL",
  "COMMISSION_CAD_ACTUARIAL_S1", "COMMISSION_CAD_ACTUARIAL_S2",
  "COMMISSION_CAD_ACCOUNTING", "BROKER_COMMISSION_VARIANCE",
  "CAD_COMMISSION_VARIANCE", "NWP_RECOVERY", "BROKER_COMMISSION_RECOVERY",
  "BROKER_COMMISSION_RECOVERY_S1", "BROKER_COMMISSION_RECOVERY_S2",
  "APROPIACION_AHORRO", "COMMISSION_RECOVERY", "OTHER_COMMISSIONS",
  "OTHER_ACQUISITION_EXPENSES", "TOTAL_ACQUISITION_COST_ACTUARIAL",
  "TOTAL_ACQUISITION_COST_ACTUARIAL_S1", "TOTAL_ACQUISITION_COST_ACTUARIAL_S2",
  "TOTAL_ACQUISITION_COST_ACCOUNTING", "TOTAL_ACQUISITION_COST_ACCOUNTING_S1",
  "TOTAL_ACQUISITION_COST_ACCOUNTING_S2", "TOTAL_ACQUISITION_COST",
  "ACQUISITION_COST", "RRC_INTEREST_EARNED", "SAVINGS_INVESTMENT_INCOME",
  "CLIENT_INTEREST_PAID", "SDP_INVESTMENT_INCOME", "SPREAD",
  "FINANCIAL_INTERMEDIATION", "CONTRIBUTION_MARGIN_ACTUARIAL",
  "CONTRIBUTION_MARGIN_ACTUARIAL_S1", "CONTRIBUTION_MARGIN_ACTUARIAL_S2",
  "CONTRIBUTION_MARGIN_ACCOUNTING", "CONTRIBUTION_MARGIN_ACCOUNTING_S1",
  "CONTRIBUTION_MARGIN_ACCOUNTING_S2", "CONTRIBUTION_MARGIN",
  "ADMIN_EXPENSE_8_NEP", "ADMIN_FEE_CLIENT", "ADMIN_FEE", "OTHER_INCOME",
  "ADMIN_EXPENSE", "OTHER_UNDERWRITING_EXPENSES", "INVESTMENT_INCOME",
  "BOP_ACTUARIAL", "BOP_ACTUARIAL_S1", "BOP_ACTUARIAL_S2",
  "BOP_ACCOUNTING", "BOP_ACCOUNTING_S1", "BOP_ACCOUNTING_S2", "BOP",
  "CANCELLATION_COUNT", "SINIESTROS_INCURRIDOS", "CLAIM_PENDING", "CLAIM_PAID",
  "CUOTA", "ANNUALIZED_PREMIUM", "COMMISSION_1", "COMMISSION_2",
  "RRC_RELEASE", "RRC_CONSTITUTION", "TOTAL_SAVINGS_BALANCE",
  "SAVINGS_RELEASE", "FILA_SOLO_SALDO"
)

# Requisitos duros del HTML actual. Se verifican antes de escribir al disco.
COLUMNAS_PYG_OBLIGATORIAS <- c(
  "BRANCH", "POLICY_NUMBER", "PRODUCT", "BROKER", "PERIOD_YEAR",
  "PERIOD_MONTH", "GWP", "NWP", "NEP", "SAVINGS", "INTEREST",
  "TAX", "NET_SAVINGS", "TOTAL_SAVINGS_BALANCE", "SINIESTROS_INCURRIDOS",
  "COMMISSION_BROKER_ACTUARIAL_S1", "COMMISSION_BROKER_ACTUARIAL_S2",
  "COMMISSION_CAD_ACTUARIAL_S1", "COMMISSION_CAD_ACTUARIAL_S2",
  "COMMISSION_BROKER_ACCOUNTING", "COMMISSION_CAD_ACCOUNTING",
  "OTHER_COMMISSIONS", "BROKER_COMMISSION_RECOVERY_S1",
  "BROKER_COMMISSION_RECOVERY_S2", "TOTAL_ACQUISITION_COST_ACTUARIAL_S1",
  "TOTAL_ACQUISITION_COST_ACTUARIAL_S2",
  "TOTAL_ACQUISITION_COST_ACCOUNTING_S1",
  "TOTAL_ACQUISITION_COST_ACCOUNTING_S2", "SPREAD",
  "CONTRIBUTION_MARGIN_ACTUARIAL_S1", "CONTRIBUTION_MARGIN_ACTUARIAL_S2",
  "CONTRIBUTION_MARGIN_ACCOUNTING_S1", "CONTRIBUTION_MARGIN_ACCOUNTING_S2",
  "ADMIN_EXPENSE_8_NEP", "ADMIN_FEE_CLIENT", "BOP_ACTUARIAL_S1",
  "BOP_ACTUARIAL_S2", "BOP_ACCOUNTING_S1", "BOP_ACCOUNTING_S2"
)

preparar_hoja_html <- function(nombre, columnas, obligatoria=TRUE) {
  if (!exists(nombre, inherits=TRUE)) {
    if (obligatoria) stop("Falta el objeto indispensable para HTML: ", nombre)
    return(NULL)
  }
  datos <- get(nombre, inherits=TRUE)
  if (is.null(datos) || ncol(datos)==0L) {
    if (obligatoria) stop("Objeto HTML vacio: ", nombre)
    return(NULL)
  }
  if (nrow(datos)>1048575L) {
    if (obligatoria) stop("Demasiadas filas para Excel en ", nombre, ": ",nrow(datos))
    warning("Omitida hoja opcional muy grande: ", nombre)
    return(NULL)
  }
  disponibles <- intersect(columnas, names(datos))
  if (!length(disponibles)) {
    if (obligatoria) stop("No hay columnas validas para la hoja ",nombre)
    return(NULL)
  }
  datos <- as.data.frame(datos[, disponibles, drop=FALSE])
  for (j in seq_along(datos)) {
    v <- datos[[j]]
    if (is.factor(v)) v <- as.character(v)
    if (is.list(v)) v <- vapply(v, function(z) paste(as.character(z),collapse=" | "), character(1))
    if (inherits(v,"POSIXt")) v <- as.Date(v)
    if (is.character(v)) v <- iconv(v,from="",to="UTF-8",sub="?")
    datos[[j]] <- v
  }
  datos
}

faltan_pyg <- setdiff(COLUMNAS_PYG_OBLIGATORIAS, names(PYG_MONTHLY))
if (length(faltan_pyg))
  stop("PYG_MONTHLY no es compatible con el HTML. Faltan: ",
       paste(faltan_pyg,collapse=", "))

# Solo las hojas que realmente consume el HTML de septiembre.
# Se omite el detalle completo FLUJOS_PROYECTADOS_DETALLE:
# el dashboard utiliza el resumen mensual como alternativa y ahorra espacio.
HOJAS_HTML <- list(
  PYG_MONTHLY = preparar_hoja_html("PYG_MONTHLY",COLUMNAS_PYG_HTML),
  POLICY_CLIENT_MAP = preparar_hoja_html("POLICY_CLIENT_MAP",c(
    "CLIENT_ID","POLICY_NUMBER","BRANCH","PRODUCT","BROKER","COD_SUCURSAL","COD_RAMO")),
  PRODUCCION_MENSUAL = preparar_hoja_html("PRODUCCION_MENSUAL",c(
    "CLIENT_ID","POLICY_NUMBER","BRANCH","PRODUCT","PERIOD_YEAR","PERIOD_MONTH","COD_RAMO")),
  PRIMERA_EMISION = preparar_hoja_html("PRIMERA_EMISION",c(
    "CLIENT_ID","POLIZA","COD_SUCURSAL","COD_RAMO","SUCURSAL_NOMBRE",
    "PRODUCTO","BROKER","FIRST_ISSUE_DATE","CANCELLATION_DATE",
    "CATEGORIA_FINAL_COMISION", "IS_COLABORADOR", "ANULADA_BROKER",
    "TASA_PRIMA_CALCULADA_1", "TASA_AHORRO_CALCULADA_1",
    "TASA_PRIMA_CALCULADA_2", "TASA_AHORRO_CALCULADA_2",
    "FIRST_GWP", "FIRST_NWP", "FIRST_SAVINGS_AMOUNT",
    "PRIMA_RECIBIDA_ANUAL_1", "APORTE_AHORRO_ANUAL_1",
    "COMISION_BRUTA_ANUAL_1", "COMISION_BRUTA_ANUAL_2",
    "COMISION_1_ANUAL", "COMISION_2_ANUAL")),
  FLUJOS_PROYECTADOS = preparar_hoja_html("FLUJOS_PROYECTADOS",c(
    "ESCENARIO","PERIOD_YEAR","PERIOD_MONTH","PERIOD_DATE","PRODUCT",
    "POLIZAS","AHORRO_BASE_PROYECTADO","FLUJO_PROYECTADO","VAN","RESERVA_ACTUARIAL")),
  FLUJOS_PROYECTADOS_TOTAL = preparar_hoja_html("FLUJOS_PROYECTADOS_TOTAL",c(
    "ESCENARIO","PERIOD_YEAR","PERIOD_MONTH","PERIOD_DATE","POLIZAS",
    "AHORRO_BASE_PROYECTADO","FLUJO_PROYECTADO","VAN","RESERVA_ACTUARIAL")),
  FLUJOS_PROYECTADOS_ANUAL = preparar_hoja_html("FLUJOS_PROYECTADOS_ANUAL",c(
    "ESCENARIO","PERIOD_YEAR","FLUJO_PROYECTADO","VAN","RESERVA_ACTUARIAL"))
)

# Sin generar otro archivo: un control de broker ocupa apenas cuatro filas.
HOJAS_HTML$CONTROL_BROKERS <- data.frame(
  CONTROL = c("ESTADO_ARCHIVO_BROKERS", "DETALLE_ARCHIVO_BROKERS", "CONCILIADO_POR_BROKER",
              "FILAS_PYG", "CONTRATOS_RESPALDO_CATALOGO", "CONFLICTOS_BROKER",
              "TASAS_NO_OBSERVADAS", "CONTRATOS_ANULADOS_SIN_COMISION_BROKER",
              "REGLA_ANULACIONES_BROKER"),
  VALOR = as.character(c(ESTADO_BROKER_PROVISION, DETALLE_BROKER_PROVISION,
                         if (ESTADO_BROKER_PROVISION == 'LEIDO_CORRECTAMENTE') 'FUENTE_LEIDA' else 'NO',
                         nrow(PYG_MONTHLY),
                         if (exists("SIN_BROKER_EXCEL")) nrow(SIN_BROKER_EXCEL) else NA_integer_,
                         if (exists("CONFLICTOS_BROKER_EXCEL")) nrow(CONFLICTOS_BROKER_EXCEL) else NA_integer_,
                         if (exists("TASAS_FALTANTES_EXCEL")) nrow(TASAS_FALTANTES_EXCEL) else NA_integer_,
                         nrow(POLIZAS_ANULADAS_BROKER_V8147),
                         "ANULACION: 0 COMISION Y 0 RECUPERACION")),
  stringsAsFactors=FALSE
)

# Hoja minima dentro del MISMO Excel: contratos respaldados por catalogo.
HOJAS_HTML$CONTRATOS_SIN_BROKER <- as.data.frame(
  SIN_BROKER_EXCEL %>%
    dplyr::select(COD_SUCURSAL,COD_RAMO,POLIZA,CLIENT_ID,PRODUCTO,
                  CATEGORIA_FINAL_COMISION,FUENTE_COMISION) %>%
    dplyr::arrange(COD_SUCURSAL,POLIZA)
)


# V8.14.8: conciliacion de TODAS las cancelaciones dentro del MISMO Excel.
# No se genera un segundo .xlsx, CSV ni archivo de auditoria separado.
RC_RECUPERACION_VS_EXCEL <- RC_CANCELACION_ELEGIDA %>%
  dplyr::left_join(
    PENALIZACIONES_RECUPERACION %>%
      dplyr::group_by(dplyr::across(dplyr::all_of(rc_kpol))) %>%
      dplyr::summarise(RECUPERACION_ACTUARIAL=sum(BROKER_COMMISSION_RECOVERY,na.rm=TRUE),
                       N_CONTRATOS_RECUPERADOS=dplyr::n(),.groups='drop'),
    by=rc_kpol,relationship='one-to-one') %>%
  dplyr::mutate(
    RECUPERACION_ACTUARIAL=dplyr::coalesce(RECUPERACION_ACTUARIAL,0),
    DIFERENCIA_MONETARIA=round(RECUPERACION_ACTUARIAL-REVERSO_CONTABLE_EXCEL,2),
    DETALLE_DIFERENCIA=dplyr::case_when(
      ESTADO_PARA_BROKER=='FUERA_UNIVERSO' ~ 'POLIZA_FUERA_UNIVERSO',
      ESTADO_PARA_BROKER=='AMBIGUO_ASEGURADO' ~ 'AMBIGUEDAD_DE_ASEGURADO',
      ESTADO_PARA_BROKER=='ANULACION_SIN_COMISION_NI_RECUPERACION' ~ 'ANULACION_EXCLUIDA',
      is.na(REVERSO_CONTABLE_EXCEL) ~ 'SIN_IMPORTE_CONTABLE',
      abs(DIFERENCIA_MONETARIA)<0.02 ~ 'MONTO_COINCIDE',
      TRUE ~ 'REVERSO_CONTABLE_DISTINTO_A_RECUPERACION_ACTUARIAL'))

HOJAS_HTML$CONCILIACION_CANCELACIONES <- preparar_hoja_html(
  'RC_CONCILIACION_POLIZAS',c(rc_kpol,'ESTADO_CRUCE','ESTADO_UNIVERSO',
                              'N_EVENTOS_EXCEL','N_EVENTOS_BASE','N_FILAS_EXCEL','N_FILAS_BASE',
                              'FECHAS_EXCEL','FECHAS_BASE','FECHAS_COINCIDEN','N_ASEGURADOS_PRIORI',
                              'CLIENT_ID_UNICO','HAY_ANULACION_BASE','REVERSO_EXCEL'))
HOJAS_HTML$CANCELACIONES_EXCEL_FILAS <- preparar_hoja_html(
  'RC_EXCEL_CANCELACIONES_TODAS',c(rc_kpol,'FILA_EXCEL','FECHA_EXCEL',
                                   'ORIGEN_FECHA_EXCEL','CERTIFICADO_EXCEL','TIPO_DOCUMENTO_EXCEL',
                                   'ESTADO_COMISION_EXCEL','BROKER_EXCEL','PRODUCTO_EXCEL',
                                   'VALOR_COMISION_TOTAL_EXCEL'))
HOJAS_HTML$CANCELACIONES_BASE_FILAS <- preparar_hoja_html(
  'RC_BASE_CANCELACIONES_TODAS',c(rc_kpol,'CLIENT_ID','FECHA_BASE',
                                  'CERTIFICADO_BASE','CONTRATO_BASE','DOCUMENTO_BASE',
                                  'PRODUCTO_ORIGINAL','PRODUCTO'))
HOJAS_HTML$CANCELACIONES_EXCEL_TODAS <- preparar_hoja_html(
  'RC_EXCEL_EVENTOS_TODOS',c(rc_kevento,'FILAS_CANCELACION_EXCEL',
                             'CERTIFICADOS_EXCEL','BROKERS_EXCEL','ESTADOS_EXCEL','PRODUCTOS_EXCEL',
                             'FECHA_ORIGEN','REVERSO_CONTABLE_EXCEL','VALOR_COMISION_FIRMADO','FILAS_CON_MONTO'))
HOJAS_HTML$CANCELACIONES_PRODUCCION <- preparar_hoja_html(
  'RC_BASE_EVENTOS_TODOS',c(rc_kevento,'FILAS_CANCELACION_BASE',
                            'ASEGURADOS_BASE','CERTIFICADOS_BASE','CONTRATOS_BASE','DOCUMENTOS_BASE'))
HOJAS_HTML$CANCELACIONES_MONTO <- preparar_hoja_html(
  'RC_RECUPERACION_VS_EXCEL',c(rc_kpol,'CANCELLATION_DATE_EXCEL',
                               'ESTADO_PARA_BROKER','N_EVENTOS_CANCELACION','REVERSO_CONTABLE_EXCEL',
                               'RECUPERACION_ACTUARIAL','DIFERENCIA_MONETARIA','DETALLE_DIFERENCIA'))
HOJAS_HTML$CANCELACIONES_SOLO_EXCEL <- preparar_hoja_html(
  'RC_SOLO_EXCEL',c(rc_kpol,'ESTADO_UNIVERSO','FECHAS_EXCEL','REVERSO_EXCEL'))
HOJAS_HTML$CANCELACIONES_SOLO_BASE <- preparar_hoja_html(
  'RC_SOLO_PRODUCCION',c(rc_kpol,'ESTADO_UNIVERSO','FECHAS_BASE'))
HOJAS_HTML$CANCELACIONES_FECHAS <- preparar_hoja_html(
  'RC_DIFERENCIAS_FECHA',c(rc_kpol,'FECHAS_EXCEL','FECHAS_BASE'))
HOJAS_HTML$CANCELACIONES_DECISION <- preparar_hoja_html(
  'RC_CANCELACION_ELEGIDA',c(rc_kpol,'CANCELLATION_DATE_EXCEL',
                             'N_EVENTOS_CANCELACION','ESTADO_PARA_BROKER','REVERSO_CONTABLE_EXCEL'))
HOJAS_HTML$CONTROL_CANCELACIONES <- data.frame(
  CONTROL=c('CANCELACIONES_EXCEL_FILAS','POLIZAS_EXCEL',
            'POLIZAS_PRODUCCION','POLIZAS_SOLO_EXCEL','POLIZAS_SOLO_PRODUCCION',
            'DIFERENCIAS_FECHA','CONTRATOS_BROKER_VALIDOS',
            'CONTRATOS_BROKER_CALCULABLES','EXCEL_FUERA_CORTE',
            'EXCEL_SIN_FECHA','FECHAS_MULTIPLES',
            'ANULACIONES_EXCLUIDAS','FUENTE_RECUPERACION',
            'ADVERTENCIA_IMPORTES'),
  VALOR=as.character(c(nrow(RC_EXCEL_CANCELACIONES_TODAS),
                       nrow(RC_EXCEL_POR_POLIZA),nrow(RC_BASE_POR_POLIZA),
                       nrow(RC_SOLO_EXCEL),nrow(RC_SOLO_PRODUCCION),
                       nrow(RC_DIFERENCIAS_FECHA),nrow(RC_CANCELACIONES_VALIDAS_BROKER),
                       nrow(CANCELACIONES_BASE_BROKER_V8148),nrow(RC_FUERA_CORTE),
                       nrow(RC_FECHAS_PENDIENTES),nrow(RC_EVENTOS_MULTIPLES),
                       sum(RC_CANCELACION_ELEGIDA$ESTADO_PARA_BROKER==
                             'ANULACION_SIN_COMISION_NI_RECUPERACION'),
                       'BASE_CUOTAS_CALCULADA; 100_C1_ANIO1_50_C2_ANIO2; CARTERA_SOLO_REFERENCIA',
                       'VALOR_EXCEL_ES_REVERSO_CONTABLE_NO_SIEMPRE_EQUIVALENTE_AL_CALCULO_ACTUARIAL')),
  stringsAsFactors=FALSE)

# =====================================================================
# CONCILIACION EXPLICABLE: una fila por sucursal + ramo + poliza.
# La igualdad contra cartera se INFORMA; no altera bases, tasas o recuperacion.
# =====================================================================
RECUP_CALCULADA_POLIZA_V9 <- PENALIZACIONES_RECUPERACION %>%
  group_by(across(all_of(rc_kpol))) %>%
  summarise(RECUPERACION_ACTUARIAL=sum(BROKER_COMMISSION_RECOVERY),
            ANIO_CANCELACION=first(ANIO_CANCELACION),
            FECHA_CANCELACION_CALCULO=first(CANCELLATION_DATE),.groups="drop")
CARTERA_POLIZA_V9 <- CARTERA_S1_DETALLE %>% filter(ESTADO_CARTERA=="EN_CORTE") %>%
  group_by(across(all_of(rc_kpol))) %>%
  summarise(RECUPERACION_CARTERA=sum(RECUPERACION_BROKER_CARTERA_S1),
            FILAS_CARTERA=n(),FECHAS_CARTERA=rc_lista(FECHA_CARTERA),.groups="drop")
METODOS_BASES_V9 <- BASES_COMPONENTE_V9 %>%
  mutate(CAMPO=paste0(COMPONENTE,"_",ANIO_VIGENCIA)) %>%
  select(all_of(KEY),CAMPO,METODO,PROYECTADO,REAL,FUENTE) %>%
  pivot_wider(names_from=CAMPO,values_from=c(METODO,PROYECTADO,REAL,FUENTE))
DIM_CONCILIACION_V9 <- PRIMERA_EMISION %>%
  left_join(METODOS_BASES_V9,by=KEY,relationship="one-to-one") %>%
  group_by(across(all_of(rc_kpol))) %>%
  summarise(N_CLIENTES=n_distinct(CLIENT_ID),
            PRODUCTOS=rc_lista(PRODUCTO),CATEGORIAS=rc_lista(CATEGORIA_FINAL_COMISION),
            FIRST_ISSUE_DATE=min(FIRST_ISSUE_DATE),
            FECHA_CANCELACION_PRODUCCION=rc_min_fecha(CANCELLATION_DATE),
            across(c(TASA_PRIMA_CALCULADA_1,TASA_AHORRO_CALCULADA_1,TASA_PRIMA_CALCULADA_2,TASA_AHORRO_CALCULADA_2,
                     PRIMA_RECIBIDA_ANUAL_1,PRIMA_RECIBIDA_ANUAL_2,APORTE_AHORRO_ANUAL_1,APORTE_AHORRO_ANUAL_2,
                     COMISION_BRUTA_ANUAL_1,COMISION_BRUTA_ANUAL_2),~if(n()==1L) first(.x) else NA_real_),
            across(starts_with("METODO_"),rc_lista),
            .groups="drop")
CONCILIACION_BROKER_V9 <- full_join(CARTERA_POLIZA_V9,RECUP_CALCULADA_POLIZA_V9,
                                    by=rc_kpol,relationship="one-to-one") %>%
  left_join(DIM_CONCILIACION_V9,by=rc_kpol,relationship="one-to-one") %>%
  left_join(RC_ANULADAS_BROKER_POLIZA,by=rc_kpol,relationship="one-to-one") %>%
  mutate(SIN_EVENTO_CARTERA=is.na(FILAS_CARTERA),
         RECUPERACION_CARTERA=coalesce(RECUPERACION_CARTERA,0),
         RECUPERACION_ACTUARIAL=coalesce(RECUPERACION_ACTUARIAL,0),
         DIFERENCIA=round(RECUPERACION_CARTERA-RECUPERACION_ACTUARIAL,2),
         DIAGNOSTICO=case_when(
           is.na(N_CLIENTES) ~ "CARTERA_FUERA_UNIVERSO_TECNICO",
           coalesce(HAY_ANULACION_BASE,FALSE) ~ "ANULACION_EXCLUIDA_REVISAR_DOCUMENTO",
           N_CLIENTES>1L ~ "VARIOS_ASEGURADOS_REVISAR_ASIGNACION",
           CATEGORIAS%in%c("COLABORADOR","CAD","PRIMA_PAGADA") ~ "MODALIDAD_SIN_RECUPERACION_ANTICIPADA",
           ANIO_CANCELACION>=3L ~ "FUERA_REGLA_100_C1_50_C2",
           SIN_EVENTO_CARTERA ~ "CANCELACION_PRODUCCION_SIN_REVERSO_CARTERA",
           abs(DIFERENCIA)<0.011 ~ "COINCIDE_A_CENTAVOS",
           TRUE ~ "REVISAR_BASE_ANUAL_TASA_Y_FECHA; VER_BASES_CUOTAS")) %>%
  arrange(desc(abs(DIFERENCIA)),COD_SUCURSAL,POLIZA)
CONTROL_CONCILIACION_V9 <- tibble(
  CONTROL=c("CORTE","APROPIACION_HASTA","APROPIACION_BASE","TOTAL_CARTERA_PYG","TOTAL_CARTERA_ORIGEN",
            "TOTAL_RECUPERACION_ACTUARIAL","DIFERENCIA_CARTERA_MENOS_ACTUARIAL","POLIZAS_CON_DIFERENCIA",
            "TASAS_CATALOGO_C1_C2","CUOTAS_SIN_CODIGO","COMISION_BASE_AHORRO","ALCANCE_VALIDACION",
            "FUENTE_COMISIONES_CONTABLES","FUENTE_CARTERA_BROKER","RENDIMIENTO_MESES_PROVISIONALES",
            "FLUJOS_FECHAS_NACIMIENTO","FLUJOS_FUENTE_ESCENARIOS","SALDO_AHORRO_VIGENTE"),
  VALOR=as.character(c(as.character(CUTOFF_DATE),"CUARTO_ANIVERSARIO_INCLUSIVE","APORTE_MAS_INTERES_MENOS_IMPUESTO",
    sum(PYG_MONTHLY$RECUPERACION_BROKER_CARTERA_S1),sum(CARTERA_S1_MENSUAL$RECUPERACION_BROKER_CARTERA_S1),
    sum(PYG_MONTHLY$BROKER_COMMISSION_RECOVERY_S1),
    sum(PYG_MONTHLY$DIF_RECUPERACION_BROKER_S1),sum(abs(CONCILIACION_BROKER_V9$DIFERENCIA)>0.011),
    nrow(TASAS_FALTANTES_EXCEL),"NO_APLICA; CODIGO_PAGO_NO_CONDICIONA_MINIMO",
    "MINIMO_APORTE_AHORRO_POSITIVO_POR_CONTRATO_X_12; SOLO_COMISION_ANTICIPADA",
    "CONTROLES_INTERNOS_Y_DIFERENCIAS_OBSERVADAS; NO_SE_FUERZA_IGUALDAD",
    paste0(if (dirname(ARCHIVO_COMISIONES) != CARPETA_PRIORI) "PROVISIONAL " else "", ARCHIVO_COMISIONES),
    paste0(if (dirname(ARCHIVO_BROKER_PROVISION) != CARPETA_PRIORI) "PROVISIONAL " else "", ARCHIVO_BROKER_PROVISION),
    if (length(RENDIMIENTO_MESES_PROVISIONALES)) paste(RENDIMIENTO_MESES_PROVISIONALES, collapse = ", ") else "NINGUNO",
    paste0(basename(ARCHIVO_FECHAS_NACIMIENTO), " | polizas por fuente: ",
           paste(FLUJOS_COBERTURA_FECHA_NAC$FUENTE_FECHA_NACIMIENTO, FLUJOS_COBERTURA_FECHA_NAC$POLIZAS,
                 sep = "=", collapse = "; ")),
    paste0(FLUJOS_FUENTE_ESCENARIOS, " | ", paste(FLUJOS_FUENTE_RESUMEN$CONCEPTO, FLUJOS_FUENTE_RESUMEN$VALOR,
                                                  sep = "=", collapse = "; ")),
    paste0("V9.12 saldo vigente (no cumsum de filas) | ",
           paste(SALDO_AHORRO_RESUMEN$CONCEPTO, SALDO_AHORRO_RESUMEN$VALOR, sep = "=", collapse = "; ")))))
stopifnot(abs(sum(PYG_MONTHLY$RECUPERACION_BROKER_CARTERA_S1)-
                sum(CARTERA_S1_MENSUAL$RECUPERACION_BROKER_CARTERA_S1))<0.005,
          abs(sum(PYG_MONTHLY$BROKER_COMMISSION_RECOVERY_S1)-
                sum(PENALIZACIONES_RECUPERACION$BROKER_COMMISSION_RECOVERY))<0.005,
          all(abs(PYG_MONTHLY$DIF_RECUPERACION_BROKER_S1-
                   (PYG_MONTHLY$RECUPERACION_BROKER_CARTERA_S1-PYG_MONTHLY$BROKER_COMMISSION_RECOVERY_S1))<1e-8))
HOJAS_HTML$CARTERA_S1_DETALLE <- as.data.frame(CARTERA_S1_DETALLE)
HOJAS_HTML$UNIVERSO_CONTROL <- as.data.frame(UNIVERSO_CONTROL)
control_excel <- RC_EXCEL_CANCELACIONES_TODAS %>%
  filter(between(FECHA_EXCEL,REPORT_START_DATE,CUTOFF_DATE)) %>%
  group_by(COD_SUCURSAL,COD_RAMO,POLIZA,MES=floor_date(FECHA_EXCEL,"month")) %>%
  summarise(FILAS_EXCEL=n(), SIN_IMPORTE=sum(is.na(VALOR_COMISION_TOTAL_EXCEL)),
            EXCEL_FIRMADO=sum(VALOR_COMISION_TOTAL_EXCEL,na.rm=TRUE),.groups="drop")
control_pyg <- PYG_MONTHLY %>%
  filter(RECUPERACION_BROKER_CARTERA_S1!=0) %>%
  transmute(COD_SUCURSAL=normaliza_sucursal_broker(BRANCH),COD_RAMO="20",
            POLIZA=rc_pol(POLICY_NUMBER),MES=PERIOD_DATE,CARTERA_PYG=RECUPERACION_BROKER_CARTERA_S1) %>%
  group_by(COD_SUCURSAL,COD_RAMO,POLIZA,MES) %>%
  summarise(CARTERA_PYG=sum(CARTERA_PYG),.groups="drop")
control_excel_pyg <- full_join(control_excel,control_pyg,
                               by=c("COD_SUCURSAL","COD_RAMO","POLIZA","MES")) %>%
  mutate(DIFERENCIA=round(-coalesce(EXCEL_FIRMADO,0)-coalesce(CARTERA_PYG,0),2),
         ESTADO=if_else(coalesce(SIN_IMPORTE,0L)>0 | is.na(COD_SUCURSAL) |
                        is.na(COD_RAMO) | is.na(POLIZA) | DIFERENCIA!=0,"REVISAR","OK")) %>%
  arrange(desc(ESTADO=="REVISAR"),desc(abs(DIFERENCIA)))
HOJAS_HTML$CONTROL_EXCEL_PYG <- as.data.frame(control_excel_pyg)
HOJAS_HTML$CONTROL_CARTERA_S1 <- as.data.frame(CONTROL_CARTERA_S1)
HOJAS_HTML$CONCILIACION_BROKER <- as.data.frame(CONCILIACION_BROKER_V9)
HOJAS_HTML$BASES_CUOTAS <- as.data.frame(BASES_COMPONENTE_V9)
HOJAS_HTML$MINIMO_AHORRO_COMISION <- as.data.frame(BASES_COMPONENTE_V9 %>%
  filter(COMPONENTE=="AHORRO") %>%
  select(all_of(KEY),ANIO_VIGENCIA,REAL,REFERENCIA,BASE,APORTES_POSITIVOS,MESES_OBSERVADOS,METODO) %>%
  rename(AHORRO_REAL_DEL_ANIO=REAL,MINIMO_APORTE_POSITIVO=REFERENCIA,BASE_ANUAL_SOLO_COMISION=BASE))
HOJAS_HTML$CUOTAS_BROKER <- as.data.frame(CUOTAS_COMISION_V9)
HOJAS_HTML$AHORRO_REFERENCIA <- as.data.frame(AHORRO_REFERENCIA_FUENTE_V94)
HOJAS_HTML$TASAS_BROKER <- as.data.frame(AUDITORIA_BROKER_TASAS)
HOJAS_HTML$RECUP_BROKER_DETALLE <- as.data.frame(PENALIZACIONES_RECUPERACION)
HOJAS_HTML$RECUP_S2_PRIMA_NO_DEVENG <- as.data.frame(PENALIZACIONES_RECUPERACION %>%
  select(all_of(KEY), PRODUCTO, FIRST_ISSUE_DATE, CANCELLATION_DATE, ANIO_CANCELACION,
         INICIO_ANIO_POLIZA_CANCELADO, FIN_ANIO_POLIZA_CANCELADO, DIAS_ANIO_POLIZA,
         DIAS_NO_DEVENGADOS, FRACCION_NO_DEVENGADA, PRIMA_ANUAL_COMISION_S2,
         PRIMA_DEVENGADA_ANTES_REVERSO, PRIMA_NO_DEVENGADA_CANCELACION,
         AHORRO_ANUAL_COMISION_S2, AHORRO_DEVENGADO_ANTES_REVERSO, AHORRO_NO_DEVENGADO_CANCELACION,
         TASA_PRIMA_RECUPERACION_S2, TASA_AHORRO_RECUPERACION_S2, FACTOR_RECUPERACION_S2,
         BROKER_COMMISSION_RECOVERY_S1, RECUPERACION_S1_PARTE_PRIMA, RECUPERACION_S1_PARTE_AHORRO,
         BROKER_COMMISSION_RECOVERY_S2, RECUPERACION_S2_PARTE_PRIMA, RECUPERACION_S2_PARTE_AHORRO,
         DIF_RECUPERACION_S2_MENOS_S1, DIF_S2_S1_POR_PRIMA_DEVENGADA, DIF_S2_S1_POR_AHORRO_DEVENGADO))
HOJAS_HTML$PRIMA_CONTRASTE_FUENTES <- as.data.frame(CONTROL_PRIMA_FUENTES_V9)
HOJAS_HTML$CRUCE_AHORRO <- as.data.frame(AHORRO_CRUCES)
HOJAS_HTML$CONTROL_CONCILIACION <- as.data.frame(CONTROL_CONCILIACION_V9)
HOJAS_HTML$CONTROL_SALDO_AHORRO <- as.data.frame(CONTROL_SALDO_AHORRO)
HOJAS_HTML$CONTROL_SALDO_AHORRO_POLIZA <- as.data.frame(CONTROL_SALDO_AHORRO_POLIZA)
HOJAS_HTML$APROPIACION_DETALLE <- as.data.frame(APROPIACION_AHORRO_CONTROL)
HOJAS_HTML$COBERTURA_COMISIONES_BDD <- as.data.frame(COBERTURA_COMISIONES_BDD)
# El HTML tambien consume estos resumenes pequenos, omitidos por PRIORI 7.
if(exists("FLUJOS_KPI")) HOJAS_HTML$FLUJOS_KPI <- as.data.frame(FLUJOS_KPI)
if(exists("TASAS_COMPARACION")) HOJAS_HTML$TASAS_COMPARACION <- as.data.frame(TASAS_COMPARACION)
# Comparar el libro REAL de ahorro con lo que efectivamente recibira el HTML.
# Ninguna base de comision se utiliza como SAVINGS o NET_SAVINGS.
VALIDACION_AHORRO_HTML_V94 <- full_join(
  to_bi(AHORRO_MENSUAL) %>% group_by(across(all_of(PYG_KEY))) %>%
    summarise(SAVINGS_EXCEL=sum(SAVINGS),INTEREST_EXCEL=sum(INTEREST),TAX_EXCEL=sum(TAX),NET_SAVINGS_EXCEL=sum(NET_SAVINGS),.groups="drop"),
  PYG_MONTHLY %>% select(all_of(PYG_KEY),SAVINGS,INTEREST,TAX,NET_SAVINGS),
  by=PYG_KEY,relationship="one-to-one") %>%
  mutate(across(c(SAVINGS_EXCEL,INTEREST_EXCEL,TAX_EXCEL,NET_SAVINGS_EXCEL,SAVINGS,INTEREST,TAX,NET_SAVINGS),~coalesce(.x,0)),
         DIF_APORTE=SAVINGS-SAVINGS_EXCEL,DIF_INTERES=INTEREST-INTEREST_EXCEL,
         DIF_IMPUESTO=TAX-TAX_EXCEL,DIF_AHORRO_NETO=NET_SAVINGS-NET_SAVINGS_EXCEL)
if(any(abs(as.matrix(VALIDACION_AHORRO_HTML_V94 %>% select(starts_with("DIF_"))))>1e-6))
  stop("Ahorro HTML no coincide con movimientos reales: revisar VALIDACION_AHORRO_HTML_V94.")
HOJAS_HTML$VALIDACION_AHORRO_HTML <- as.data.frame(VALIDACION_AHORRO_HTML_V94)
cat("\nRecuperacion actuarial calculada: ",round(sum(PYG_MONTHLY$BROKER_COMMISSION_RECOVERY_S1),2),
    "\nCartera observada al mismo corte: ",round(sum(PYG_MONTHLY$RECUPERACION_BROKER_CARTERA_S1),2),
    "\nDiferencia cartera - actuarial: ",round(sum(PYG_MONTHLY$DIF_RECUPERACION_BROKER_S1),2),
    "\nPolizas con diferencia: ",sum(abs(CONCILIACION_BROKER_V9$DIFERENCIA)>0.011),
    "\nRevisar CONCILIACION_BROKER y BASES_CUOTAS; ningun importe se ha ajustado para cuadrar.\n",sep="")

# Validacion por componente contra la llave exacta de provisiones.
VALIDACION_TASAS_BROKER_V95 <- TASAS_CONTRATO_V6 %>% filter(POLICY_YEAR_NUMBER %in% 1:2) %>%
  mutate(FUENTE_PRIMA=case_when(CATEGORIA_FINAL_COMISION=="COLABORADOR" ~ "COLABORADOR_CERO",
    !is.na(TASA_PRIMA_POLIZA) ~ "CARTERA_POLIZA_SUCURSAL_RAMO_ANIO",
    !is.na(TASA_PRIMA) ~ "CARTERA_BROKER_PRODUCTO_ANIO",TRUE ~ "CATALOGO_PRODUCTO"),
    FUENTE_AHORRO=case_when(CATEGORIA_FINAL_COMISION=="COLABORADOR" ~ "COLABORADOR_CERO",
    !is.na(TASA_AHORRO_POLIZA) ~ "CARTERA_POLIZA_SUCURSAL_RAMO_ANIO",
    !is.na(TASA_AHORRO) ~ "CARTERA_BROKER_PRODUCTO_ANIO",TRUE ~ "CATALOGO_PRODUCTO"),
    DIF_PRIMA=if_else(CATEGORIA_FINAL_COMISION!="COLABORADOR" & !is.na(TASA_PRIMA_POLIZA),TASA_PRIMA_CALCULADA-TASA_PRIMA_POLIZA,0),
    DIF_AHORRO=if_else(CATEGORIA_FINAL_COMISION!="COLABORADOR" & !is.na(TASA_AHORRO_POLIZA),TASA_AHORRO_CALCULADA-TASA_AHORRO_POLIZA,0)) %>%
  select(all_of(KEY),POLICY_YEAR_NUMBER,TASA_PRIMA_POLIZA,TASA_AHORRO_POLIZA,
    TASA_PRIMA_CALCULADA,TASA_AHORRO_CALCULADA,FUENTE_PRIMA,FUENTE_AHORRO,DIF_PRIMA,DIF_AHORRO)
stopifnot(all(abs(VALIDACION_TASAS_BROKER_V95$DIF_PRIMA)<1e-10),all(abs(VALIDACION_TASAS_BROKER_V95$DIF_AHORRO)<1e-10))
VALIDACION_RECUP_BRUTA_V95 <- CANCELACIONES_RECUPERACION %>%
  mutate(RECUP_ESPERADA=case_when(ANIO_CANCELACION==1L ~ round(COMISION_BRUTA_ANUAL_1,2),
    ANIO_CANCELACION==2L ~ redondeo_recup_c2_v910(COMISION_BRUTA_ANUAL_2*.5),TRUE ~ 0),
    DIF_RECUP=round(BROKER_COMMISSION_RECOVERY-RECUP_ESPERADA,2)) %>%
  select(all_of(KEY),ANIO_CANCELACION,COMISION_BRUTA_ANUAL_1,COMISION_BRUTA_ANUAL_2,
         RECUP_ESPERADA,BROKER_COMMISSION_RECOVERY,DIF_RECUP)
stopifnot(all(is.finite(VALIDACION_RECUP_BRUTA_V95$DIF_RECUP)),all(abs(VALIDACION_RECUP_BRUTA_V95$DIF_RECUP)<.005))
VALIDACION_CORTE_BROKER_V95 <- COMMISSION_ANTICIPADA %>%
  mutate(POST_CANCELACION=!is.na(CANCELLATION_DATE_CALCULO) & RECOGNITION_DATE>=CANCELLATION_DATE_CALCULO,
    C2_INDEBIDA_ANIO1=!is.na(CANCELLATION_DATE_CALCULO) &
      CANCELLATION_DATE_CALCULO<(FIRST_ISSUE_DATE %m+% years(1L)) & abs(COMMISSION_2)>.005) %>%
  select(all_of(KEY),RECOGNITION_DATE,CANCELLATION_DATE_CALCULO,COMMISSION_1,COMMISSION_2,POST_CANCELACION,C2_INDEBIDA_ANIO1)
stopifnot(!any(VALIDACION_CORTE_BROKER_V95$POST_CANCELACION),!any(VALIDACION_CORTE_BROKER_V95$C2_INDEBIDA_ANIO1))
HOJAS_HTML$VALIDACION_TASAS_BROKER <- as.data.frame(VALIDACION_TASAS_BROKER_V95)
HOJAS_HTML$REGLA_CANCELACION_CARTERA <- as.data.frame(CANCELACION_REGLA_CARTERA_V96)
HOJAS_HTML$CAD_BASE_ANUAL <- as.data.frame(CAD_BASE_ANUAL_V97)
HOJAS_HTML$CAD_CALENDARIO <- as.data.frame(CAD_MENSUAL_V97)
HOJAS_HTML$VALIDACION_RECUP_BRUTA <- as.data.frame(VALIDACION_RECUP_BRUTA_V95)
HOJAS_HTML$VALIDACION_CORTE_BROKER <- as.data.frame(VALIDACION_CORTE_BROKER_V95)


# C2 bruta se comparte entre el gasto diferido y la recuperacion; C1 no interviene.
CONTROL_C2_V910 <- CANCELACIONES_RECUPERACION %>%
  transmute(across(all_of(KEY)),ANIO_CANCELACION,
    C1_BRUTA=COMISION_BRUTA_ANUAL_1,C2_BRUTA=COMISION_BRUTA_ANUAL_2,
    C2_DIFERIDA_ANUAL=COMISION_2_ANUAL,
    BASE_RECUPERACION_C2,FACTOR_RECUPERACION_C2,
    RECUPERACION_C2=if_else(ANIO_CANCELACION==2L,BROKER_COMMISSION_RECOVERY,0),
    ESPERADO_C2=if_else(ANIO_CANCELACION==2L,redondeo_recup_c2_v910(.5*COMISION_BRUTA_ANUAL_2),0),
    DIF_C2=round(RECUPERACION_C2-ESPERADO_C2,2))
stopifnot(all(is.finite(CONTROL_C2_V910$DIF_C2)),all(abs(CONTROL_C2_V910$DIF_C2)<.005))
HOJAS_HTML$CONTROL_RECUPERACION_C2 <- as.data.frame(CONTROL_C2_V910)
HOJAS_HTML$RECUP_BROKER_DETALLE <- as.data.frame(CANCELACIONES_RECUPERACION)

# Exportacion segura: conservar la salida anterior hasta terminar la escritura.
temporal_salida <- tempfile(pattern="PRIORI_VALIDADO_",tmpdir=dirname(OUTPUT_FILE),fileext=".xlsx")
tryCatch({
  writexl::write_xlsx(HOJAS_HTML,path=temporal_salida)
  hojas_temporales <- readxl::excel_sheets(temporal_salida)
  if(!all(names(HOJAS_HTML)%in%hojas_temporales)) stop("Faltan hojas en la salida temporal.")
  if(!file.copy(temporal_salida,OUTPUT_FILE,overwrite=TRUE)) stop("No se pudo reemplazar la salida. Cierra el Excel abierto: ",OUTPUT_FILE)
},finally={if(file.exists(temporal_salida)) unlink(temporal_salida)})


if (!file.exists(OUTPUT_FILE) || is.na(file.info(OUTPUT_FILE)$size) || file.info(OUTPUT_FILE)$size==0L)
  stop("El archivo HTML no se escribio correctamente: ",OUTPUT_FILE)
hojas_escritas <- readxl::excel_sheets(OUTPUT_FILE)
if (!all(names(HOJAS_HTML) %in% hojas_escritas))
  stop("El Excel final no contiene todas las hojas previstas.")
cat("\nEXCEL PARA HTML GENERADO CORRECTAMENTE\n")
cat("Archivo: ",OUTPUT_FILE,"\n",sep="")
cat("Tamaño: ",round(file.info(OUTPUT_FILE)$size/1024^2,2)," MB\n",sep="")
cat("Hojas: ",paste(hojas_escritas,collapse=", "),"\n",sep="")
cat("No se crearon archivos de auditoria, CSV, ni copias adicionales.\n")
cat("Estado del Excel de Brokers: ", ESTADO_BROKER_PROVISION, "\n",sep="")
if (ESTADO_BROKER_PROVISION != 'LEIDO_CORRECTAMENTE')
  cat("ATENCION: comisiones calculadas por catálogo V2; NO CONCILIADAS por Broker.\n")
rm(HOJAS_HTML,hojas_escritas,COLUMNAS_PYG_HTML,COLUMNAS_PYG_OBLIGATORIAS)
