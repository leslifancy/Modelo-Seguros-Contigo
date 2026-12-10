library(readxl)
library(dplyr)
library(stringr)
library(writexl)
library(arrow)

# =====================================================================
# UNIVERSO DE POLIZAS PRIORI - CORTE 30/11/2026
# ---------------------------------------------------------------------
# Fuente del universo: OperativoVigentesDiariosRs de noviembre (polizas
#   vigentes al corte). El "No. Doc." de 17 digitos se decodifica asi:
#   0000 | SS | RR | PPPPPPPPPP  ->  SUCURSAL = SS, RAMO = RR, POLIZA = P
#   (misma logica que el universo de octubre; solo cambian corte y rutas).
# Cedula: se toma del parquet de produccion de noviembre (CODIGO_ASEGURADO,
#   ramo VIN, productos PRIORI) y se contrasta con el ID del operativo.
# =====================================================================

CUTOFF_DATE <- as.Date("2026-11-30")

# 1. CARPETA PRIORI NOVIEMBRE
# "\u00d1" = letra enie, para que la ruta funcione con cualquier codificacion del script.
onedrive <- "C:/Users/lmarino/OneDrive - SEGUROS DEL PICHINCHA S.A"
carpeta <- file.path(onedrive, "PROYECTOS LESLY MARI\u00d1O",
                     "Proyecto Siniestros VCO Actuarial", "PRIORI PYG NOVIEMBRE")
if (!dir.exists(carpeta)) stop("No se encontro la carpeta: ", carpeta)

# Universo de octubre para el control de altas/bajas: se busca en la misma
# estructura nueva y, si no esta, en la ruta usada en octubre (Documentos).
carpetas_oct <- c(
  sub("NOVIEMBRE$", "OCTUBRE", carpeta),
  file.path(onedrive, "Documentos", "Proyecto Siniestros VCO Actuarial", "PRIORI PYG OCTUBRE")
)
rutas_univ_oct <- file.path(carpetas_oct, "UNIVERSO_POLIZAS_VIGENTES_PRIORI.xlsx")
ruta_univ_oct <- rutas_univ_oct[file.exists(rutas_univ_oct)][1]

# 2. ARCHIVOS
# El operativo se descarga con nombres variables ("... (9).xlsx"): se toma el
# unico OperativoVigentesDiariosRs*.xlsx de la carpeta; su fecha de corte (C4)
# se valida mas abajo contra CUTOFF_DATE.
operativos <- list.files(carpeta, pattern = "^OperativoVigentesDiariosRs.*\\.xlsx$",
                         full.names = TRUE)
operativos <- operativos[!startsWith(basename(operativos), "~$")]
if (length(operativos) != 1L)
  stop("Se esperaba un solo OperativoVigentesDiariosRs*.xlsx en ", carpeta,
       "; se encontraron ", length(operativos), ": ",
       paste(basename(operativos), collapse = ", "))
ruta_operativo <- operativos
ruta_primas    <- file.path(carpeta, "primas_sdp_2026_nov.parquet")

for (f in c(ruta_operativo, ruta_primas)) {
  if (!file.exists(f)) stop("No se encontro: ", f)
}
cat("Operativo usado: ", basename(ruta_operativo), "\n", sep = "")

# 3. FUNCIONES
normalizar_poliza <- function(x) {
  x <- trimws(as.character(x))
  x <- sub("^0+(?=[0-9])", "", x, perl = TRUE)
  x[is.na(x) | x == ""] <- NA_character_
  x
}
normalizar_cedula <- function(x) {
  x <- gsub("[^0-9A-Za-z]", "", trimws(as.character(x)))
  # Cedulas/RUC numericos que perdieron el cero inicial (9 o 12 digitos)
  x <- if_else(str_detect(x, "^[0-9]{9}$|^[0-9]{12}$"), paste0("0", x), x)
  x[is.na(x) | x == ""] <- NA_character_
  x
}
normalize_name <- function(x) {
  z <- toupper(iconv(as.character(x), from = "", to = "ASCII//TRANSLIT"))
  str_squish(str_replace_all(z, "[^A-Z0-9]+", " "))
}
sucursal_texto_a_cod <- function(x) case_when(
  x == "MTRZ" ~ "01", x == "GYE" ~ "02", x == "CUE" ~ "03", x == "PVO" ~ "04",
  TRUE ~ NA_character_
)

# 4. UNIVERSO DESDE EL OPERATIVO DE VIGENTES
# Encabezado en la fila 5; la celda C4 trae la fecha de corte.
fecha_corte_raw <- read_excel(ruta_operativo, range = "C4", col_names = FALSE,
                              col_types = "numeric")[[1]]
fecha_corte_op <- as.Date(fecha_corte_raw, origin = "1899-12-30")
if (is.na(fecha_corte_op) || fecha_corte_op != CUTOFF_DATE)
  stop("La fecha de corte del operativo (", fecha_corte_op, ") no es ", CUTOFF_DATE)

operativo <- read_excel(ruta_operativo, skip = 4, col_types = "text") %>%
  filter(!is.na(`No. Doc.`)) %>%
  transmute(
    NO_DOC = trimws(`No. Doc.`),
    SUCURSAL = substr(NO_DOC, 4, 5),
    RAMO = substr(NO_DOC, 6, 7),
    POLIZA_KEY = normalizar_poliza(substr(NO_DOC, 8, 17)),
    CEDULA_OPERATIVO = normalizar_cedula(ID),
    TITULAR = Titular,
    PRODUCTO_OPERATIVO = Producto,
    ESTADO_INV = `Estado Inv.`
  )

doc_invalido <- operativo %>%
  filter(nchar(NO_DOC) != 17 | !str_detect(NO_DOC, "^[0-9]{17}$") |
           !SUCURSAL %in% c("01", "02", "03", "04"))
if (nrow(doc_invalido))
  stop("Hay ", nrow(doc_invalido), " No. Doc. con formato inesperado; revisar doc_invalido.")

universo <- operativo %>%
  filter(RAMO == "20", ESTADO_INV == "V", !is.na(POLIZA_KEY)) %>%
  distinct()

if (anyDuplicated(universo[c("SUCURSAL", "RAMO", "POLIZA_KEY")]))
  stop("Polizas duplicadas en el operativo de vigentes.")

# 5. CEDULAS DESDE EL PARQUET DE OCTUBRE (ramo VIN, productos PRIORI)
vin <- open_dataset(ruta_primas) %>%
  filter(SEGURO == "VIN") %>%
  select(SUCURSAL, POLIZA, CODIGO_ASEGURADO, PRODUCTO, FECHA_EMISION) %>%
  collect()

if (max(vin$FECHA_EMISION, na.rm = TRUE) < as.Date("2026-11-01"))
  stop("El parquet no contiene movimientos de noviembre 2026.")

mapa <- vin %>%
  mutate(
    SUCURSAL = sucursal_texto_a_cod(SUCURSAL),
    RAMO = "20",
    POLIZA_KEY = normalizar_poliza(POLIZA),
    CEDULA = normalizar_cedula(CODIGO_ASEGURADO),
    NOM = normalize_name(PRODUCTO),
    ES_PRIORI_NOMBRE = str_detect(NOM, "(^| )PRIORI( |$)") |
      str_detect(NOM, "^(00208 |00209 |00210 )?PLAN VIDA Y AHORRO SDP (30|60|90)$") |
      NOM %in% c("AHORRO PREV", "COLABORADORES30")
  ) %>%
  semi_join(universo, by = c("SUCURSAL", "RAMO", "POLIZA_KEY"))

# Se prioriza el producto PRIORI; si una poliza solo aparece con otro nombre
# se conserva igual, pero queda marcada en el control.
mapa_cedula <- mapa %>%
  group_by(SUCURSAL, RAMO, POLIZA_KEY) %>%
  mutate(TIENE_PRIORI = any(ES_PRIORI_NOMBRE)) %>%
  filter(ES_PRIORI_NOMBRE | !TIENE_PRIORI) %>%
  group_by(SUCURSAL, RAMO, POLIZA_KEY, CEDULA) %>%
  summarise(ULT_MOV = max(FECHA_EMISION, na.rm = TRUE),
            PRODUCTO_PARQUET = last(PRODUCTO, order_by = FECHA_EMISION),
            SOLO_NOMBRE_NO_PRIORI = !first(TIENE_PRIORI), .groups = "drop")

# 6. CRUCE
detalle <- universo %>%
  left_join(mapa_cedula, by = c("SUCURSAL", "RAMO", "POLIZA_KEY")) %>%
  mutate(
    ESTADO_CEDULA = case_when(
      is.na(CEDULA) ~ "SIN_MOVIMIENTO_EN_PARQUET",
      CEDULA == CEDULA_OPERATIVO ~ "OK",
      TRUE ~ "CEDULA_DISTINTA_OPERATIVO"
    )
  )

polizas_vigentes <- detalle %>%
  transmute(
    POLIZA = POLIZA_KEY,
    SUCURSAL,
    RAMO,
    # Si el parquet no tiene la poliza, se usa la cedula del operativo.
    CEDULA = coalesce(CEDULA, CEDULA_OPERATIVO)
  ) %>%
  distinct() %>%
  arrange(SUCURSAL, as.numeric(POLIZA), CEDULA)

# Insumo con la misma estructura que POLIZAS ARCHIVO LIMPIO.xlsx de octubre
# (SUCURSAL | RAMO | POLIZA) para el script principal del PyG de noviembre.
polizas_archivo_limpio <- universo %>%
  transmute(SUCURSAL = as.character(as.integer(SUCURSAL)), RAMO, POLIZA = POLIZA_KEY) %>%
  arrange(as.integer(SUCURSAL), as.numeric(POLIZA))

# 7. CONTROLES VS OCTUBRE
control_oct <- tibble(MOVIMIENTO = character())
if (!is.na(ruta_univ_oct)) {
  cat("Universo de octubre para control: ", ruta_univ_oct, "\n", sep = "")
  oct <- read_excel(ruta_univ_oct, sheet = "POLIZAS_VIGENTES", col_types = "text") %>%
    transmute(SUCURSAL = str_pad(trimws(SUCURSAL), 2, pad = "0"),
              RAMO = str_pad(trimws(RAMO), 2, pad = "0"),
              POLIZA = normalizar_poliza(POLIZA), CEDULA_OCT = trimws(CEDULA)) %>%
    distinct(SUCURSAL, RAMO, POLIZA, .keep_all = TRUE)
  nov <- polizas_vigentes %>% distinct(SUCURSAL, RAMO, POLIZA, .keep_all = TRUE)
  control_oct <- full_join(
    nov %>% mutate(EN_NOV = TRUE),
    oct %>% mutate(EN_OCT = TRUE),
    by = c("SUCURSAL", "RAMO", "POLIZA")
  ) %>%
    mutate(
      MOVIMIENTO = case_when(
        coalesce(EN_NOV, FALSE) & coalesce(EN_OCT, FALSE) ~ "SE_MANTIENE",
        coalesce(EN_NOV, FALSE) ~ "NUEVA_EN_NOVIEMBRE",
        TRUE ~ "SALE_EN_NOVIEMBRE"
      )
    ) %>%
    filter(MOVIMIENTO != "SE_MANTIENE") %>%
    select(MOVIMIENTO, SUCURSAL, RAMO, POLIZA, CEDULA_NOV = CEDULA, CEDULA_OCT) %>%
    arrange(MOVIMIENTO, SUCURSAL, as.numeric(POLIZA))
} else {
  warning("No se encontro el universo de octubre en: ",
          paste(rutas_univ_oct, collapse = " | "),
          ". El control de altas/bajas queda vacio.")
}

control_cedulas <- detalle %>%
  filter(ESTADO_CEDULA != "OK" | coalesce(SOLO_NOMBRE_NO_PRIORI, FALSE)) %>%
  select(ESTADO_CEDULA, SUCURSAL, RAMO, POLIZA = POLIZA_KEY, CEDULA_PARQUET = CEDULA,
         CEDULA_OPERATIVO, TITULAR, PRODUCTO_OPERATIVO, PRODUCTO_PARQUET,
         SOLO_NOMBRE_NO_PRIORI, ULT_MOV)

resumen <- tibble(
  INDICADOR = c("Fecha de corte operativo", "Polizas unicas", "Cedulas unicas",
                "Registros sin cedula", "Polizas con mas de una cedula",
                "Polizas sin movimiento en parquet", "Polizas con cedula distinta al operativo",
                "Nuevas vs octubre", "Salen vs octubre"),
  VALOR = c(
    format(fecha_corte_op),
    n_distinct(paste(polizas_vigentes$SUCURSAL, polizas_vigentes$RAMO, polizas_vigentes$POLIZA)),
    n_distinct(polizas_vigentes$CEDULA, na.rm = TRUE),
    sum(is.na(polizas_vigentes$CEDULA) | polizas_vigentes$CEDULA == ""),
    sum(table(paste(polizas_vigentes$SUCURSAL, polizas_vigentes$POLIZA)) > 1),
    sum(detalle$ESTADO_CEDULA == "SIN_MOVIMIENTO_EN_PARQUET"),
    n_distinct(paste(detalle$SUCURSAL, detalle$POLIZA_KEY)[detalle$ESTADO_CEDULA == "CEDULA_DISTINTA_OPERATIVO"]),
    if (is.na(ruta_univ_oct)) NA else sum(control_oct$MOVIMIENTO == "NUEVA_EN_NOVIEMBRE"),
    if (is.na(ruta_univ_oct)) NA else sum(control_oct$MOVIMIENTO == "SALE_EN_NOVIEMBRE")
  ) %>% as.character()
)

# 8. EXPORTAR
ruta_salida <- file.path(carpeta, "UNIVERSO_POLIZAS_VIGENTES_PRIORI.xlsx")
write_xlsx(
  list(
    POLIZAS_VIGENTES = polizas_vigentes,
    RESUMEN = resumen,
    CONTROL_VS_OCTUBRE = control_oct,
    CONTROL_CEDULAS = control_cedulas
  ),
  path = ruta_salida
)

ruta_limpio <- file.path(carpeta, "POLIZAS ARCHIVO LIMPIO.xlsx")
write_xlsx(list(Hoja1 = polizas_archivo_limpio), path = ruta_limpio)

# 9. CONTROLES EN CONSOLA
cat("\n", paste(resumen$INDICADOR, resumen$VALOR, sep = ": "), sep = "\n")
cat("\nArchivos exportados en:\n", ruta_salida, "\n", ruta_limpio, "\n")

if (interactive()) View(polizas_vigentes)
