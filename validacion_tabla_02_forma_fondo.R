# --------------- Validación de tabla_02 oferta académica -----------------------

## Datos de fondo 

## Librerias necesarias -----

library(openxlsx)
library(readxl)
library(dplyr)
library(tidyr)
library(stringr)
library(stringi)

## Lectura de bases ----

tabla <- read.xlsx("C:/Users/User/Downloads/Tabla 02. Oferta Academica.xlsx")
tabla_expandida <- read_excel("C:/Users/User/Downloads/Lista_Información_Oferta_Académica.xls",
                              range="A3:T1169")

# Analisis de tablas --------------------------------

## Duplicados --------

## Duplicados exactos en tabla 
duplicados_tabla_log <- duplicated(tabla) | duplicated(tabla, fromLast = TRUE)
tabla_duplicados <- tabla[duplicados_tabla_log, ]


## Duplicados exactos en tabla_expandida
duplicados_expandida_log <- duplicated(tabla_expandida) | duplicated(tabla_expandida, fromLast = TRUE)
tabla_expandida_duplicados <- tabla_expandida[duplicados_expandida_log, ]

# Mostrar conteos
cat("Duplicados exactos en tabla:", nrow(tabla_duplicados), "\n")
cat("Duplicados exactos en tabla_expandida:", nrow(tabla_expandida_duplicados), "\n")


tabla_duplicados_conteo <- tabla %>%
  group_by(across(everything())) %>%
  tally(name = "veces") %>%
  filter(veces > 1) %>%
  arrange(desc(veces))

print(paste(tabla_duplicados_conteo$CÓDIGO.CARRERA,
            tabla_duplicados_conteo$veces,
            sep = " / "))


tabla_expandida_duplicados_conteo <- tabla_expandida %>%
  group_by(across(everything())) %>%
  tally(name = "veces") %>%
  filter(veces > 1) %>%
  arrange(desc(veces))


print(paste(tabla_expandida_duplicados_conteo$`Código carrera`,
            tabla_expandida_duplicados_conteo$veces,
            sep = " / "))


## NAs ---------------

contar_na_por_columna <- function(df) {
  na_report <- sapply(names(df), function(col) {
    sum(
      is.na(df[[col]]) |
        trimws(df[[col]]) == "" |
        tolower(trimws(as.character(df[[col]]))) %in% c("na", "n/a", "null", "--")
    )
  })
  
  # Convertir a data.frame ordenado por cantidad de NA
  na_report_df <- data.frame(
    variable = names(na_report),
    na_total = as.integer(na_report)
  ) |>
    dplyr::arrange(desc(na_total))
  
  return(na_report_df)
}

contar_na_por_columna(tabla)
contar_na_por_columna(tabla_expandida)

# Cruce de tablas con la variable codigo ------------------------------------

# Limpieza previa de columnas

tabla$CÓDIGO.CARRERA <- trimws(toupper(as.character(tabla$CÓDIGO.CARRERA)))
tabla_expandida$`Código carrera` <- trimws(toupper(as.character(tabla_expandida$`Código carrera`)))

# Agregamos las filas reales

tabla$fila_excel <- seq_len(nrow(tabla)) + 1     # empieza en fila 2
tabla_expandida$fila_excel <- seq_len(nrow(tabla_expandida)) + 3   # empieza en fila 4


# Registros que solo están en tabla 

no_en_expandida <- tabla %>%
  filter(!CÓDIGO.CARRERA %in% tabla_expandida$`Código carrera`) %>%
  transmute(codigo = CÓDIGO.CARRERA,
            fila_excel,
            origen = "tabla")

registro_no_en_expandida <- tabla %>%
  filter(CÓDIGO.CARRERA %in% no_en_expandida$codigo)

# Registros que solo están en tabla_expandida

no_en_tabla <- tabla_expandida %>%
  filter(!`Código carrera` %in% tabla$CÓDIGO.CARRERA) %>%
  transmute(codigo = `Código carrera`,
            fila_excel,
            origen = "tabla_expandida")

registro_no_en_tabla <- tabla_expandida %>%
  filter(`Código carrera` %in% no_en_tabla$codigo)


# Unimos los resultados

resultado_final <- bind_rows(no_en_expandida, no_en_tabla)


frecuencia_tabla <- registro_no_en_expandida %>%
  count(`NOMBRE.CARRERA./.PROGRAMA`, name = "frecuencia") %>%
  arrange(desc(frecuencia))

frecuencia_expandida <- registro_no_en_tabla %>%
  count(`Nombre carrera`, name = "frecuencia") %>%
  arrange(desc(frecuencia))



# Consistencia de datos --------------------------------------------------

# 1. Copias originales
tabla_raw <- tabla
tabla_expandida_raw <- tabla_expandida

# 2. Cruce ORIGINAL
original_cruce <- tabla_raw %>%
  select(
    codigo = CÓDIGO.CARRERA,
    nombre_raw = `NOMBRE.CARRERA./.PROGRAMA`,
    modalidad_raw = MODALIDAD,
    nivel_raw = `NIVEL.FORMACIÓN`,
    ciudad_raw = `CIUDAD.CARRERA`,
    estado_raw = `OBSERVACIÓN`
  ) %>%
  inner_join(
    tabla_expandida_raw %>%
      select(
        codigo = `Código carrera`,
        nombre_exp_raw = `Nombre carrera`,
        modalidad_exp_raw = Modalidad,
        nivel_exp_raw = Nivel,
        ciudad_exp_raw = Ciudad,
        estado_exp_raw = Estado
      ),
    by = "codigo",
    relationship = "many-to-many"
  )


# # Los registros se duplican en el inner_join
# porque el código de carrera no es único en ninguna de las dos tablas; 
# cuando un mismo código aparece varias veces en una o ambas, el join genera 
# todas las combinaciones posibles entre esas filas (relación many-to-many). 
# Así, un código con dos filas en una tabla y tres en la otra produce seis 
# coincidencias, lo que infla el total de registros sin que existan errores 
# reales en los datos.


# Ver cuántos registros únicos hay considerando todas las columnas del cruce
original_cruce <- original_cruce %>%
  distinct()   # quita filas idénticas (mismo código + mismo resto de columnas)


# 3. Comparación literal (esto crea 'reporte')
reporte <- original_cruce %>%
  mutate(
    nombre_match_raw = str_squish(toupper(nombre_raw)) == str_squish(toupper(nombre_exp_raw)),
    modalidad_match_raw = str_squish(toupper(modalidad_raw)) == str_squish(toupper(modalidad_exp_raw)),
    nivel_match_raw = str_squish(toupper(nivel_raw)) == str_squish(toupper(nivel_exp_raw)),
    ciudad_match_raw = str_squish(toupper(ciudad_raw)) == str_squish(toupper(ciudad_exp_raw)),
    estado_match_raw = str_squish(toupper(estado_raw)) == str_squish(toupper(estado_exp_raw))
  )

# 4. Reporte de errores de forma
errores_forma <- reporte %>%
  filter(
    !nombre_match_raw | !modalidad_match_raw | !nivel_match_raw | !ciudad_match_raw | !estado_match_raw
  ) %>%
  rowwise() %>%
  mutate(
    variable_conflicto_forma = paste(
      c(
        if(!nombre_match_raw) "NOMBRE",
        if(!modalidad_match_raw) "MODALIDAD",
        if(!nivel_match_raw) "NIVEL",
        if(!ciudad_match_raw) "CIUDAD",
        if(!estado_match_raw) "ESTADO"
      ),
      collapse = ", "
    )
  ) %>%
  ungroup() %>%
  transmute(
    codigo,
    nombre_tabla = nombre_raw,
    nombre_expandida = nombre_exp_raw,
    modalidad_tabla = modalidad_raw,
    modalidad_expandida = modalidad_exp_raw,
    nivel_tabla = nivel_raw,
    nivel_expandida = nivel_exp_raw,
    ciudad_tabla = ciudad_raw,
    ciudad_expandida = ciudad_exp_raw,
    estado_tabla = estado_raw,
    estado_expandida = estado_exp_raw,
    variable_conflicto_forma
  )


# Validación registros coincidentes / normalizacion ---------------

normalizar_bien <- function(x){
  x <- as.character(x)
  x <- toupper(x)
  
  # Saca tildes
  x <- stringi::stri_trans_general(x, "Latin-ASCII")
  
  # Reemplaza "_" y "-" por espacio
  x <- str_replace_all(x, "[-_]", " ")
  
  # Limpia espacios
  x <- str_squish(str_trim(x))
  
  # -------------------------------------------------------
  # REDUCCIÓN SEMÁNTICA (SOLO LO QUE PEDISTE, NO MÁS)
  # -------------------------------------------------------
  x <- str_replace(x, "^MAESTRIA DE\\s+", "")          # Quita "MAESTRIA DE ..."
  x <- str_replace(x, "^MAESTRIA EN\\s+", "")
  x <- str_replace(x, "^ESPECIALIZACION EN\\s+", "")   # Quita "ESPECIALIZACION EN ..."
  
  # Limpieza extra si queda espacio doble accidental
  x <- str_squish(x)
  
  # -------------------------------------------------------
  # EQUIVALENCIAS SEMÁNTICAS
  # -------------------------------------------------------
  
  # QUITO
  x <- ifelse(x %in% c("DISTRITO METROPOLITANO DE QUITO", "QUITO"), "QUITO", x)
  
  # SEMIPRESENCIAL
  x <- ifelse(x %in% c("SEMIPRESENCIAL", "SEMI PRESENCIAL", "SEMI-PRESENCIAL"), "SEMIPRESENCIAL", x)
  
  # NO VIGENTE
  x <- ifelse(grepl("NO\\s*VIGENTE", x, ignore.case = TRUE), "NO VIGENTE", x)
  
  return(x)
}


tabla_norm_bien <- tabla_raw %>%
  mutate(
    codigo = normalizar_bien(CÓDIGO.CARRERA),
    nombre_tab = normalizar_bien(`NOMBRE.CARRERA./.PROGRAMA`),
    modalidad_tab = normalizar_bien(MODALIDAD),
    nivel_tab = normalizar_bien(`NIVEL.FORMACIÓN`),
    ciudad_tab = normalizar_bien(`CIUDAD.CARRERA`),
    estado_tab = normalizar_bien(`OBSERVACIÓN`)
  ) %>%
  distinct(codigo, nombre_tab, modalidad_tab, nivel_tab, ciudad_tab, estado_tab, .keep_all = TRUE)

tabla_expandida_norm_bien <- tabla_expandida_raw %>%
  mutate(
    codigo = normalizar_bien(`Código carrera`),
    nombre_exp = normalizar_bien(`Nombre carrera`),
    modalidad_exp = normalizar_bien(Modalidad),
    nivel_exp = normalizar_bien(Nivel),
    ciudad_exp = normalizar_bien(Ciudad),
    estado_exp = normalizar_bien(Estado)
  ) %>%
  distinct(codigo, nombre_exp, modalidad_exp, nivel_exp, ciudad_exp, estado_exp, .keep_all = TRUE)



cruce_norm_bien <- tabla_norm_bien %>%
  inner_join(
    tabla_expandida_norm_bien,
    by = "codigo",
    relationship = "many-to-many"
  ) %>%
  mutate(
    nombre_match_bien = nombre_tab == nombre_exp,
    modalidad_match_bien = modalidad_tab == modalidad_exp,
    nivel_match_bien = nivel_tab == nivel_exp,
    ciudad_match_bien = ciudad_tab == ciudad_exp,
    estado_match_bien = estado_tab == estado_exp
  )


errores_fondo <- cruce_norm_bien %>%
  filter(
    !nombre_match_bien | !modalidad_match_bien | !nivel_match_bien | 
      !ciudad_match_bien | !estado_match_bien
  ) %>%
  rowwise() %>%    # ← ESTA LÍNEA SALVA VIDAS Y MATRIMONIOS
  mutate(
    variable_conflicto_fondo = paste(
      c(
        if(!nombre_match_bien) "NOMBRE",
        if(!modalidad_match_bien) "MODALIDAD",
        if(!nivel_match_bien) "NIVEL",
        if(!ciudad_match_bien) "CIUDAD",
        if(!estado_match_bien) "ESTADO"
      ),
      collapse = ", "
    )
  ) %>%
  ungroup() %>%    # ← Y esta evita daños colaterales después
  transmute(
    codigo,
    nombre_tabla = nombre_tab,
    nombre_expandida = nombre_exp,
    modalidad_tabla = modalidad_tab,
    modalidad_expandida = modalidad_exp,
    nivel_tabla = nivel_tab,
    nivel_expandida = nivel_exp,
    ciudad_tabla = ciudad_tab,
    ciudad_expandida = ciudad_exp,
    estado_tabla = estado_tab,
    estado_expandida = estado_exp,
    variable_conflicto_fondo
  )



coincidentes_final <- cruce_norm_bien %>%
  filter(
    nombre_match_bien &
      modalidad_match_bien &
      nivel_match_bien &
      ciudad_match_bien &
      estado_match_bien
  ) %>%
  transmute(
    codigo,
    nombre = nombre_tab,
    modalidad = modalidad_tab,
    nivel = nivel_tab,
    ciudad = ciudad_tab,
    estado = estado_tab
  )



# Resultados --------------------------------------------------------

cat("Registros que solo están en tabla:", nrow(registro_no_en_expandida), "\n")
cat("Registros que solo están en tabla_exp:", nrow(registro_no_en_tabla), "\n")
cat("Registros comparados:", nrow(original_cruce), "\n")
cat("Registros iguales:",nrow(coincidentes_final), "\n")
cat("No coincidentes (tipo forma):", nrow(errores_forma), "\n")
cat("No coincidentes (tipo fondo):", nrow(errores_fondo), "\n")

wb <- createWorkbook()

addWorksheet(wb, "Coincidentes")
writeData(wb, "Coincidentes", coincidentes_final)

addWorksheet(wb, "Solo en tabla")
writeData(wb,"Solo en tabla",registro_no_en_expandida)

addWorksheet(wb, "Solo en tabla_exp")
writeData(wb,"Solo en tabla_exp",registro_no_en_tabla)

addWorksheet(wb, "Errores de forma")
writeData(wb, "Errores de forma", errores_forma)

addWorksheet(wb, "Errores de fondo")
writeData(wb, "Errores de fondo", errores_fondo)

saveWorkbook(wb, "Consistencia_tabla02_final.xlsx", overwrite = TRUE)

