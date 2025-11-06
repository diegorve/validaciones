# --------------- Validación de tabla_02 oferta académica -----------------------

## Datos de forma 

## Librerias necesarias -----

library(openxlsx)
library(readxl)
library(dplyr)
library(tidyr)
library(stringr)

## Lectura de bases ----

tabla <- read.xlsx("C:/Users/User/Downloads/Tabla 02. Oferta Academica.xlsx")
tabla_expandida <- read_excel("C:/Users/User/Downloads/Lista_Información_Oferta_Académica.xls",
                             range="A3:T1169")

# Detección de duplicados y NA ------------------------------------------

## Duplicados --------
duplicados_tabla <- tabla %>%
  count(CÓDIGO.CARRERA) %>%
  filter(n > 1)

duplicados_expandida <- tabla_expandida %>%
  count(`Código carrera`) %>%
  filter(n > 1)

# Número total de duplicados
n_duplicados_tabla <- nrow(duplicados_tabla)
n_duplicados_expandida <- nrow(duplicados_expandida)

cat("Número de duplicados en tabla:", n_duplicados_tabla, "\n")
cat("Número de duplicados en tabla_expandida:", n_duplicados_expandida, "\n")

print(duplicados_expandida,n=89)

## NAs --------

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

na_tabla <- contar_na_por_columna(tabla)
na_expandida <- contar_na_por_columna(tabla_expandida)

# Cruce de tablas con la variable codigo ------------------------------------

# Limpieza previa de columnas

tabla$CÓDIGO.CARRERA <- trimws(toupper(as.character(tabla$CÓDIGO.CARRERA)))
tabla_expandida$`Código carrera` <- trimws(toupper(as.character(tabla_expandida$`Código carrera`)))

# Agregamos las filas reales

tabla$fila_excel <- seq_len(nrow(tabla)) + 1     # empieza en fila 2
tabla_expandida$fila_excel <- seq_len(nrow(tabla_expandida)) + 3   # empieza en fila 4


# Cruzamos información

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


# Resultado
resultado_final <- resultado_final[order(resultado_final$origen, resultado_final$fila_excel), ]

n_distintos <- nrow(resultado_final)
cat("Total de códigos diferentes:", n_distintos, "\n")
cat("De tabla:", sum(resultado_final$origen == "tabla"), "\n")
cat("De tabla_expandida:", sum(resultado_final$origen == "tabla_expandida"), "\n")


  # Consistencia de datos --------------------------------------------------

# 1. Normalizador

normalizar <- function(x) {
  x <- as.character(x)
  x <- toupper(x)
  x <- str_replace_all(x, "[_]", " ")
  str_squish(str_trim(x))
}

# 2. Copias originales
tabla_raw <- tabla
tabla_expandida_raw <- tabla_expandida

# 3. Normalización

tabla_norm <- tabla_raw %>%
  mutate(
    codigo = normalizar(CÓDIGO.CARRERA),
    nombre = normalizar(`NOMBRE.CARRERA./.PROGRAMA`),
    modalidad = normalizar(MODALIDAD),  
    nivel = normalizar(`NIVEL.FORMACIÓN`),
    ciudad = normalizar(`CIUDAD.CARRERA`),
    estado = normalizar(`OBSERVACIÓN`)
  ) %>%
  distinct(codigo, .keep_all = TRUE)

tabla_expandida_norm <- tabla_expandida_raw %>%
  mutate(
    codigo = normalizar(`Código carrera`),
    nombre = normalizar(`Nombre carrera`),
    modalidad = gsub(" ", "", normalizar(Modalidad)),  
    nivel = normalizar(Nivel),
    ciudad = normalizar(Ciudad),
    estado = normalizar(Estado)
  ) %>%
  distinct(codigo, .keep_all = TRUE)


# 4. Cruce ORIGINAL (sin normalizar)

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
    by = "codigo"
  )

# 5. Cruce NORMALIZADO

cruce_norm <- tabla_norm %>%
  select(codigo, nombre_norm = nombre, modalidad_norm = modalidad,
         nivel_norm = nivel, ciudad_norm = ciudad, estado_norm = estado) %>%
  inner_join(
    tabla_expandida_norm %>%
      select(codigo, nombre_exp_norm = nombre, modalidad_exp_norm = modalidad,
             nivel_exp_norm = nivel, ciudad_exp_norm = ciudad, estado_exp_norm = estado),
    by = "codigo"
  )


# 6. Unión y comparaciones

reporte <- original_cruce %>%
  left_join(cruce_norm, by = "codigo") %>%
  mutate(
    # Antes de normalizar 
    nombre_match_raw = str_squish(toupper(nombre_raw)) == str_squish(toupper(nombre_exp_raw)),
    modalidad_match_raw = str_squish(toupper(modalidad_raw)) == str_squish(toupper(modalidad_exp_raw)),
    nivel_match_raw = str_squish(toupper(nivel_raw)) == str_squish(toupper(nivel_exp_raw)),
    ciudad_match_raw = str_squish(toupper(ciudad_raw)) == str_squish(toupper(ciudad_exp_raw)),
    estado_match_raw = str_squish(toupper(estado_raw)) == str_squish(toupper(estado_exp_raw)),
    
    # Después de normalizar 
    nombre_match = nombre_norm == nombre_exp_norm,
    modalidad_match = modalidad_norm == modalidad_exp_norm,
    nivel_match = nivel_norm == nivel_exp_norm,
    ciudad_match = ciudad_norm == ciudad_exp_norm,
    estado_match = estado_norm == estado_exp_norm
  )


# 7. Reportes

corregidos_por_normalizacion <- reporte %>%
  filter(
    (!nombre_match_raw & nombre_match) |
      (!modalidad_match_raw & modalidad_match) |
      (!nivel_match_raw & nivel_match) |
      (!ciudad_match_raw & ciudad_match) |
      (!estado_match_raw & estado_match)
  )

aun_diferentes <- reporte %>%
  filter(
    !nombre_match | !modalidad_match | !nivel_match | !ciudad_match | !estado_match
  ) %>%
  rowwise() %>%
  mutate(
    variables_diferentes = paste(
      c(
        if (!nombre_match) "NOMBRE.CARRERA",
        if (!modalidad_match) "MODALIDAD",
        if (!nivel_match) "NIVEL.FORMACIÓN",
        if (!ciudad_match) "CIUDAD.CARRERA",
        if (!estado_match) "OBSERVACIÓN"
      ),
      collapse = ", "
    )
  ) %>%
  ungroup()

# Mejora de la vision de resultados ---------------------------

comparacion_intercalada <- bind_rows(
  aun_diferentes %>%
    transmute(
      codigo = codigo,
      nombre = nombre_norm,
      modalidad = modalidad_norm,
      nivel = nivel_norm,
      ciudad = ciudad_norm,
      estado = estado_norm,
      variables_diferentes,
      origen = "tabla"
    ),
  aun_diferentes %>%
    transmute(
      codigo = codigo,
      nombre = nombre_exp_norm,
      modalidad = modalidad_exp_norm,
      nivel = nivel_exp_norm,
      ciudad = ciudad_exp_norm,
      estado = estado_exp_norm,
      variables_diferentes,
      origen = "tabla_expandida"
    )
) %>%
  distinct() %>%
  arrange(codigo, origen)

# Comparación intercalada para registros iguales ---------------------------

iguales <- reporte %>%
  filter(
    nombre_match & modalidad_match & nivel_match & ciudad_match & estado_match
  )

comparacion_intercalada_iguales <- bind_rows(
  iguales %>%
    transmute(
      codigo = codigo,
      nombre = nombre_norm,
      modalidad = modalidad_norm,
      nivel = nivel_norm,
      ciudad = ciudad_norm,
      estado = estado_norm,
      variables_iguales = "TODAS IGUALES",
      origen = "tabla"
    ),
  iguales %>%
    transmute(
      codigo = codigo,
      nombre = nombre_exp_norm,
      modalidad = modalidad_exp_norm,
      nivel = nivel_exp_norm,
      ciudad = ciudad_exp_norm,
      estado = estado_exp_norm,
      variables_iguales = "TODAS IGUALES",
      origen = "tabla_expandida"
    )
) %>%
  distinct() %>%
  arrange(codigo, origen)


# Resultados --------------------------------------------------------

cat("Registros comparados:", nrow(reporte), "\n")
cat("Registros iguales:",nrow(comparacion_intercalada_iguales), "\n")
cat("Corregidos por normalización:", nrow(corregidos_por_normalizacion), "\n")
cat("Aún diferentes:", nrow(aun_diferentes), "\n")


# Crear un workbook nuevo
wb <- createWorkbook()

# Agregar hoja al workbook existente
addWorksheet(wb, "Comparación intercalada iguales")
writeData(wb, "Comparación intercalada iguales", comparacion_intercalada_iguales)


# Agregar hoja para los que se corrigieron por normalización
addWorksheet(wb, "Corregidos por normalización")
writeData(wb, "Corregidos por normalización", corregidos_por_normalizacion)

# Agregar hoja para los que siguen diferentes
addWorksheet(wb, "Aún diferentes")
writeData(wb, "Aún diferentes", aun_diferentes)

addWorksheet(wb, "Comparación intercalada")
writeData(wb, "Comparación intercalada", comparacion_intercalada)

# Guardar el archivo
saveWorkbook(wb, "reporte_comparacion_carreras_04.xlsx", overwrite = TRUE)

