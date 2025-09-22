rm(list = ls())

install.packages("here")
install.packages("haven")
install.packages("openxlsx")
install.packages("DataExplorer")
install.packages("janitor")

# Librerias
library(here)        # Para encontrar la raíz del proyecto
library(haven)       # Leer archivos .sav
library(openxlsx)    # Guardar en Excel
library(readxl)      # Leer Excel
library(dplyr)       # Manipulación de datos
library(tidyr)       # Limpieza
library(ggplot2)     # Visualización
library(DataExplorer) # Exploración rápida
library(purrr)       # Para mapear

# Cargar datos
ruta_datos <- file.path(dirname(here::here()), "data_original", "Bases Aéreo Marítimo.sav")
df <- read_sav(ruta_datos)

# Opcional: lista de cadenas que quieres tratar como NA
to_na <- c("", "NA", "N/A")

df <- df %>%
  # convertir factores a character para manipularlos sin problemas
  mutate(across(where(is.factor), as.character)) %>%
  # para todas las columnas character: trim y convertir las coincidencias a NA
  mutate(across(where(is.character), ~ {
    x2 <- trimws(.)                 # quita espacios en blanco alrededor
    x2[x2 %in% to_na] <- NA         # convierte cadenas marcadas a NA
    x2
  }))

# Revisar estructura y resumen
glimpse(df)
summary(df)

# Porcentaje de valores faltantes por columna
missing <- sapply(df, function(x) mean(is.na(x)) * 100)
missing_df <- data.frame(variable = names(missing), pct_missing = missing) %>%
  arrange(desc(pct_missing))

head(missing_df, 10)  # ver las 10 con más NA

# Con base en lo anterios se quitan las columnas que tengan más del 40% de su 
# información faltante. Por facilidad se toman los nombres de las columnas
df_clean <- df %>%
  select(where(~ mean(is.na(.)) < 0.4))

# Mapear los nombre de las columnas
names(df_clean) <- toupper(names(df_clean))
nombres_map <- read_excel("dicc_nombres.xlsx", sheet = "variables") %>%
  select("Codigo Mayuscula", "Nombre Corto")
names(df_clean) <- map_chr(names(df_clean), function(n) {
  ifelse(n %in% nombres_map[["Codigo Mayuscula"]],
         nombres_map[["Nombre Corto"]][match(n, nombres_map[["Codigo Mayuscula"]])],
         n)   # deja igual si no está en la tabla
})

unique_vals <- lapply(df_clean, unique)

# Imputar variables categóricas usando la distribución de las demás categorías
# de las variables. Se toma como ayuda el DataFrame unique_vals
df_limpio = df_clean

# Variable Tipo
proporciones <- prop.table(table(na.omit(df_limpio$Tipo)))
n_na <- sum(is.na(df_limpio$Tipo))
set.seed(123) # para reproducibilidad
imputados <- sample(names(proporciones), size = n_na, replace = TRUE, prob = proporciones)
df_limpio$Tipo[is.na(df_limpio$Tipo)] <- imputados

# Variable EstaDeTransito
proporciones <- prop.table(table(na.omit(df_limpio$EstaDeTransito)))
n_na <- sum(is.na(df_limpio$EstaDeTransito))
set.seed(123)
imputados <- sample(names(proporciones), size = n_na, replace = TRUE, prob = proporciones)
df_limpio$EstaDeTransito[is.na(df_limpio$EstaDeTransito)] <- imputados

# Variable MotivoViaje
proporciones <- prop.table(table(na.omit(df_limpio$MotivoViaje)))
n_na <- sum(is.na(df_limpio$MotivoViaje))
set.seed(123)
imputados <- sample(names(proporciones), size = n_na, replace = TRUE, prob = proporciones)
df_limpio$MotivoViaje[is.na(df_limpio$MotivoViaje)] <- imputados

# Variable NochesViaje
temp.mean <- mean(df_limpio$NochesViaje, na.rm = TRUE)
df_limpio$NochesViaje[is.na(df_limpio$NochesViaje)] <- as.integer(temp.mean)

# Variable PersoResidenCol
temp.mean <- mean(df_limpio$PersoResidenCol, na.rm = TRUE)
df_limpio$PersoResidenCol[is.na(df_limpio$PersoResidenCol)] <- as.integer(round(temp.mean,0))

# Variable GastoMascota
temp.mean <- mean(df_limpio$GastoMascota, na.rm = TRUE)
df_limpio$GastoMascota[is.na(df_limpio$GastoMascota)] <- as.integer(round(temp.mean,0))

# Variable ViajePorAgencia, ViajePorAgenciaOnline o ViajePorPropio
df_limpio <- df_limpio %>%
  rowwise() %>%
  mutate(
    ViajeTipo = case_when(
      # Casos válidos únicos
      ViajePorPropio == 1 ~ "Propio",
      ViajePorAgenciaOnline == 1 ~ "AgenciaOnline",
      ViajePorAgencia == 1 ~ "Agencia",
      
      # Si las tres son NA
      is.na(ViajePorAgencia) & is.na(ViajePorAgenciaOnline) & is.na(ViajePorPropio) ~ "Ninguno",
      
      # Ninguna marcada (todas 0 o NA mezclados sin 1s)
      TRUE ~ "Ninguno"
    )
  ) %>%
  ungroup()

df_limpio <- df_limpio %>%
  select(-ViajePorAgencia, -ViajePorAgenciaOnline, -ViajePorPropio)

# Variable AlojamientoAirbnb, AlojamientoBooking, AlojamientoHoteCom
# AlojamientoKayak, AlojamientoTrivago, AlojamientoExpedia, AlojamientoOtro
df_limpio <- df_limpio %>%
  rowwise() %>%
  mutate(
    AlojamientoTipo = case_when(
      # Casos válidos únicos
      AlojamientoAirbnb == 1 ~ "Airbnb",
      AlojamientoBooking == 1 ~ "Booking",
      AlojamientoHoteCom == 1 ~ "HotelCom",
      AlojamientoExpedia == 1 ~ "Expedia",
      AlojamientoKayak == 1 ~ "Kayak",
      AlojamientoTrivago == 1 ~ "Trivago",
      AlojamientoOtro == 1 ~ "Otro",
      
      # Si las 7 son NA
      is.na(AlojamientoAirbnb) & is.na(AlojamientoBooking) & is.na(AlojamientoHoteCom) &
      is.na(AlojamientoExpedia) & is.na(AlojamientoKayak) & is.na(AlojamientoTrivago) &
      is.na(AlojamientoOtro) ~ "Ninguno",
      
      # Ninguna marcada (todas 0 o NA mezclados sin 1s)
      TRUE ~ "Ninguno"
    )
  ) %>%
  ungroup()

df_limpio <- df_limpio %>%
  select(-AlojamientoAirbnb, -AlojamientoBooking, -AlojamientoHoteCom,
         -AlojamientoExpedia, -AlojamientoKayak, -AlojamientoTrivago, -AlojamientoOtro)

# Variable DestinoPernocta
proporciones <- prop.table(table(na.omit(df_limpio$DestinoPernocta)))
n_na <- sum(is.na(df_limpio$DestinoPernocta))
set.seed(123)
imputados <- sample(names(proporciones), size = n_na, replace = TRUE, prob = proporciones)
df_limpio$DestinoPernocta[is.na(df_limpio$DestinoPernocta)] <- imputados

# Variable NochesPernocta
temp.mean <- mean(df_limpio$NochesPernocta, na.rm = TRUE)
df_limpio$NochesPernocta[is.na(df_limpio$NochesPernocta)] <- as.integer(round(temp.mean,0))

# Variable FactorExpVisitante
temp.mean <- mean(df_limpio$FactorExpVisitante, na.rm = TRUE)
df_limpio$FactorExpVisitante[is.na(df_limpio$FactorExpVisitante)] <- as.integer(round(temp.mean,0))

# Verificar de nuevo los NA
colnames(df_limpio)[colSums(is.na(df_limpio)) > 0]

# Análisis exploratorio automático
# Grafico calidad y tipo de datos
plot_intro(df_limpio)

# Grafico faltantes
plot_missing(df_temp[,0:10])

# Histograma de faltante
plot_histogram(df_limpio)

# Diagrama de barras de frecuencias
plot_bar(df_limpio)

# Guarda datos limpios
ruta_guardado <- file.path(dirname(here::here()), "data_limpia", "data_limpia.xlsx")
# si la carpeta "data_limpia" no existe, crearla
if (!dir.exists(dirname(ruta_guardado))) {
  dir.create(dirname(ruta_guardado), recursive = TRUE)
}
# guardar
write.xlsx(df_limpio, ruta_guardado)

write.xlsx(df_limpio, "data_limpia/data_limpia.xlsx")
