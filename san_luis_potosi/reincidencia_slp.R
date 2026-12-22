# ======================================================================
# Identifica reincidencia en Justicia Cívica de San Luis Potosí con nombres parecidos, edad y un lapso de 180 días.
#
# Entradas: datos/LIBRO ACTUALIZADO_Ene2025.xlsx, datos/LIBRO EXCEL ACTUALIZADO MAYO 2025 (44).xlsx
# Salidas: resultados/JC_SLP_completo.xlsx, resultados/Multireincidentes.xlsx
# Paquetes: igraph, lubridate, openxlsx, readxl, stringdist, tidyverse
# Nota: Tarda entre 15 y 20 minutos con las bases completas.
# Nota: Las coincidencias por nombre parecido son probables: no prueban que se trate de la misma persona.
# Ejecutar desde la carpeta principal del repositorio.
# ======================================================================

library(stringdist)
library(tidyverse)
library(readxl)
library(lubridate)
library(openxlsx)
library(igraph)
library(stringr)

# Arranque
tiempo_inicio <- Sys.time()

# Tratamiento de las bases de datos ####
# Cargar base de datos 
InfraccionesJC.SLP.2023 <- read_excel("datos/LIBRO ACTUALIZADO_Ene2025.xlsx", sheet = "2023", 
                                      col_types = c("numeric", "text", "date",
                                                    "text", "date", "text", "text",
                                                    "text", "text", "date", "numeric",
                                                    "text", "text", "text", "text", 
                                                    "text", "text", "text", "text", 
                                                    "text", "text", "text", "text", 
                                                    "text", "text", "text", "text", 
                                                    "text", "date", "date", "text", 
                                                    "text", "text", "text"))

InfraccionesJC.SLP.2024 <- read_excel("datos/LIBRO ACTUALIZADO_Ene2025.xlsx", sheet = "2024", 
                                      col_types = c("numeric", "text", "date",
                                                    "text", "date", "text", "text",
                                                    "text", "text", "date", "numeric",
                                                    "text", "text", "text", "text", 
                                                    "text", "text", "text", "text", 
                                                    "text", "text", "text", "text", 
                                                    "text", "text", "text", "text", 
                                                    "text", "date", "date", "text", 
                                                    "text", "text", "text"))

InfraccionesJC.SLP.2025 <- read_excel("datos/LIBRO EXCEL ACTUALIZADO MAYO 2025 (44).xlsx", sheet = "2025", 
                                      col_types = c("numeric", "text", "date",
                                                    "text", "date", "text", "text",
                                                    "text", "text", "date", "numeric",
                                                    "text", "text", "text", "text", 
                                                    "text", "text", "text", "text", 
                                                    "text", "text", "text", "text", 
                                                    "text", "text", "text", "text", 
                                                    "text", "date", "date", "text", 
                                                    "text", "text", "text"))

# Verificar meses disponibles
unique(InfraccionesJC.SLP.2025$MES) # Año completo

# Verificar si los nombres de las columnas son iguales entre las tres bases
identical(names(InfraccionesJC.SLP.2023), names(InfraccionesJC.SLP.2024)) &&
  identical(names(InfraccionesJC.SLP.2023), names(InfraccionesJC.SLP.2025))

# Verificar si las clases de las columnas son iguales entre las tres bases
identical(sapply(InfraccionesJC.SLP.2023, class), sapply(InfraccionesJC.SLP.2024, class)) &&
  identical(sapply(InfraccionesJC.SLP.2023, class), sapply(InfraccionesJC.SLP.2025, class))

# Unir las tres bases (2023, 2024 y 2025)
InfraccionesJC.SLP <- rbind(
  InfraccionesJC.SLP.2023,
  InfraccionesJC.SLP.2024,
  InfraccionesJC.SLP.2025
)

tail(InfraccionesJC.SLP, 10) # ultimos registros corresponden con 11-11-2025
sum(is.na(InfraccionesJC.SLP$FOLIO)) # revisar si todos los registros tienen un FOLIO
InfraccionesJC.SLP <- InfraccionesJC.SLP %>% filter(!is.na(FOLIO))
length(unique(InfraccionesJC.SLP$FOLIO)) # hay consecutivos repetidos entre años

# Crear id único - consecutivo
n <- length(InfraccionesJC.SLP$FOLIO)
ID <- seq(1, n, 1)

# Imputar variable ID a base de datos
InfraccionesJC.SLP$ID <- ID

# Limpiar variable de Unidades Remitidas -329 opciones
unique(InfraccionesJC.SLP$`REMITIDO POR UNIDAD`)
# Transformar letras O a números cero
InfraccionesJC.SLP$UNIDAD <- gsub("[Oo]", "0", InfraccionesJC.SLP$`REMITIDO POR UNIDAD`)
# Eliminar letras que aparezcan juntas y conservar solo los números
InfraccionesJC.SLP$UNIDAD <- gsub("[A-Za-z]{2,}", "", InfraccionesJC.SLP$UNIDAD)
# Eliminar guiones y otros signos de puntuación
InfraccionesJC.SLP$UNIDAD <- gsub("[[:punct:]]", "", InfraccionesJC.SLP$UNIDAD)
# Eliminar espacios en blanco adicionales (opcional)
InfraccionesJC.SLP$UNIDAD <- gsub("\\s+", "", InfraccionesJC.SLP$UNIDAD)
# Homologando NA´s
InfraccionesJC.SLP$UNIDAD <- ifelse(InfraccionesJC.SLP$UNIDAD == "NA" | 
                                    InfraccionesJC.SLP$UNIDAD == "", NA, 
                                    InfraccionesJC.SLP$UNIDAD)
# Corroborar limpieza
unique(InfraccionesJC.SLP$UNIDAD)
length(unique(InfraccionesJC.SLP$`REMITIDO POR UNIDAD`))
length(unique(InfraccionesJC.SLP$UNIDAD)) # se homologaron 71 tipos de Unidades

# Homologar Sector de la Detención
unique(InfraccionesJC.SLP$`SECTOR DE LA DETENCION`)
InfraccionesJC.SLP$`SECTOR DE LA DETENCION` <- ifelse(
  grepl("CEN", InfraccionesJC.SLP$`SECTOR DE LA DETENCION`), "CENTRO", 
  InfraccionesJC.SLP$`SECTOR DE LA DETENCION`)

InfraccionesJC.SLP$`SECTOR DE LA DETENCION` <- ifelse(
  grepl("^O", InfraccionesJC.SLP$`SECTOR DE LA DETENCION`), "ORIENTE", 
  InfraccionesJC.SLP$`SECTOR DE LA DETENCION`)

InfraccionesJC.SLP$`SECTOR DE LA DETENCION` <- ifelse(
  InfraccionesJC.SLP$`SECTOR DE LA DETENCION` == "TEQUIS" | 
  InfraccionesJC.SLP$`SECTOR DE LA DETENCION` == "SOLTERO" | 
  InfraccionesJC.SLP$`SECTOR DE LA DETENCION` == "VILLA DE POZOS" | 
  InfraccionesJC.SLP$`SECTOR DE LA DETENCION` == "5320", NA, 
  InfraccionesJC.SLP$`SECTOR DE LA DETENCION`)
                                      
# Corroborar ajuste
unique(InfraccionesJC.SLP$`SECTOR DE LA DETENCION`)

# Limpiar variable de Juez para quitar acentos
unique(InfraccionesJC.SLP$`JUEZ CALIFICADOR`)
InfraccionesJC.SLP$`JUEZ CALIFICADOR` <- iconv(InfraccionesJC.SLP$`JUEZ CALIFICADOR`, 
                                               "UTF-8", "ASCII//TRANSLIT")
# Eliminar "LIC." y su espacio
InfraccionesJC.SLP$`JUEZ CALIFICADOR` <- gsub(
  "LIC\\. ?", "", InfraccionesJC.SLP$`JUEZ CALIFICADOR`)   
# Reemplazar múltiples espacios por uno  
InfraccionesJC.SLP$`JUEZ CALIFICADOR` <- gsub(
  "\\s+", " ", InfraccionesJC.SLP$`JUEZ CALIFICADOR`)   
# Eliminar espacios al inicio y al final
InfraccionesJC.SLP$`JUEZ CALIFICADOR` <- trimws(InfraccionesJC.SLP$`JUEZ CALIFICADOR`)

unique(InfraccionesJC.SLP$`JUEZ CALIFICADOR`)

# Limpiar variable de hora de ingreso
# Convertir a character la variable de hora para quitar el día de anclaje
InfraccionesJC.SLP$`HORA DE INGRESO`<- as.character(InfraccionesJC.SLP$`HORA DE INGRESO`)
# Eliminar los caracteres que son al principio de la variable y conservar solo los de hora
InfraccionesJC.SLP$`HORA DE INGRESO` <- substr(InfraccionesJC.SLP$`HORA DE INGRESO`, 12, 19)

# Unir fecha con hora. En los registros sin hora, queda a las 00:00:00
InfraccionesJC.SLP$FECHA.HORA.ING <- as.POSIXct(
  paste(InfraccionesJC.SLP$`FECHA DE INGRESO`, 
        ifelse(is.na(InfraccionesJC.SLP$`HORA DE INGRESO`) | 
                 InfraccionesJC.SLP$`HORA DE INGRESO` == "", 
               "00:00:00", 
               InfraccionesJC.SLP$`HORA DE INGRESO`)), 
  format = "%Y-%m-%d %H:%M:%S", 
  tz = "America/Mexico_City" 
)

# Corroborando que queden 0 registros sin fecha u hora de ingreso
InfraccionesJC.SLP[is.na(InfraccionesJC.SLP$FECHA.HORA.ING), ]

# Limpiar variable de hora de salida
# Convertir a character la variable de hora para quitar el día de anclaje
InfraccionesJC.SLP$`HORA DE SALIDA`<- as.character(InfraccionesJC.SLP$`HORA DE SALIDA`)
# Eliminar los caracteres que son al principio de la variable y conservar solo los de hora
InfraccionesJC.SLP$`HORA DE SALIDA` <- substr(InfraccionesJC.SLP$`HORA DE SALIDA`, 12, 19)

# Unir fecha con hora. En los registros sin hora, queda a las 00:00:00
InfraccionesJC.SLP$FECHA.HORA.SAL <- as.POSIXct(
  paste(InfraccionesJC.SLP$FECHA, 
        ifelse(is.na(InfraccionesJC.SLP$`HORA DE SALIDA`) | 
                 InfraccionesJC.SLP$`HORA DE SALIDA` == "", 
               "00:00:00", 
               InfraccionesJC.SLP$`HORA DE SALIDA`)), 
  format = "%Y-%m-%d %H:%M:%S", 
  tz = "America/Mexico_City" 
)

# Corroborando que queden 0 registros sin fecha u hora de salida
InfraccionesJC.SLP[is.na(InfraccionesJC.SLP$FECHA.HORA.SAL), ]
# Hay 107 registros donde no se capturó la fecha de salida, por ello son NA
InfraccionesJC.SLP %>% filter(is.na(FECHA)) %>% 
  select(ID, FOLIO, FECHA.HORA.ING, NOMBRES,FECHA.HORA.SAL, FECHA, `HORA DE SALIDA`) 

# Limpiando variable que indica la droga consumida (Clasificación)
unique(InfraccionesJC.SLP$CLASIFICACION)
InfraccionesJC.SLP <- InfraccionesJC.SLP %>%
  mutate(TIPO_DROGA = case_when(
    is.na(CLASIFICACION) ~ NA_character_,                    # Conservar los NA 
    str_starts(CLASIFICACION, "\\d.*\\d") ~ NA_character_,   # Empieza con 2 números
    str_detect(CLASIFICACION, "N/A") ~ NA_character_,        # Ajustar NA's
    str_starts(CLASIFICACION, "RE|WAR|PAN|THI|TIN|CEM|ACT|AER|SOL|PEGA") ~ "Inhalante",   
    str_starts(CLASIFICACION, "CAR|CE|JER|MEZ|TEQ|VIN|VOD|TON|WIS|BRA|CAR") ~ "Alcohol", 
    str_detect(CLASIFICACION, "ALC|VEZ|PUL") ~ "Alcohol",    # Variaciones de Alcohol
    str_starts(CLASIFICACION, "MA|MEI") ~ "Marihuana",       # Variaciones de Marihuana
    str_detect(CLASIFICACION, "CRST|CR|PAST") ~ "Cristal",   # Variaciones de Cristal
    str_detect(CLASIFICACION, "COCA") ~ "Cocaína",           # Variaciones de Cocaína
    str_detect(CLASIFICACION, "N/R") ~ NA_character_,        # Ajustar N/R
    TRUE ~ NA_character_                                     # Todo lo demás como NA
  ))
unique(InfraccionesJC.SLP$TIPO_DROGA)

#DrogaNAs <- InfraccionesJC.SLP[is.na(InfraccionesJC.SLP$TIPO_DROGA), ]
#unique(DrogaNAs$CLASIFICACION)

# Limpiando variable que indica la sanción otorgada (OBSERVACIONES)
InfraccionesJC.SLP <- InfraccionesJC.SLP %>%
  mutate(SANCION = case_when(
    #is.na(OBSERVACIONES) ~ NA_character_,                          # Conservar los NA 
    str_detect(OBSERVACIONES, "\\d.*\\d") ~ "Multa",                # Al menos 2 números
    str_starts(OBSERVACIONES, "MUL") ~ "Multa",                     # Empieza con "MUL"
    str_starts(OBSERVACIONES, "CUM|ARRE") ~ "Arresto",              # Empieza con "CUM"
    str_detect(OBSERVACIONES, "AMON") ~ "No punitiva",              # Incluye "AMON"
    str_detect(OBSERVACIONES, "APERCI") ~ "No punitiva",            # Incluye "APERCI"
    str_detect(OBSERVACIONES, "SOCIAL|T.S.") ~ "No punitiva",       # Incluye "SOCIAL o TS"
    str_detect(OBSERVACIONES,"ENTREG")~"Menor entregado a tutores", # Incluye "ENTREG"
    str_starts(OBSERVACIONES,"ADOLES")~"Menor entregado a tutores", # Incluye "ADOLES"
    str_detect(OBSERVACIONES,"TERA")~"Con componentes terapéuticos",# Incluye "TERA"
    str_detect(OBSERVACIONES, "NO RESP") ~ "No responsable",        # Incluye "NO RESP"
    str_detect(OBSERVACIONES, "COMUNIDAD|TFC") ~ "No punitiva",     # Incluye "COMUNIDAD"
    str_detect(OBSERVACIONES, "ANEXO") ~ "No punitiva",             # Incluye "ANEXO"
    str_detect(OBSERVACIONES, "ATENC") ~ "No responsable",          # Incluye "ATENC"
    str_detect(OBSERVACIONES, "RECOMEND") ~ "No responsable",       # Incluye "RECOMEND"
    TRUE ~ "Otra"                                                   # Todo lo demás como Otra
  ))

#InfraccionesJC.SLP[is.na(InfraccionesJC.SLP$SANCION), ]
SancionesNAs <- InfraccionesJC.SLP %>% filter(SANCION=="Otra")
unique(InfraccionesJC.SLP$SANCION)

# Analizando porcentaje por tipo de sanción otorgada. No se muestra 1 observación NA
round(prop.table(table(as.factor(InfraccionesJC.SLP$SANCION))) * 100,1) # porcentaje 

# Verificando los menores que aparecen en la base
# Menores entregados a tutores
InfraccionesJC.SLP %>% filter(SANCION == "Menor entregado a tutores") %>% 
  select(FOLIO, FECHA.HORA.ING, NOMBRES, `1er. APELLIDO`, EDAD, OBSERVACIONES)
# Menores calculados por edad
InfraccionesJC.SLP %>% filter(EDAD<18) %>% 
  select(FOLIO, FECHA.HORA.ING, NOMBRES, `1er. APELLIDO`, EDAD)

# Quitando no-responsables en Justicia Cívica
InfraccionesJC.SLP.Res <- InfraccionesJC.SLP %>% 
  filter(!SANCION %in% c("No responsable", NA))

# Porcentaje de responsables - 90.8%
length(InfraccionesJC.SLP.Res$FOLIO)/length(InfraccionesJC.SLP$FOLIO)*100

# Crear ID de responsables/sancionados - consecutivo
n <- length(InfraccionesJC.SLP.Res$FOLIO)
ID_RE <- seq(1, n, 1)

# Imputar variable ID de reincidentes a base de datos
InfraccionesJC.SLP.Res$ID_RE <- ID_RE

# Calcular edad conforme a fecha de nacimiento y fecha de detención para validar edad
InfraccionesJC.SLP.Res$EDAD.CALCULADA <- floor(interval(InfraccionesJC.SLP.Res$`FECHA DE NACIMIENTO`, 
                                                        InfraccionesJC.SLP.Res$FECHA.HORA.ING)/years(1))

# Estimar la diferencia para calcular efectividad de Edad capturada vs Edad calculada
InfraccionesJC.SLP.Res <- InfraccionesJC.SLP.Res %>% mutate(Dif.EDAD = EDAD-EDAD.CALCULADA)
CalculoEdad <- InfraccionesJC.SLP.Res %>% select(Dif.EDAD) %>% filter(Dif.EDAD != 0)

# Edad calculada
length(CalculoEdad$Dif.EDAD)/length(InfraccionesJC.SLP.Res$FOLIO)*100
# 19% de las edades están mal capturadas conforme a su fecha de nacimiento
# Estos registros pueden haber sido falseados o typos

# Calcular matriz de distancias con nombre completo ####

# Crear variable de NOMBRE COMPLETO
InfraccionesJC.SLP.Res$NOMBRE.COMPLETO <- paste(InfraccionesJC.SLP.Res$NOMBRES,
                                                InfraccionesJC.SLP.Res$`1er. APELLIDO`,
                                                InfraccionesJC.SLP.Res$`2o. APELLIDO`)

# Verificar que los nombres estén en mayúsculas
InfraccionesJC.SLP.Res$NOMBRE.COMPLETO <- toupper(InfraccionesJC.SLP.Res$NOMBRE.COMPLETO)
# Quitar acentos
InfraccionesJC.SLP.Res$NOMBRE.COMPLETO <- iconv(InfraccionesJC.SLP.Res$NOMBRE.COMPLETO, 
                                                  "UTF-8", "ASCII//TRANSLIT")
# Verificar que no haya espacios dobles
InfraccionesJC.SLP.Res$NOMBRE.COMPLETO <- gsub("\\s+", " ",
                                               InfraccionesJC.SLP.Res$NOMBRE.COMPLETO)

# ¿Cuántos nombres tiene la base repetidos? (posibles reincidentes) 2,776 registros
length(InfraccionesJC.SLP.Res$NOMBRE.COMPLETO)-
  length(unique(InfraccionesJC.SLP.Res$NOMBRE.COMPLETO))


# Calcular matriz de distancias de Levinstein - 15,444
distancias <- adist(InfraccionesJC.SLP.Res$NOMBRE.COMPLETO) # 238.5 M de cálculos

# Encontrar las posiciones coincidentes con menos de 3 caracteres diferentes
typos <- 3
posiciones <- which(distancias < typos, arr.ind = TRUE)
posiciones <- as.data.frame(posiciones)
posiciones <- posiciones %>% mutate(coincidencias = row != col) %>% 
  filter(coincidencias==TRUE)

# Comprobación
head(posiciones, 7)
posiciones %>% filter(col==17)
posiciones %>% filter(row==2150)
InfraccionesJC.SLP.Res %>% filter(ID_RE %in% c(17,2150,4149,8463,8535,11389)) %>% 
  select(ID_RE, FECHA.HORA.ING, NOMBRE.COMPLETO, EDAD, SEXO, SANCION)

# Primero, creamos un grafo basado en las relaciones entre row y col
g <- graph_from_data_frame(posiciones[, c("row", "col")])
# Encontrar componentes conectados
components <- components(g)
# Asignar el ID del componente conectado como grupo
posiciones$GRUPO <- components$membership[match(posiciones$row, names(components$membership))]
# Si necesitas que los grupos comiencen en 1 y sean secuenciales
posiciones$GRUPO <- as.numeric(factor(posiciones$GRUPO))
# Revisar el resultado
head(posiciones)

# Prueba - la columna 26 pertenece el grupo 7
posiciones %>% filter(col == 26)

# Comprobar cuantos usuarios con mismo nombre hay
length(unique(posiciones$GRUPO)) # 2307 grupos de usuarios únicos
max(posiciones$GRUPO) # =

# Conservar solo 1 variable de posiciones
base1 <- posiciones %>% select(-col) # quitando columna 2
base2 <- posiciones %>% select(-row) # quitando columna 1
names(base1)[1] = "ID_RE" # Cambiando nombre de columna 1
names(base2)[1] = "ID_RE" # Cambiando nombre de columna 1
baseunificada <- rbind(base1, base2) %>% arrange(ID_RE) # Unir una bases y ordenar
length(unique(baseunificada$ID_RE)) # confirmación de ID´s únicos
baseunificada <- unique(baseunificada)
length(unique(baseunificada$GRUPO)) # 1,678 grupos de usuarios repetidos
head(baseunificada)
# Conservar matriz solo con información (completa) de reincidentes
reincidentes <- right_join(InfraccionesJC.SLP.Res, baseunificada, by="ID_RE") %>% 
  arrange(GRUPO)

# Coprobación de casos
reincidentes %>% filter(GRUPO %in% c(23,24)) %>% 
  select(ID_RE, FECHA.HORA.ING, NOMBRE.COMPLETO, EDAD, SEXO, SANCION, DOMICILIO)

# Reincidentes falsos positivos por sexo
reincidentes %>% group_by(GRUPO) %>% mutate(consistente = n_distinct(SEXO) == 1) %>% 
 filter(consistente==FALSE) %>% 
  select(ID_RE,FOLIO, FECHA.HORA.ING, NOMBRE.COMPLETO, EDAD, SEXO, OBSERVACIONES)
# Solo 1 grupo dan falso-positivo (se va a filtrar cuando se revise por edad)

# Limpiar reincidentes falsos positivos por rango de edad capturada
reincidentes <- reincidentes %>%
  arrange(GRUPO, FECHA.HORA.ING) %>%
  group_by(GRUPO) %>% mutate(PROM_EDAD = median(EDAD)) %>% # Se usa mediana por outliers
  mutate(DIF_EDAD_CAP = EDAD - PROM_EDAD,
         VALIDACION_CAP = if_else(abs(DIF_EDAD_CAP) <= 4, TRUE, FALSE)) %>% 
  mutate(DIF_EDAD_CAL = EDAD.CALCULADA - PROM_EDAD,
         VALIDACION_CAL = if_else(abs(DIF_EDAD_CAL) <= 4, TRUE, FALSE))

# Revisando errores ####
# 200 por revisar
errores <- reincidentes %>%
  filter(VALIDACION_CAP == FALSE & VALIDACION_CAL == FALSE) %>%
  group_by(GRUPO) %>%
  arrange(GRUPO)

# Por revisar manualmente 85 grupos/posibles individuos de 1,678 grupos de reincidentes
unique(errores$GRUPO) # grupos por revisar
length(unique(errores$GRUPO))

# Calculando margen de error
length(unique(errores$GRUPO))/length(unique(reincidentes$GRUPO))*100 # = 5% error

# Identificando errores donde se repiten más de 1 vez como error
errores2 <- errores %>% filter(n() > 1) # 39 grupos (82 registros) se repiten

# Revisar si son multireincidentes los que se repiten más de 1 vez
reincidentes %>% filter(GRUPO %in% unique(errores2$GRUPO)) %>% 
  mutate(CONTEO_REINCIDE = n()) %>% filter(CONTEO_REINCIDE>2) %>%
  select(ID_RE, `FECHA DE NACIMIENTO`, NOMBRE.COMPLETO, EDAD, SEXO, DOMICILIO) %>%
  summarise(length(GRUPO))

# Revisión manual: comparar edad, ocupación y domicilio de cada grupo dudoso.
# Si coinciden, es probable que sea la misma persona aunque la edad varíe; si no,
# son homónimos, o personas que dieron otra edad o fecha de nacimiento.
grupo_revisar <- unique(errores$GRUPO)[1]
reincidentes %>% filter(GRUPO == grupo_revisar) %>% select(
  GRUPO, ID_RE, NOMBRE.COMPLETO, EDAD, EDAD.CALCULADA, SEXO, OCUPACION, DOMICILIO)

# Grupos que la revisión manual confirmó como una misma persona.
# La numeración cambia con cada base: volver a revisarlos al actualizar los datos.
grupos_conservar <- c(120, 371)

# Creando objeto con registros que son errores, sin incluir los grupos revisados que sí se conservan
Homonimos <- errores %>% ungroup() %>% filter(!GRUPO %in% grupos_conservar) %>%
            select(ID_RE)

# Eliminando registros que son errores, conservando los grupos revisados
# ID_RE identifica cada registro
reincidentes <- reincidentes %>% ungroup() %>% filter(!ID_RE %in% Homonimos$ID_RE)

# Confirmar que no queden grupos de 1 sola observación ####
# Contar el número de observaciones por grupo
reincidentes %>% group_by(GRUPO) %>% summarise(Obs = n()) %>% arrange(Obs) %>% 
  filter(Obs<=1)
# 22 grupos de reincidentes se pierden porque eran homónimos (diferente persona)

# Filtrar grupos de 1
reincidentes <- reincidentes %>% group_by(GRUPO) %>% filter(!n() == 1)
# Con eso quitamos tanto los que se sacaron como errores como los que hacian su par

# Comprobar que solo quedan grupos de 2 o más registros
reincidentes %>% group_by(GRUPO) %>% summarise(Obs = n()) %>% arrange(Obs)

# Calculo de personas para determinar tasa de reincidencia más adelante
Registros <- length(InfraccionesJC.SLP$FOLIO)
Regis.responsables <- length(InfraccionesJC.SLP.Res$FOLIO)
Regis.reincidentes <- length(reincidentes$FOLIO)
# este dato todavía se debe pasar por reincidentes 180, 
# pero ya sirve para el cálculo de personas únicas en la base
Pers.reincidentes <- length(unique(reincidentes$GRUPO)) 
Pers.unicas.resp <- Regis.responsables - Regis.reincidentes + Pers.reincidentes

# Calcular la diferencia en días entre observaciones dentro de cada grupo
reincidentes <- reincidentes %>% 
  arrange(GRUPO, FECHA.HORA.ING) %>% group_by(GRUPO) %>%
  mutate(DIF_DIAS = as.numeric(difftime(FECHA.HORA.ING, lag(FECHA.HORA.ING), 
                                        units = "days")))

# Pasando NA a 0 para conservar primera vez de los reincidentes
reincidentes$DIF_DIAS <- ifelse(is.na(reincidentes$DIF_DIAS),0,
                                reincidentes$DIF_DIAS)

# Se conservarán los registros de los multireincidentes, ya que aunque pueden 
# presentarse periodos en los que no cumplen con el lapso menor a 180 días, 
# terminan reincidiendo por lo que se conservan todos sus registros para 
# contar con la mayor información disponible para el análisis
ConservarMulti <- reincidentes %>% group_by(GRUPO) %>% 
  summarize(Conteo=n()) %>% filter(Conteo >=7) %>% arrange(-Conteo)

# Creando dataset de multireincidentes (y posteriormente se sumarán reincidentes)
multireincide <- reincidentes %>% filter(GRUPO %in% ConservarMulti$GRUPO)
multireincide <- multireincide %>% left_join(ConservarMulti, by="GRUPO") %>%
  group_by(GRUPO) %>% arrange(-Conteo)

# Comprobando registros
sum(ConservarMulti$Conteo) == length(multireincide$FOLIO)

# Filtrando los reincidentes de menos de 180 días
reincidentes180 <- reincidentes %>% filter(!GRUPO %in% ConservarMulti$GRUPO) %>% 
  filter(DIF_DIAS <=180)

# Uniendo multireincidentes y reincidentes en una misma base
reincidentes180 <- full_join(multireincide, reincidentes180)
  
# Conteo de número de reincidencias por persona
reincidentes180 <- reincidentes180 %>% 
  group_by(GRUPO) %>% mutate(CONTEO_REINCIDE = n())

# Desagrupando
ungroup(reincidentes180)

# Quitando reincidentes que tienen 0 días (no hay fecha de comparación)
reincidentes180 <- reincidentes180 %>% filter(!CONTEO_REINCIDE==1)

# Actualizar Número de personas reincidentes
Pers.reincidentes <- length(unique(reincidentes180$GRUPO))
Pers.multireincidentes <- length(unique(ConservarMulti$GRUPO))

####-------------------- Indicadores Reincidentes ------------------------- ####

# Porcentaje de responsables - 90.8%
length(InfraccionesJC.SLP.Res$FOLIO)/length(InfraccionesJC.SLP$FOLIO)*100

# Ordenar conteo por reincidencia y graficar
conteo <- reincidentes180 %>% arrange(-CONTEO_REINCIDE) %>% 
  group_by(CONTEO_REINCIDE) %>%  summarise(Reincidencia = n()) %>% 
  mutate(Reincidencias=Reincidencia/CONTEO_REINCIDE)

ggplot(conteo, aes(x = as.factor(CONTEO_REINCIDE), y = Reincidencias)) +
  geom_bar(stat = "identity", fill = "blue", width = 0.5) +
  geom_text(aes(label = Reincidencias),vjust=-0.5,color ="black",size = 3)+
  labs(title = "Reincidentes de Justicia Cívica en San Luis Potosí", 
       x = "Conteo de reincidencias", 
       y = "Personas reincidentes") +
  scale_x_discrete(labels = as.character(conteo$CONTEO_REINCIDE))

# Estimar teorema de Pareto para Multireincidentes
conteo %>% filter(CONTEO_REINCIDE>=7) %>% summarise(Pareto = sum(Reincidencia))
conteo %>% summarise(total = sum(Reincidencia))
# Cálculo
(1188/4592)*100 # Multireincidentes apartir de 7, es el 25.9% de las reincidencias
conteo %>% filter(CONTEO_REINCIDE>=7) %>% summarise(Pareto = sum(Reincidencias))
# 129 personas

# Revisando grupo de Multireincidentes (más de 7 reincidencias)
PRUEBA <- reincidentes180 %>% filter(CONTEO_REINCIDE>=7)
#summary(as.factor(PRUEBA$`SECTOR DE LA DETENCION`)) # absolutos 
round(prop.table(table(as.factor(PRUEBA$`SECTOR DE LA DETENCION`))) * 100,1) # porcentaje 

# Depurando matriz final
reincidentes180 <- reincidentes180 %>% 
  select(-coincidencias,-PROM_EDAD,-DIF_EDAD_CAP,-VALIDACION_CAP,
         -DIF_EDAD_CAL, -VALIDACION_CAL)

# Reordenar tabla de reincidentes
reincidentes180 <- reincidentes180 %>% group_by(GRUPO) %>% arrange(-CONTEO_REINCIDE)

# Calcular tasa de reincidencia
TasaReincidentes <- (Pers.reincidentes/Pers.unicas.resp)*100
TasaReincidentes # 9%

# Regresar a la base original
# Quitando los ID de personas reincidentes de la base original
JC_SLP_depurados <- InfraccionesJC.SLP.Res %>% anti_join(reincidentes180,by="ID_RE")

# Comprobación (debe ser el mismo conteo de la base original)
length(reincidentes180$FOLIO) + length(JC_SLP_depurados$FOLIO)

#Unir bases de datos 
JC_SLP_Reinc <- full_join(reincidentes180, JC_SLP_depurados) %>% arrange(ID_RE)

# Confirmar unión
dim(JC_SLP_Reinc) # Tamaño de la base
length(unique(JC_SLP_Reinc$ID_RE)) # Número de ID´s únicos

length(unique(na.omit(JC_SLP_Reinc$GRUPO)))
sum(na.omit(conteo$Reincidencias))

# Reordenar la base de responsables
JC_SLP_Reinc <- JC_SLP_Reinc %>% select(-`REMITIDO POR UNIDAD`, -Dif.EDAD, -Conteo)
JC_SLP_Reinc <- JC_SLP_Reinc[,c(34,1,40,43,2,4,3,5,36,6:9,42,11,10,41,12,13,
                                19:22,14:18,24,25,35,23,26,27,33,30,
                                38,32,28,37,29,39,31,45,44)]

# Extracto para la base de reincidencias
reincidencias <- JC_SLP_Reinc %>% 
  filter(ID_RE %in% reincidentes180$ID_RE) %>%
  group_by(GRUPO) %>%
  arrange(desc(CONTEO_REINCIDE), NOMBRE.COMPLETO, .by_group = TRUE) %>%
  mutate(MAX_CONTEO = max(CONTEO_REINCIDE, na.rm = TRUE)) %>%
  ungroup() %>%
  arrange((MAX_CONTEO), NOMBRE.COMPLETO) %>%
  select(-MAX_CONTEO)  # Elimina la columna auxiliar

# Extracto para la base de multireincidencias 
multireincidencias <- JC_SLP_Reinc %>% 
  filter(ID_RE %in% multireincide$ID_RE) %>%
  group_by(GRUPO) %>%
  arrange(desc(CONTEO_REINCIDE), NOMBRE.COMPLETO, .by_group = TRUE) %>%
  mutate(MAX_CONTEO = max(CONTEO_REINCIDE, na.rm = TRUE)) %>%
  ungroup() %>%
  arrange(desc(MAX_CONTEO), NOMBRE.COMPLETO) %>%
  select(-MAX_CONTEO)  # Elimina la columna auxiliar

# Calcular tasa de reincidentes 2do semestre de 2023 
# Conservar solo reincidentes del segundo semestre de 2023
Grupos.Sem2.2023 <- reincidentes180[format(
  reincidentes180$FECHA.HORA.ING, "%Y") == "2023" & format(
    reincidentes180$FECHA.HORA.ING, "%m") %in% c("07", "08", "09", "10", "11", "12"), ]

# Obtener total de registros solo del segundo semestre de 2023
Registros.Sem2.2023 <- InfraccionesJC.SLP[format(
  InfraccionesJC.SLP$FECHA.HORA.ING, "%Y") == "2023" & format(
    InfraccionesJC.SLP$FECHA.HORA.ING, "%m") %in% c("07", "08", "09", "10", "11", "12"), ]

# Calcular tasa (aunque aparezca solo 1 vez la persona es reincidente por meses atrás)
Tasa.Sem2.2023 <- length(unique(Grupos.Sem2.2023$GRUPO))/
  length(unique(Registros.Sem2.2023$FOLIO))*100

# Calcular tasa de reincidentes 1er semestre de 2024
# Conservar solo reincidentes del primer semestre de 2024
Grupos.Sem1.2024 <- reincidentes180[format(
  reincidentes180$FECHA.HORA.ING, "%Y") == "2024" & format(
    reincidentes180$FECHA.HORA.ING, "%m") %in% c("01", "02", "03", "04", "05", "06"), ]

# Obtener total de registros solo del primer semestre de 2024
Registros.Sem1.2024 <- InfraccionesJC.SLP[format(
  InfraccionesJC.SLP$FECHA.HORA.ING, "%Y") == "2024" & format(
    InfraccionesJC.SLP$FECHA.HORA.ING, "%m") %in% c("01", "02", "03", "04", "05", "06"), ]
# Calcular tasa (aunque aparezca solo 1 vez la persona es reincidente por meses atrás)
Tasa.Sem1.2024 <- length(unique(Grupos.Sem1.2024$GRUPO))/
  length(unique(Registros.Sem1.2024$FOLIO))*100

# Calcular tasa de reincidentes 2do semestre de 2024
# Conservar solo reincidentes del segundo semestre de 2024
Grupos.Sem2.2024 <- reincidentes180[format(
  reincidentes180$FECHA.HORA.ING, "%Y") == "2024" & format(
    reincidentes180$FECHA.HORA.ING, "%m") %in% c("07", "08", "09", "10", "11", "12"), ]

# Obtener total de registros solo del segundo semestre de 2024
Registros.Sem2.2024 <- InfraccionesJC.SLP[format(
  InfraccionesJC.SLP$FECHA.HORA.ING, "%Y") == "2024" & format(
    InfraccionesJC.SLP$FECHA.HORA.ING, "%m") %in% c("07", "08", "09", "10", "11", "12"), ]
# Calcular tasa (aunque aparezca solo 1 vez la persona es reincidente por meses atrás)
Tasa.Sem2.2024 <- length(unique(Grupos.Sem2.2024$GRUPO))/
  length(unique(Registros.Sem2.2024$FOLIO))*100

# Calcular tasa de reincidentes 1er semestre de 2025
# Conservar solo reincidentes del primer semestre de 2025
Grupos.Sem1.2025 <- reincidentes180[
  format(reincidentes180$FECHA.HORA.ING, "%Y") == "2025" &
    format(reincidentes180$FECHA.HORA.ING, "%m") %in% c("01", "02", "03", "04", "05", "06"),]

# Obtener total de registros solo del primer semestre de 2025
Registros.Sem1.2025 <- InfraccionesJC.SLP[
  format(InfraccionesJC.SLP$FECHA.HORA.ING, "%Y") == "2025" &
    format(InfraccionesJC.SLP$FECHA.HORA.ING, "%m") %in% c("01", "02", "03", "04", "05", "06"),]

# Calcular tasa
Tasa.Sem1.2025 <- length(unique(Grupos.Sem1.2025$GRUPO)) /
  length(unique(Registros.Sem1.2025$FOLIO)) * 100

# Calcular tasa de reincidentes 2do semestre de 2025
# Conservar solo reincidentes del segundo semestre de 2025
Grupos.Sem2.2025 <- reincidentes180[format(
  reincidentes180$FECHA.HORA.ING, "%Y") == "2025" & format(
    reincidentes180$FECHA.HORA.ING, "%m") %in% c("07", "08", "09", "10", "11", "12"), ]

# Obtener total de registros solo del segundo semestre de 2025
Registros.Sem2.2025 <- InfraccionesJC.SLP[format(
  InfraccionesJC.SLP$FECHA.HORA.ING, "%Y") == "2025" & format(
    InfraccionesJC.SLP$FECHA.HORA.ING, "%m") %in% c("07", "08", "09", "10", "11", "12"), ]
# Calcular tasa (aunque aparezca solo 1 vez la persona es reincidente por meses atrás)
Tasa.Sem2.2025 <- length(unique(Grupos.Sem2.2025$GRUPO))/
  length(unique(Registros.Sem2.2025$FOLIO))*100

TasaReincidentes # en toda la base - 9%
Tasa.Sem2.2023 # segundo semestre de 2023 - 14.9%
Tasa.Sem1.2024 # primer semestre de 2024  - 11.5%
Tasa.Sem2.2024 # segundo semestre de 2024 - 10.8%
Tasa.Sem1.2025 # primer semestre de 2025  -  7.8%
Tasa.Sem2.2025 # segundo semestre de 2025 -  5.9%

# Análisis de situación de calle de multirreincidentes ####

unique(multireincidencias$OCUPACION)

multireincidencias <- multireincidencias %>%
  mutate(OCUPACION_agrup = case_when(
    str_starts(OCUPACION, "LAV|PEP|CHA|ELEC|VENT|ALB|CHO|SOL|ART|ACT|CHE|MAR|PIN") ~ "Autoempleo",
    str_starts(OCUPACION, "DES|EXC|BAG|VAG|EST") ~ "Desempleado",
    str_starts(OCUPACION, "SEG|GUAR|EMP|ING|AYUD|TOP|OBRE|PAR|VEL") ~ "Empleado",
    TRUE ~ "Autoempleo"
  ))

unique(multireincidencias$OCUPACION_agrup)


# Exportar a xlsx ####
# Crear un nuevo libro de Excel
wb <- createWorkbook()

# Agregar hojas con cada base
addWorksheet(wb, "Registros 2023_2025")
writeData(wb, sheet = 1, x = InfraccionesJC.SLP)

addWorksheet(wb, "Responsables")
writeData(wb, sheet = 2, x = JC_SLP_Reinc)

addWorksheet(wb, "Reincidencias")
writeData(wb, sheet = 3, x = reincidencias)

addWorksheet(wb, "Multireincidentes")
writeData(wb, sheet = 4, x = multireincidencias)

addWorksheet(wb, "Errores_por_rev")
writeData(wb, sheet = 5, x = errores)

# Guardar el libro de Excel
dir.create("resultados", showWarnings = FALSE)
saveWorkbook(wb, file = "resultados/JC_SLP_completo.xlsx", overwrite = TRUE)

# Calcular fecha de fin de procesamiento de la información
tiempo_final <- Sys.time()

# Tiempo en procesamiento total - entre 15 y 20 mins
round(as.numeric(difftime(tiempo_final, tiempo_inicio, units = "mins")),1)

# Anuncio sonoro
message("Proceso terminado")

# Motor de búsqueda ####
# Crear ID de reincidentes ordenado de mayor a menor
n <- length(reincidentes180$FOLIO)
ID <- seq(1, n, 1)

MotorBusqueda <- reincidentes180

# Imputar variable ID de reincidentes a base de datos
MotorBusqueda$ID <- ID

# Nombre a buscar con errores
nombre_buscar <- "NOMBRE APELLIDO" # reemplazar; no subir nombres reales

# Calcular distancias entre el nombre a buscar y todos los nombres en el vector
matriz_dist <- stringdist(nombre_buscar, MotorBusqueda$NOMBRE.COMPLETO, method = "lv")

# Encontrar los nombres que están dentro del margen de aproximación
registros <- which(matriz_dist <= 20)

# Filtrar las observaciones con condicionales
MotorBusqueda %>%
  filter(ID %in% registros, str_starts(NOMBRE.COMPLETO, "N"), # inicial del nombre
         str_detect(NOMBRE.COMPLETO, "\\sAP")) %>% # inicio del apellido
  select(ID_RE, FECHA.HORA.ING, NOMBRE.COMPLETO, EDAD, SEXO, OBSERVACIONES) %>% 
  filter(SEXO == "M") %>% filter(EDAD<40) # Hombre de menos de 40 años


mean(InfraccionesJC.SLP.Res$EDAD, na.rm = TRUE)
mean(reincidentes180$EDAD, na.rm = TRUE)

reincidentes180 %>% filter(CONTEO_REINCIDE>=6) %>% ungroup() %>%
  summarise(mean(EDAD))

# Trabajar matriz para Sankey
colnames(reincidentes180)
Sankey <- reincidentes180 %>% filter(CONTEO_REINCIDE>=6) %>% 
  select(FOLIO,GRUPO,FECHA.HORA.ING,SANCION) %>% ungroup() %>%
  group_by(GRUPO) %>%  # Agrupa por GRUPO
  arrange(FECHA.HORA.ING) %>%  # Ordena las observaciones por fecha dentro del grupo
  mutate(SANCION_NUM = row_number()) %>%  # Asigna un número de sanción dentro del grupo
  filter(SANCION_NUM <= 6) %>%  # Filtra para mantener solo las primeras seis sanciones
  select(GRUPO, SANCION_NUM, SANCION) %>%  # Mantén solo las columnas relevantes
  pivot_wider(names_from = SANCION_NUM, values_from = SANCION, 
              names_prefix = "SANCION_") %>%  # Convierte las sanciones en columnas
  ungroup()  # Desagrupa los datos

# Comprobando tamaño
length(Sankey$GRUPO)

Sankey$GRUPO <- paste("Multireincidente", Sankey$GRUPO)


# Exportar base de Sankey 
write.xlsx(Sankey, "resultados/Multireincidentes.xlsx")
