# Matriz de precios de agregados: guía ejecutiva y contenido para Canva

**Fecha de revisión:** 27 de octubre de 2026.  
**Proyecto:** GES-AGREGADOS-CEMEX.  
**Rama revisada:** `feature/matriz-precios-oficial`.  
**Commit base:** `8fe535095b2f6e4cea0a8463eb0838e0f254e678`.

Este documento explica el comportamiento del código disponible en esta carpeta. Está pensado para entender el programa y preparar una presentación ejecutiva de aproximadamente 10–12 minutos. Las propuestas de beneficio no representan resultados medidos ni aprobación formal de reglas de negocio.

La revisión incluyó lectura del código y comprobaciones con datos ficticios de cálculo de margen, límites de autorización y columnas de la versión Cliente Final. No incluyó actualizar Snowflake, generar una matriz productiva completa, publicar archivos compartidos ni abrir el proyecto en Power BI Desktop.

## 1. Explicación en una frase

**El programa reúne precios de venta, fletes y costos de compra de agregados, los cruza por origen, CEDIS, destino y material, y genera matrices de consulta con márgenes y alertas para apoyar la revisión comercial.**

### Texto ejecutivo listo para usar

> La herramienta consolida información comercial y de compra en una matriz por CEDIS. Permite comparar precios y costos del material, identificar datos faltantes y márgenes que requieren revisión, y generar archivos de consulta y una base para análisis en Power BI. Su objetivo es reducir el trabajo de consolidación y facilitar decisiones con criterios consistentes.

### Qué no debe confundirse con este programa

Esta rama corresponde al **generador de matrices de precios**. No es la automatización de MOPS ni la captura asistida de validación de precios de HerramientasCedis-VS. En el flujo gráfico revisado no entra a SAP para modificar condiciones, crear pedidos ni registrar autorizaciones.

## 2. Problema que busca resolver

La información necesaria para revisar una ruta comercial está repartida entre precios del material, fletes, contratos de compra, contratos de venta y factores de conversión. Comparar esos componentes exige identificar que pertenecen al mismo origen, centro, destinatario y material.

El programa automatiza esa consolidación y presenta las excepciones para revisión. El diagnóstico del proceso manual debe confirmarse con los usuarios; el código no demuestra cuántas horas se consumían antes ni qué porcentaje de errores existía.

| Necesidad de negocio | Respuesta del programa | Utilidad esperada |
|---|---|---|
| Reunir información de distintas fuentes | Cruza cinco hojas del Excel de insumo | Menos búsquedas y cruces manuales |
| Comparar precios y costos | Separa material y flete, y convierte unidades compatibles | Comparaciones más consistentes |
| Encontrar registros incompletos | Asigna un semáforo de incidencias | Priorizar correcciones |
| Revisar márgenes de terceros | Calcula margen del material y clasifica rangos | Orientar la revisión comercial |
| Consultar varios CEDIS | Selecciona uno, varios o todos | Un mismo procedimiento de generación |
| Preparar información para análisis | Genera Excel, dashboard y archivos para Power BI | Facilitar seguimiento y consulta |

## 3. Para quién puede ser útil

Los siguientes son perfiles de uso propuestos, no roles con permisos implementados en la aplicación:

- **Responsables de precios y operación:** revisar cruces, importes, vigencias y datos faltantes.
- **Champions y responsables regionales:** consultar matrices por centro y detectar casos que requieren revisión.
- **Responsables nacionales:** priorizar rutas con alertas de margen.
- **Analistas y dirección:** consultar el resumen y analizar la base generada.

La herramienta no administra usuarios ni decide quién puede abrir cada archivo. Los permisos dependen de la carpeta y de la plataforma donde se comparta.

## 4. Información que utiliza

El insumo principal es el libro de extracción de datos de agregados incluido junto al programa. El motor espera estas cinco hojas con sus columnas correspondientes:

| Hoja del insumo | Contenido que utiliza | Pregunta que ayuda a responder |
|---|---|---|
| `PVTA_MAT VK13` | Precio de venta del material, organización de ventas, origen, centro, destinatario, unidad y vigencia | ¿A qué precio está registrado el material para esta combinación? |
| `PVTA_FTE VK13` | Importe de flete, condición y datos de la ruta | ¿Qué flete de venta corresponde? |
| `CONT_COMPRA TRAOPE` | Contrato de compra, costo total, componente de flete, unidad y vigencias | ¿Cuál es el costo de compra disponible? |
| `PESO_VOL` | Material, descripción y cantidad usada como factor volumétrico | ¿Cómo comparar toneladas y metros cúbicos? |
| `CONT_VTA ZSDD4501` | Referencia de contrato de venta, unidad y precio | ¿Qué contrato de venta se relaciona con la ruta? |

También utiliza un catálogo local (`catalogos_maestros_jefa.pkl`) para completar nombres de centros y destinos. Este catálogo no es una consulta en vivo: su actualización es un proceso separado.

**Dependencia clave:** la calidad de la matriz depende de la integridad, actualización y estructura del archivo de entrada. Un archivo generado correctamente no demuestra, por sí solo, que cada dato comercial sea correcto.

## 5. Cómo funciona, paso a paso

1. **Detecta el archivo de entrada.** La interfaz busca el insumo en la carpeta del programa y obtiene la lista de CEDIS.
2. **Permite actualizar las consultas del Excel.** La opción identificada como sincronización Snowflake abre Excel mediante automatización de Windows, ejecuta `RefreshAll`, espera las consultas y guarda el libro.
3. **Recibe la selección del usuario.** Se eligen centros, filtro de contratos de compra, distribución de hojas y archivos a generar.
4. **Carga las cinco fuentes.** Puede reutilizar una caché local para acelerar lecturas posteriores.
5. **Normaliza identificadores y aplica filtros.** Prepara centros, materiales, orígenes y destinatarios para cruzarlos.
6. **Relaciona los registros.** La base de la matriz son los registros de precio del material que pasan los filtros; a cada uno se le agregan flete, compra, factor volumétrico y contrato de venta.
7. **Calcula indicadores y asigna alertas.** Determina modalidad, costo de material, margen y clasificación de revisión.
8. **Genera archivos.** Produce las versiones seleccionadas y, opcionalmente, la base y el proyecto local de Power BI.
9. **Permite distribuir por centro.** Una acción separada genera matrices individuales en una carpeta compartida, después de la confirmación del usuario.

### Diagrama para reconstruir en Canva

```text
Excel de extracción + catálogos locales
                  ↓
Selección de CEDIS y filtros
                  ↓
Cruce de material + flete + compra + contrato + unidades
                  ↓
Cálculo de margen y detección de excepciones
                  ↓
Matriz Master / versión resumida / base Power BI
                  ↓
Revisión humana y distribución controlada por CEDIS
```

### Qué significa la sincronización Snowflake

El código no utiliza un conector Python directo a Snowflake. Actualiza las conexiones que ya existen en el Excel. Por eso depende de Excel de escritorio, componentes de automatización de Windows y acceso/autenticación configurados en ese equipo.

La fecha de última sincronización es una referencia operativa. No debe presentarse como garantía de que todos los registros estén actualizados o como un servicio de datos en tiempo real. Si se trabaja con el Excel ya guardado, la matriz refleja esa versión del insumo.

## 6. Cómo relaciona la información

### Cruce principal

La clave principal combina:

**Origen (Ship From) + CEDIS + destinatario + material.**

El flete se busca mediante esa combinación exacta. Para el costo de compra, si no encuentra la clave completa, intenta una segunda combinación:

**Origen + CEDIS + material**, sin destinatario.

Esto amplía la cobertura del cruce de compras, pero exige revisar casos donde un costo general pueda no representar un acuerdo específico del cliente.

### Duplicados y cobertura

- El motor conserva un primer registro por determinadas claves de flete, compra y contrato.
- Antes de preparar los índices de compra, ordena los contratos por fecha final descendente cuando esa columna existe.
- No existe una resolución interactiva de todos los conflictos entre duplicados.
- El total que el dashboard llama “rutas” es el número de filas de la matriz; no debe interpretarse automáticamente como rutas logísticas únicas, clientes únicos o transacciones realizadas.
- Los materiales que no estén presentes en la base de precios filtrada no aparecen por el solo hecho de tener un contrato de compra.

## 7. Reglas y cálculos principales

### 7.1 Separación de material y flete de compra

Si el flete de compra es positivo y menor que el costo total:

```text
Costo del material = costo total de compra − flete de compra
```

Si esa condición no se cumple, el código conserva el costo total como costo del material. No conviene presentar la separación como infalible ante cualquier estructura de datos.

### 7.2 Peso volumétrico y comparación de unidades

El factor PV se obtiene dividiendo `Cant. UMB` entre 1,000. El código lo utiliza para convertir entre TN y M3:

- Venta en TN y compra en M3: costo comparable = costo de compra ÷ PV.
- Venta en M3 y compra en TN: costo comparable = costo de compra × PV.
- Misma unidad: mantiene el costo.

Si falta un PV válido en una conversión que lo necesita, no calcula el margen. El supuesto de unidades del insumo debe validarse con el responsable de datos; no es un convertidor universal de unidades.

### 7.3 Margen del material — MOP %

```text
Margen del material =
(precio de venta del material − costo comparable del material)
÷ precio de venta del material
```

**Ejemplo ficticio, comprobado con la función del programa:**

| Concepto | Valor ilustrativo |
|---|---:|
| Venta del material | $200/TN |
| Costo total de compra | $190/TN |
| Flete de compra | $20/TN |
| Costo puro del material | $170/TN |
| Margen del material | 15% |

El margen es `(200 − 170) ÷ 200 = 15%`.

Es un indicador del material; no representa utilidad neta, EBITDA, margen de todo el negocio ni rentabilidad ponderada por volumen. No incorpora todos los gastos operativos, impuestos o costos financieros.

### 7.4 Tratamiento por sociedad

| Valor que usa el código | Tratamiento implementado |
|---|---|
| `7100` | Clasifica como canteras propias/filial, fija MOP en 0% y marca autorización como no aplicable |
| `7180` y `7277` | Clasifica como terceros y aplica rangos de margen para revisión |
| Otros valores | Usa reglas auxiliares basadas en costo y nombre del origen; requiere validación del alcance |

El campo de salida “Sociedad” se alimenta de la columna `Org. Ventas` del precio del material. Antes de presentarlo como clasificación societaria oficial, hay que validar esta equivalencia con el área responsable.

El 0% de `7100` es una regla fijada por el programa, no una medición que demuestre rentabilidad real nula.

### 7.5 Rangos de revisión implementados

Para `7180` y `7277`:

| Margen calculado | Etiqueta que produce |
|---|---|
| Mayor que 8% | Autoriza: Champion |
| Desde 5% hasta 8%, incluidos ambos límites | Autoriza: Regional |
| Menor que 5% | Requiere revisión puntual con Nacional |
| Sin margen calculable | Pendiente de Costo TRAOPE |

**La herramienta clasifica; no obtiene ni registra una autorización real.** Los umbrales existen en el código, pero esta revisión no confirma su aprobación como política vigente. La etiqueta de costo pendiente también puede aparecer por otros impedimentos para calcular el margen.

### 7.6 Validaciones adicionales

- **Validación 1:** construye un importe de comparación a partir de material, flete, unidades y condición de expedición. Para TN/TN suma material y flete; en otras ramas utiliza PV y distingue recogido de entregado.
- **Validación 2:** compara costo TRAOPE menos Validación 1 para filial `7100`; diferencias menores a 0.05 se redondean a cero. El semáforo marca diferencia cuando el valor absoluto supera 1.
- **Modalidad:** identifica Entregado, Recogido o Entrega directa. Cuando falta una condición explícita, puede inferirla por presencia de flete.

Para una presentación ejecutiva basta explicar que son controles de consistencia. La aprobación de su interpretación contable/comercial corresponde al área responsable.

## 8. Alertas que puede mostrar

| Estado | Interpretación práctica |
|---|---|
| `SIN_MP` | Precio del material ausente o no positivo |
| `SIN_FLETE` | Falta flete positivo en una modalidad que lo exige |
| `SIN_COSTO` | No hay costo positivo para los casos de terceros contemplados |
| `SIN_PV` | Falta factor volumétrico en la validación que lo necesita |
| `DIFERENCIA` | En `7100`, la desviación supera el umbral implementado |
| `ALERTA_MARGEN` | Margen calculado menor a 5% en los casos evaluados |
| `DISCREPANCIA_ORG` | Se detecta una combinación específica de organización y clase de condición no admitida por la regla |
| `OK` | No se activó ninguna de las reglas anteriores |

El semáforo devuelve **la primera incidencia encontrada**, no una lista exhaustiva. `OK` significa “sin alerta bajo estas reglas”; no equivale a auditoría completa ni aprobación comercial.

Además, resalta ciertas fechas de contratos de compra de terceros próximas a vencer. La ventana implementada comprende aproximadamente 60 días antes y después de hoy, por lo que también puede señalar contratos recientemente vencidos.

## 9. Qué archivos entrega

| Entregable | Contenido real | Uso sugerido |
|---|---|---|
| Matriz Master | Datos de ruta, venta, compra, margen, validaciones, alertas y referencias de contrato; incluye Dashboard | Análisis y revisión interna |
| Archivo denominado Cliente Final | Versión de 21 columnas, con datos de ruta, venta, costos de compra y margen visibles | Consulta interna hasta corregir o aprobar su alcance de distribución |
| Base Power BI | Excel con la hoja `Data_Agregados` y los campos de la matriz | Base de análisis |
| Proyecto Power BI `.pbip` | Archivos de reporte y modelo generados localmente | Apertura y validación posterior en Power BI Desktop |
| Matrices por CEDIS | Un archivo por centro en la carpeta elegida, más un manifiesto de publicación | Distribución operativa con permisos administrados fuera del programa |

Los archivos normales se guardan en `_salidas_integradas`, con nombres que incorporan selección y fecha/hora. El proyecto Power BI se escribe en `PowerBI_Project`.

La distribución puede ser consolidada, por CEDIS, por sociedad o híbrida. En Master, el modo híbrido incluye una matriz global y hojas por centro; en Cliente Final, ese modo termina en una hoja consolidada.

La publicación por CEDIS utiliza nombres fijos como `Matriz_Precios_Dxxx.xlsx`, por lo que una nueva publicación reemplaza la anterior en esa ubicación. El manifiesto registra fecha, emisor, carpeta y cantidades; no constituye un historial inmutable de autorizaciones.

## 10. Qué muestra el dashboard

- Cantidad de registros analizados, presentada como rutas.
- Separación de registros de terceros y filial.
- Promedio del margen del material.
- Cantidad y proporción de registros clasificados para Champion, Regional y Nacional.
- Top de materiales por margen promedio.
- Tabla de revisión de rutas y excepciones.

**Precisión necesaria:** el promedio de margen se calcula con una media aritmética. Aunque la tarjeta dice “Ponderado sobre material puro”, no hay ponderación por toneladas, ingresos o volumen. Si no hay registros de terceros, el cálculo puede utilizar el conjunto general. Si no hay márgenes válidos, el indicador puede mostrarse en cero.

Los porcentajes por nivel pueden no sumar 100% si hay registros pendientes de costo. Para Canva, describe este indicador como **promedio simple del margen de los registros calculables** y muestra aparte los pendientes.

## 11. Beneficios esperados y cómo demostrarlos

| Beneficio propuesto | Evidencia que conviene levantar |
|---|---|
| Menor tiempo de preparación | Minutos del proceso manual frente a minutos con la herramienta para el mismo alcance |
| Mayor consistencia de cruces | Muestra de claves, precios, fletes y costos conciliada contra el origen |
| Mejor visibilidad de excepciones | Cantidad de incidencias detectadas, revisadas y resueltas |
| Consulta por centro más sencilla | Tiempo de búsqueda y valoración de usuarios del piloto |
| Disponibilidad de base analítica | Apertura y conciliación de Excel y Power BI con la misma selección |

Fórmula sugerida para medir ahorro de tiempo:

```text
Reducción de tiempo (%) = (tiempo manual − tiempo con herramienta) ÷ tiempo manual × 100
```

Hasta contar con una medición comparable, utiliza “busca reducir”, “permite consolidar” o “facilita la revisión”. Evita afirmar “ahorra 80%”, “elimina errores” o “mejora el margen” sin evidencia.

## 12. Alcance y pendientes que deben quedar claros

### Hallazgos concretos de esta versión

1. **Cliente Final contiene costos y margen visibles.** Las columnas R, S, T y U contienen costo total, flete de compra, costo del material y MOP. Esto contradice mensajes que afirman que están protegidos. La prueba con datos ficticios confirmó 21 columnas y ninguna oculta. No describir esta salida como sanitizada para clientes externos.
2. **Los filtros no equivalen a “vigente al día de hoy”.** Material y flete se filtran por fechas abiertas `99991231`; contratos de venta, cuando está la columna, por fecha final desde `20291231`. Compra ofrece desde `20240101` —incluye fechas no interpretables—, desde `20291231` o todos. Pueden excluirse acuerdos vigentes con otro fin de validez o incluirse compras ya vencidas.
3. **El promedio del dashboard es simple.** La etiqueta “ponderado” no refleja la fórmula.
4. **Los permisos de publicación son externos.** Crear una subcarpeta por CEDIS no concede ni restringe acceso automáticamente.
5. **Power BI está generado como proyecto local.** Falta comprobar apertura, visuales, medidas y actualización en Desktop. No hay publicación automática demostrada en Power BI Service.
6. **Los errores de exportación Power BI se registran como advertencias.** Una generación exitosa de Excel no garantiza que también se haya creado correctamente el proyecto.
7. **La actualización depende del Excel y del equipo.** No es una integración independiente de Office ni una conexión continua garantizada.
8. **Existen dependencias de configuración local.** La recompilación del catálogo tiene una ruta de otro equipo como valor predeterminado; debe parametrizarse para mantenimiento compartido. El repositorio contiene el catálogo ya compilado.

### Afirmaciones recomendadas y afirmaciones a evitar

| Puedes decir | Evita decir |
|---|---|
| Consolida cinco fuentes en una matriz | Integra cualquier archivo de Excel |
| Calcula el margen del material | Calcula toda la rentabilidad del negocio |
| Clasifica registros según reglas programadas | Autoriza automáticamente los precios |
| Actualiza las consultas del Excel cuando el entorno lo permite | Está conectado en tiempo real a Snowflake |
| Genera una base y un proyecto para Power BI | Ya está desplegado y validado en Power BI |
| Produce archivos individuales por CEDIS | Cada usuario solo puede acceder a su CEDIS |
| Identifica incidencias según reglas definidas | Garantiza cero errores |
| La versión resumida requiere revisar su contenido sensible | Cliente Final oculta o elimina todos los costos |

## 13. Guion de 10 diapositivas para Canva

Cada diapositiva debe tener una conclusión principal, hasta tres ideas de apoyo y una evidencia visual. Los textos siguientes pueden copiarse como punto de partida.

### 1 — Una matriz para revisar precios, costos y margen

**Texto:** “Consolidación de información comercial de agregados por CEDIS, ruta y material”.

**Visual:** título, nombre del proyecto, fecha y responsable.  
**Qué explicar:** el objetivo es reunir información para decidir y revisar; no sustituir la aprobación comercial.

### 2 — La información está distribuida en varias fuentes

**Texto:** “Material, flete, compra y contratos deben relacionarse para evaluar una misma operación”.

**Visual:** cinco tarjetas, una por hoja de entrada.  
**Qué explicar:** antes de calcular un margen hay que asegurar que se está comparando la misma combinación y unidad. No incluir tiempos históricos sin medición.

### 3 — El programa automatiza la consolidación

**Texto:** “Seleccionar CEDIS → cruzar información → calcular → revisar excepciones → generar matrices”.

**Visual:** flujo horizontal de cinco pasos.  
**Qué explicar:** el usuario define el alcance; el programa aplica cruces y reglas repetibles.

### 4 — Separa material y flete para comparar costos

**Texto:** “El margen se calcula sobre el material, con conversión TN/M3 cuando corresponde”.

**Visual:** ejemplo ficticio: venta $200, costo material $170, margen 15%.  
**Qué explicar:** el indicador no es utilidad neta. Rotular el ejemplo como ilustrativo.

### 5 — Las alertas ayudan a priorizar la revisión

**Texto:** “Datos faltantes, diferencias de costo y márgenes bajos se señalan para revisión”.

**Visual:** tarjetas con tres ejemplos: Sin flete, Sin costo y Alerta de margen.  
**Qué explicar:** el semáforo muestra la primera incidencia; no garantiza que sea la única.

### 6 — Los rangos orientan el nivel de revisión

**Texto:** “Más de 8%: Champion. De 5% a 8%: Regional. Menos de 5%: revisión Nacional”.

**Visual:** tres franjas de color, con límites escritos.  
**Qué explicar:** son reglas de esta versión, pendientes de ratificación por el dueño del proceso. La aplicación no registra aprobaciones.

### 7 — Entregables para consulta y análisis

**Texto:** “Matriz Master con dashboard, archivos por centro y base para Power BI”.

**Visual:** tres miniaturas o esquemas de archivo.  
**Qué explicar:** el proyecto Power BI necesita validación en Desktop; las versiones actuales con costos se mantienen en el ámbito interno.

### 8 — Beneficios que se medirán en el piloto

**Texto:** “Tiempo de preparación, consistencia de cruces y atención de excepciones”.

**Visual:** tabla con indicador, medición inicial y resultado del piloto, dejando pendientes los valores desconocidos.  
**Qué explicar:** el ahorro y la mejora deben demostrarse con el mismo conjunto de datos y usuarios.

### 9 — Condiciones para una implementación confiable

**Texto:** “Confirmar reglas, validar vigencias y costos, corregir la salida externa y comprobar Power BI”.

**Visual:** cuatro pendientes con responsable y evidencia de cierre.  
**Qué explicar:** reconocer las diferencias encontradas entre etiquetas y comportamiento permite plantear un piloto realista.

### 10 — Siguiente paso: piloto controlado

**Texto:** “Probar con un conjunto representativo de CEDIS y conciliar resultados antes de ampliar la distribución”.

**Visual:** preparación → prueba → conciliación → decisión de despliegue.  
**Qué explicar:** solicitar responsables de reglas y datos, selección del piloto y criterios de aceptación. Es una propuesta de siguiente paso, no un compromiso ya acordado.

## 14. Sugerencias visuales para la presentación

- Formato 16:9, fondo claro y un mensaje principal por diapositiva.
- Usa azul oscuro, blanco y un acento rojo; los colores de alertas deben acompañarse de texto.
- Destina las tablas extensas y la explicación de filtros al anexo.
- Para capturas, selecciona fragmentos legibles y usa datos ficticios o autorizados para la audiencia.
- No uses una captura del dashboard como prueba de sincronización reciente: incluye la fecha real del insumo y el filtro utilizado.
- Presenta los beneficios esperados en lenguaje cualitativo hasta contar con mediciones.

## 15. Preguntas que puede hacer la dirección

**¿Actualiza precios en SAP?**  
No en el flujo revisado. Consolida y analiza información del archivo de entrada.

**¿Reemplaza a quien autoriza?**  
No. Produce una clasificación según rangos; la decisión y su registro quedan fuera de esta aplicación.

**¿Cuánto tiempo ahorra?**  
No hay medición documentada en esta revisión. Debe compararse el proceso manual y automatizado con el mismo alcance.

**¿Podemos compartir Cliente Final con un cliente?**  
Esta versión mantiene costos de compra y margen visibles. Primero se debe corregir su contenido o aprobar expresamente la información que se compartirá.

**¿La información siempre está actualizada?**  
Depende del Excel y del éxito de sus conexiones. La generación también puede usar datos previamente guardados.

**¿Power BI ya está listo para uso corporativo?**  
El código genera archivos de proyecto. Falta validar su apertura y funcionamiento en el entorno objetivo, además de cualquier despliegue posterior.

**¿Qué necesitamos para dar el siguiente paso?**  
Ratificar reglas, conciliar una muestra, revisar la salida para cada audiencia y medir el piloto.

## 16. Glosario breve

| Término | Significado en esta herramienta |
|---|---|
| CEDIS | Centro de distribución usado para seleccionar y separar información |
| Ship From | Clave del origen de suministro |
| Destinatario / destino | Identificador del receptor asociado a la combinación comercial |
| MP | Material o materia prima en los campos de precio/costo |
| PV | Factor de peso volumétrico utilizado en conversiones |
| TN / M3 | Toneladas / metros cúbicos |
| MOP % | Etiqueta del programa para el margen porcentual del material |
| VK13 | Referencia de las fuentes de condiciones de precio de venta |
| TRAOPE | Identificador de la fuente de contratos y costos de compra utilizada por el programa |
| ZSDD4501 | Identificador de la fuente de contratos de venta utilizada |
| Caché | Copia local que evita releer todo el Excel en cada ejecución |
| PBIP | Archivos del proyecto local generado para Power BI |

## 17. Referencias para comprobar esta explicación

| Tema | Archivo y funciones |
|---|---|
| Interfaz, opciones y actualización del Excel | [Lanzador_CEMEX.pyw](Lanzador_CEMEX.pyw): `construir_interfaz`, `_hilo_sincronizar_snowflake`, `ejecutar_motor` |
| Hojas, filtros y cruces | [matriz_integrada.py](matriz_integrada.py): `cargar_excel`, `procesar_datos` |
| Cálculos y alertas | [matriz_integrada.py](matriz_integrada.py): `calc_mop`, `calc_validacion1`, `calc_validacion2`, `eval_autorizacion`, `eval_semaforo` |
| Dashboard y columnas reales | [matriz_integrada.py](matriz_integrada.py): `construir_dashboard_ejecutivo`, `_poblar_hoja_cliente_final`, `poblar_hoja_matriz` |
| Archivos y publicación por centro | [matriz_integrada.py](matriz_integrada.py): `escribir_excel`, `publicar_matrices_champions` |
| Modelo y reporte Power BI | [build_powerbi_pbip.py](build_powerbi_pbip.py): `crear_proyecto_pbip` |
| Catálogos auxiliares | [extraer_catalogos_jefa.py](extraer_catalogos_jefa.py): `cargar_catalogos`, `compilar_catalogos` |

Este README documenta la versión revisada. No certifica reglas corporativas, exactitud de datos productivos ni compatibilidad de Power BI. Si cambia el código, deben revisarse especialmente los filtros, las fórmulas, las columnas entregadas y los mensajes usados en la presentación.
