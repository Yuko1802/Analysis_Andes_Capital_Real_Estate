[README.md](https://github.com/user-attachments/files/36083709/README.md)
# 🏠 Andes Capital Real Estate — Dashboard de Ventas en Power BI

- **Autora:** Yuko Murayama
- **Herramienta:** Power BI Desktop (DAX + Power Query)
- **Periodo analizado:** enero 2023 – diciembre 2024

Dashboard interactivo para analizar el desempeño comercial de una inmobiliaria con operaciones en **Ciudad de México** y **Bogotá**: ingresos, canales de venta, segmentos de clientes, evolución en el tiempo y recurrencia de compra mediante análisis de cohortes.

---

## 📁 Contenido del repositorio

| Archivo / carpeta | Descripción |
|---|---|
| `proyecto10_yuko_murayama.pbix` | Archivo de Power BI con el modelo, las medidas y el dashboard |
| `proyecto10_yuko_murayama.ipynb` | Notebook del proyecto con el resumen ejecutivo |
| `*.png` | Capturas del dashboard y del modelo de datos |
| `README.md` | Documentación del proyecto |

---

## 📊 Fuentes de datos

| Tabla | Tipo | Registros | Clave |
|---|---|---|---|
| `hecho_ventas_propiedades` | Hechos | 8,500 ventas | `id_venta` |
| `dim_clientes` | Dimensión | 3,500 clientes | `id_cliente` |
| `dim_propiedades` | Dimensión | 8,000 propiedades | `id_propiedad` |
| `dim_fecha` | Dimensión (calculada en DAX) | 731 días | `Date` |

---

## 🧹 Paso 1: Limpieza de datos (Power Query)

**Tipos de datos**
- `fecha_venta` → **Fecha**
- `precio_venta`, `monto_comision`, `precio_publicado` → **numéricos / moneda**; `habitaciones`, `tamano_m2` → **número entero**
- `porcentaje_comision` → **Porcentaje** (los valores originales venían en decimal, ej. 0.0473 = 4.73%)
- Las claves (`id_venta`, `id_cliente`, `id_propiedad`) se mantienen como **texto** en todas las tablas para que las relaciones coincidan

**Valores nulos**
- El perfil de columnas sobre el **conjunto de datos completo** muestra **100% de valores válidos, 0% errores y 0% vacíos** en las tres tablas, así que no fue necesario eliminar ni imputar registros.
- Los valores 0 en `habitaciones` corresponden a propiedades comerciales y se mantienen porque son válidos.

**Duplicados**
- `dim_clientes`: la **fila de encabezados del archivo se había cargado como un registro**. Se eliminó con *Quitar filas superiores*. Tras la corrección, `id_cliente` tiene **3,500 valores distintos y únicos**.
- `dim_propiedades`: `id_propiedad` tiene **8,000 valores distintos y únicos**.
- `hecho_ventas_propiedades`: `id_venta` tiene **8,500 valores distintos y únicos**. `id_cliente` e `id_propiedad` se repiten porque son claves foráneas: un cliente puede comprar varias veces y una propiedad puede revenderse.
- Observación: 361 clientes y 2,777 propiedades no registran ventas; se mantienen como parte del catálogo.

---

## 📅 Paso 2: Tabla calendario

```DAX
dim_fecha =
VAR MinD = DATE(YEAR(MIN(hecho_ventas_propiedades[fecha_venta])), 1, 1)
VAR MaxD = DATE(YEAR(MAX(hecho_ventas_propiedades[fecha_venta])), 12, 31)
RETURN
ADDCOLUMNS(
    CALENDAR(MinD, MaxD),
    "Año", YEAR([Date]),
    "Mes Numero", MONTH([Date]),
    "Mes", FORMAT([Date], "MMMM", "es-ES"),
    "Año-Mes", FORMAT([Date], "YYYY-MM")
)
```

- El rango es **dinámico**: se calcula a partir de la fecha mínima y máxima de ventas y se ajusta a años completos, como requieren las funciones de inteligencia de tiempo.
- Se agregó la columna `Trimestre = "T" & QUARTER(dim_fecha[Date])`.
- `Mes` se ordena por `Mes Numero` y la tabla está **marcada como tabla de fechas**.

---

## 🧩 Paso 3: Modelo de datos (esquema estrella)

![Modelo de datos](modelo.png)

| Dimensión (1) | Tabla de hechos (*) | Cardinalidad | Filtro | Estado |
|---|---|---|---|---|
| `dim_clientes[id_cliente]` | `hecho_ventas_propiedades[id_cliente]` | 1:* | Simple | Activa |
| `dim_propiedades[id_propiedad]` | `hecho_ventas_propiedades[id_propiedad]` | 1:* | Simple | Activa |
| `dim_fecha[Date]` | `hecho_ventas_propiedades[fecha_venta]` | 1:* | Simple | Activa |

Las medidas DAX están organizadas en una tabla independiente (`Medidas`).

---

## 📐 Paso 4: Medidas DAX

### 4.1 Medidas base
```DAX
Ingreso Total = SUM(hecho_ventas_propiedades[precio_venta])
Cantidad de Ventas = COUNTROWS(hecho_ventas_propiedades)
Ticket Promedio = DIVIDE([Ingreso Total], [Cantidad de Ventas])
Comision Total = SUM(hecho_ventas_propiedades[monto_comision])
```

### 4.2 Medidas con contexto de filtro (participación %)
`CALCULATE` + `ALL` elimina el filtro de la dimensión en el denominador, mientras el numerador conserva el filtro de la categoría.
```DAX
% Part. Tipo Propiedad =
DIVIDE([Ingreso Total], CALCULATE([Ingreso Total], ALL(dim_propiedades[Tipo_Propiedad])))

% Part. Canal Venta =
DIVIDE([Ingreso Total], CALCULATE([Ingreso Total], ALL(hecho_ventas_propiedades[Canal Venta])))

% Part. Segmento Cliente =
DIVIDE([Ingreso Total], CALCULATE([Ingreso Total], ALL(dim_clientes[segmento_cliente])))

% Part. Ciudad =
DIVIDE([Ingreso Total], CALCULATE([Ingreso Total], ALL(dim_propiedades[ciudad])))
```
Se usan como **tooltips** en los gráficos y como columna en la tabla de tipos de propiedad.

### 4.3 Inteligencia de tiempo
```DAX
Ingreso AA = CALCULATE([Ingreso Total], SAMEPERIODLASTYEAR(dim_fecha[Date]))
% Crec. YoY = DIVIDE([Ingreso Total] - [Ingreso AA], [Ingreso AA])
Ingreso YTD = TOTALYTD([Ingreso Total], dim_fecha[Date])
Ingreso YTD AA = CALCULATE([Ingreso YTD], SAMEPERIODLASTYEAR(dim_fecha[Date]))

Crec. YoY 2024 vs 2023 =
VAR UltimoAnio = MAX(dim_fecha[Año])
VAR Actual = CALCULATE([Ingreso Total], dim_fecha[Año] = UltimoAnio)
VAR Anterior = CALCULATE([Ingreso Total], dim_fecha[Año] = UltimoAnio - 1)
RETURN DIVIDE(Actual - Anterior, Anterior)
```

### 4.4 Cohortes (columnas calculadas en `hecho_ventas_propiedades`)
```DAX
Primera Compra Cliente =
CALCULATE(
    MIN(hecho_ventas_propiedades[fecha_venta]),
    ALLEXCEPT(hecho_ventas_propiedades, hecho_ventas_propiedades[id_cliente])
)

Mes Cohorte = FORMAT(hecho_ventas_propiedades[Primera Compra Cliente], "YYYY-MM")
Mes Venta = FORMAT(hecho_ventas_propiedades[fecha_venta], "YYYY-MM")
```
Como análisis adicional se calculó la **retención trimestral** por cohorte (`% Retencion Trimestral`).

---

## 📊 Paso 5: Estructura del reporte

### 1️⃣ Desempeño General (Overview ejecutivo)
KPIs (Ingreso Total, Cantidad de Ventas, Ticket Promedio, Comisión Total, Clientes Únicos, Crecimiento YoY), ingreso por ciudad, ingreso por barrio (Top 10) y tendencia mensual 2023–2024.

![Desempeño General](desempeno_general.png)

### 2️⃣ Análisis Comercial
Número de compras por segmento, ingreso por canal de venta, tabla por tipo de propiedad con **formato condicional tipo semáforo** 🔴🟡🟢 y matriz canal × tipo. Los gráficos incluyen tooltips con las medidas de participación.

![Análisis Comercial](analisis_comercial.png)

### 3️⃣ Análisis Temporal
Comparación 2024 vs 2023: ingreso mensual, por trimestre y acumulado (YTD).

![Análisis Temporal](analisis_temporal.png)

### 4️⃣ Cohorte de Clientes
Clientes recurrentes vs. una sola compra, distribución de compras por cliente, retención trimestral, ingreso por cohorte y **matriz de cohortes** (Mes Cohorte × Mes Venta).

![Cohorte de Clientes](cohorte_clientes.png)

---

## 📝 Paso 6: Resumen ejecutivo

### Hallazgos clave
- En el periodo 2023–2024, el ingreso total fue de **$6,012.5 millones**, generado por **8,500 ventas** a **3,139 clientes**.
- El tipo de propiedad que genera más ingreso es **Casa** (**$2,241 M, 37.3%**). **Departamento** lidera en volumen (60% de las ventas, pero con el ticket más bajo: $362 mil) y **Comercial** en ticket promedio (**$1.8 M**): con solo 12.6% de las ventas aporta el 32.0% del ingreso.
- La ciudad con mayor ingreso es **Ciudad de México** (**$3,242 M, 53.9%**), contra Bogotá ($2,770 M, 46.1%). El barrio con mayor ingreso es Reforma ($362 M).
- El canal con mayor ingreso es **Corredor** (**$4,380 M, 72.8%**), con una proporción constante en todos los tipos de propiedad. Pero el canal **Directo** es más eficiente en costo: su comisión promedio es de **1.5%**, contra **4.0%** de los corredores.

### Métricas principales
| Métrica | Valor |
|---|---|
| Ingreso Total | $6,012.5 M |
| Cantidad de Ventas | 8,500 |
| Ticket Promedio | $707.4 mil |
| Comisión Total | $200.6 M (3.3% efectiva) |
| Clientes únicos | 3,139 |
| Crecimiento YoY | +11.1% |

### Insights accionables
- El segmento **Primera vez** concentra la mayor parte del ingreso (**62.9%**) y de las compras (62.4%). El ticket promedio es similar en los tres segmentos (~$690–715 mil), así que la diferencia entre ellos está en el **volumen** de compras y no en el valor: incluso **Alto patrimonio** tiene el ticket más bajo.
- La recompra es alta: **77.1% de los clientes compró más de una vez** (2.7 propiedades en promedio; lo más común es comprar 2 veces). Las cohortes mantienen entre **22% y 34%** de clientes activos en cada trimestre posterior, sin caída con la antigüedad. La cohorte **2023-T1** sigue en 31.8% siete trimestres después, y **2024-T1** tuvo el mayor retorno en su primer trimestre (33.7%).
- La **captación de clientes nuevos disminuye** (de ~370 compras de nuevos clientes por mes en mar–abr 2023 a ~110 en dic 2023). El crecimiento depende cada vez más de las **recompras**.
- Las ventas crecieron **11.1% YoY** en ingreso ($3,164.8 M vs $2,847.7 M) y **10.1%** en número de ventas, impulsadas por **volumen** más que por precio (ticket +0.9%). 2024 superó a 2023 en los 4 trimestres, con el mayor avance en T3 (+17%).
- Hay **estacionalidad** marcada: picos en marzo–abril y septiembre–noviembre, y valles en enero–febrero y mayo–agosto.

### Recomendaciones estratégicas
1. **Priorizar la comercialización de Casas**, que generan el mayor ingreso, e **impulsar las propiedades Comerciales**: con poco volumen aportan un tercio del ingreso gracias a su ticket alto.
2. **Mantener el canal Corredor**, que genera 73% del ingreso, y al mismo tiempo **hacer crecer el canal Directo**: su comisión es 2.5 puntos menor, así que cada $100 M que se vendan por canal directo en lugar de corredor ahorran ~$2.5 M en comisiones.
3. **Reforzar la captación de clientes nuevos**, porque viene en descenso. Una opción son programas de referidos aprovechando la alta tasa de recompra de la base actual.
4. **Implementar estrategias de retención** para convertir a los **718 clientes de una sola compra** (23%), con seguimiento después de la primera compra, sobre todo en el segmento Primera vez.
5. **Planear campañas antes de los picos** (marzo y septiembre) y promociones en temporada baja, donde 2024 ya mostró los mayores avances (+20–27% en mayo, julio y agosto).

---

## ▶️ Cómo abrir el proyecto
1. Descarga `proyecto10_yuko_murayama.pbix`.
2. Ábrelo con **Power BI Desktop** (gratuito para Windows).
3. Navega entre las páginas con los botones superiores. En el escritorio de Power BI, usa **Ctrl + clic** sobre los botones.

