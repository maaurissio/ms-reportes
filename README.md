# MS-REPORTES

Microservicio de Reportes para la **Plataforma de Monitoreo Inteligente - Grupo Cordillera**.

## Descripción

MS-REPORTES expone endpoints REST para que el BFF consulte KPIs, construya dashboards y exporte reportes en formato PDF/Excel. Se comunica de forma síncrona con **MS-KPIs** para obtener indicadores cuando no están en su base de datos local.

## Stack

- **Java 21** + **Quarkus 3.34.5**
- **PostgreSQL** (base de datos `reportes_db`)
- **Hibernate ORM con Panache** (Active Record)
- **MicroProfile Rest Client** (comunicación con MS-KPIs)
- **Apache POI** (exportación Excel)
- **OpenPDF** (exportación PDF)

## Endpoints

| Método | Ruta | Descripción |
|--------|------|-------------|
| `GET` | `/api/reportes` | Lista todos los reportes |
| `POST` | `/api/reportes` | Crea un nuevo reporte en la BD |
| `GET` | `/api/reportes/kpis/{codigo}` | Consulta KPI con fallback a MS-KPIs |
| `GET` | `/api/reportes/dashboard` | Esquema del dashboard |
| `GET` | `/api/reportes/export/excel` | Exportar a Excel |
| `GET` | `/api/reportes/export/pdf` | Exportar a PDF |

## Ejecutar en desarrollo

```shell script
./mvnw quarkus:dev
```

La aplicación queda en `http://localhost:8084`. Swagger UI en `http://localhost:8084/swagger-ui`.

## Empaquetar y ejecutar

```shell script
./mvnw package
java -jar target/quarkus-app/quarkus-run.jar
```

## Configuración

Las propiedades principales están en `src/main/resources/application.properties`:

- Puerto: `8084`
- PostgreSQL: `reportes_db` (DevServices automático en dev/test con imagen `postgres:16`)
- MS-KPIs: `http://localhost:8085`

> Este microservicio sigue la estructura del **ArchetypeGrupoCordillera** para homogeneizar la configuración entre todos los microservicios del equipo.
