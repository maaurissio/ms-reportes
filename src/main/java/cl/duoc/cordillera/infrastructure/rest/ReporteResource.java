package cl.duoc.cordillera.infrastructure.rest;

import cl.duoc.cordillera.domain.model.Reporte;
import cl.duoc.cordillera.application.service.ReporteService;
import jakarta.inject.Inject;
import jakarta.transaction.Transactional;
import jakarta.ws.rs.*;
import jakarta.ws.rs.core.MediaType;
import jakarta.ws.rs.core.Response;
import java.util.List;
import java.util.Map;

/**
 * Recurso REST que expone los endpoints necesarios para interactuar con el BFF (Backend For Frontend)
 * y otros clientes. Proporciona consultas de KPIs, esquemas de dashboard y descargas de PDF/Excel.
 */
@Path("/api/reportes")
@Produces(MediaType.APPLICATION_JSON)
@Consumes(MediaType.APPLICATION_JSON)
public class ReporteResource {

    @Inject
    ReporteService reporteService;

    /**
     * Endpoint para consultar el esquema de datos consolidado para la construcción de Dashboards.
     *
     * @return El mapa del esquema de datos interpretado por el BFF.
     */
    @GET
    @Path("/dashboard")
    public Response getDashboardSchema() {
        Map<String, Object> schema = reporteService.buildDashboardSchema();
        return Response.ok(schema).build();
    }

    /**
     * Endpoint para consultar los detalles y valor consolidado de un KPI por su código.
     * Intenta localmente y, si no existe, hace fallback síncrono al MS-KPIs.
     *
     * @param codigo Código identificador del KPI.
     * @return El reporte con el valor del KPI, o 404 si no se encontró en ningún lado.
     */
    @GET
    @Path("/kpis/{codigo}")
    public Response getKpi(@PathParam("codigo") String codigo) {
        Reporte reporte = reporteService.getOrFetchKpi(codigo);
        if (reporte == null) {
            return Response.status(Response.Status.NOT_FOUND)
                    .entity(Map.of("error", "No se pudo recuperar el KPI con código: " + codigo))
                    .build();
        }
        return Response.ok(reporte).build();
    }

    /**
     * Endpoint para recuperar todos los reportes y datos consolidados en la base de datos local.
     *
     * @return Lista completa de reportes guardados.
     */
    @GET
    public List<Reporte> getAllReportes() {
        return Reporte.listAll();
    }

    /**
     * Endpoint para crear un nuevo reporte (KPI consolidado) en la base de datos local.
     *
     * @param reporte Datos del reporte a crear.
     * @return El reporte creado con su ID asignado.
     */
    @POST
    @Transactional
    public Response createReporte(Reporte reporte) {
        if (reporte.kpiCodigo == null || reporte.kpiCodigo.isBlank()) {
            return Response.status(Response.Status.BAD_REQUEST)
                    .entity(Map.of("error", "El campo kpiCodigo es obligatorio"))
                    .build();
        }
        reporte.id = null;
        reporte.fechaCreacion = java.time.LocalDateTime.now();
        reporte.fechaActualizacion = java.time.LocalDateTime.now();
        reporte.persist();
        return Response.status(Response.Status.CREATED).entity(reporte).build();
    }

    @DELETE
    @Path("/{id}")
    @Transactional
    public Response deleteReporte(@PathParam("id") Long id) {
        boolean deleted = Reporte.deleteById(id);
        if (!deleted) {
            return Response.status(Response.Status.NOT_FOUND)
                    .entity(Map.of("error", "Reporte con id " + id + " no encontrado"))
                    .build();
        }
        return Response.noContent().build();
    }

    @DELETE
    @Transactional
    public Response deleteAllReportes() {
        long count = Reporte.deleteAll();
        return Response.ok(Map.of("eliminados", count)).build();
    }

    /**
     * Endpoint para descargar el reporte gerencial consolidado en formato de Excel real.
     *
     * @return Response con el archivo adjunto Excel binario.
     */
    @GET
    @Path("/export/excel")
    @Produces("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    public Response exportExcel() {
        try {
            byte[] bytes = reporteService.exportToExcel();
            return Response.ok(bytes)
                    .header("Content-Disposition", "attachment; filename=\"reporte_kpis.xlsx\"")
                    .build();
        } catch (Exception e) {
            return Response.serverError()
                    .entity(Map.of("error", "Error interno al generar el archivo Excel: " + e.getMessage()))
                    .type(MediaType.APPLICATION_JSON)
                    .build();
        }
    }

    /**
     * Endpoint para descargar el reporte gerencial consolidado en formato de PDF real.
     *
     * @return Response con el archivo adjunto PDF binario.
     */
    @GET
    @Path("/export/pdf")
    @Produces("application/pdf")
    public Response exportPdf() {
        try {
            byte[] bytes = reporteService.exportToPdf();
            return Response.ok(bytes)
                    .header("Content-Disposition", "attachment; filename=\"reporte_kpis.pdf\"")
                    .build();
        } catch (Exception e) {
            return Response.serverError()
                    .entity(Map.of("error", "Error interno al generar el archivo PDF: " + e.getMessage()))
                    .type(MediaType.APPLICATION_JSON)
                    .build();
        }
    }
}
