package cl.duoc.cordillera.infrastructure.rest;

import jakarta.ws.rs.GET;
import jakarta.ws.rs.Path;
import jakarta.ws.rs.PathParam;
import jakarta.ws.rs.Produces;
import jakarta.ws.rs.core.MediaType;
import org.eclipse.microprofile.rest.client.inject.RegisterRestClient;
import java.util.List;

/**
 * Cliente REST declarativo utilizando MicroProfile Rest Client para la comunicación síncrona con el MS-KPIs.
 * Se asocia con la configuración 'quarkus.rest-client.ms-kpis-api.url' en application.properties.
 */
@RegisterRestClient(configKey = "ms-kpis-api")
@Path("/api/kpis")
@Produces(MediaType.APPLICATION_JSON)
public interface KpiServiceClient {

    /**
     * Consulta síncrona de emergencia para obtener la información de un KPI específico en MS-KPIs.
     *
     * @param codigo El código único de identificación del KPI.
     * @return DTO con la información y valor actual del KPI.
     */
    @GET
    @Path("/{codigo}")
    KpiDto getKpiByCodigo(@PathParam("codigo") String codigo);

    /**
     * Recupera el listado completo de todos los KPIs registrados en MS-KPIs.
     *
     * @return Lista de KPIs calculados.
     */
    @GET
    List<KpiDto> getAllKpis();

    /**
     * Representación de los datos de un KPI expuestos por el microservicio MS-KPIs.
     */
    class KpiDto {
        public String kpiCodigo;
        public String nombre;
        public Double valor;
        public String descripcion;
        public String categoria;

        public KpiDto() {}

        public KpiDto(String kpiCodigo, String nombre, Double valor, String descripcion, String categoria) {
            this.kpiCodigo = kpiCodigo;
            this.nombre = nombre;
            this.valor = valor;
            this.descripcion = descripcion;
            this.categoria = categoria;
        }
    }
}
