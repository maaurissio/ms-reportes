package cl.duoc.cordillera;

import io.quarkus.test.junit.QuarkusTest;
import org.junit.jupiter.api.Test;

import static io.restassured.RestAssured.given;
import static org.hamcrest.CoreMatchers.notNullValue;
import static org.hamcrest.CoreMatchers.is;

/**
 * Pruebas unitarias de integración utilizando QuarkusTest para verificar el correcto funcionamiento
 * de los endpoints expuestos en ReporteResource.
 */
@QuarkusTest
class ReporteResourceTest {

    @Test
    void testDashboardEndpoint() {
        given()
          .when().get("/api/reportes/dashboard")
          .then()
             .statusCode(200)
             .body("titulo", is("Plataforma de Monitoreo Gerencial - Universidad Cordillera"))
             .body("kpis", notNullValue());
    }

    @Test
    void testExcelExportEndpoint() {
        given()
          .when().get("/api/reportes/export/excel")
          .then()
             .statusCode(200)
             .header("Content-Disposition", "attachment; filename=\"reporte_kpis.xlsx\"");
    }

    @Test
    void testPdfExportEndpoint() {
        given()
          .when().get("/api/reportes/export/pdf")
          .then()
             .statusCode(200)
             .header("Content-Disposition", "attachment; filename=\"reporte_kpis.pdf\"");
    }
}
