package cl.duoc.cordillera.application.service;

import cl.duoc.cordillera.domain.model.Reporte;
import cl.duoc.cordillera.infrastructure.rest.KpiServiceClient;
import cl.duoc.cordillera.infrastructure.rest.KpiServiceClient.KpiDto;
import jakarta.enterprise.context.ApplicationScoped;
import jakarta.inject.Inject;
import jakarta.transaction.Transactional;
import org.eclipse.microprofile.rest.client.inject.RestClient;
import org.jboss.logging.Logger;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import com.lowagie.text.Document;
import com.lowagie.text.Paragraph;
import com.lowagie.text.FontFactory;
import com.lowagie.text.pdf.PdfWriter;

import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.time.LocalDateTime;
import java.util.*;

/**
 * Servicio de lógica de negocio del microservicio de reportes.
 * Administra el procesamiento y almacenamiento de datos para dashboards, reportes dinámicos
 * y exportaciones a PDF y Excel.
 */
@ApplicationScoped
public class ReporteService {

    private static final Logger LOG = Logger.getLogger(ReporteService.class);

    @Inject
    @RestClient
    KpiServiceClient kpiServiceClient;

    /**
     * Obtiene el valor consolidado de un KPI. Intenta recuperarlo de Postgres primero.
     * Si no se encuentra, realiza una consulta síncrona de emergencia a MS-KPIs utilizando Rest Client.
     *
     * @param kpiCodigo El código único del KPI.
     * @return El reporte o dato consolidado del KPI.
     */
    @Transactional
    public Reporte getOrFetchKpi(String kpiCodigo) {
        Reporte reporte = Reporte.findByKpiCodigo(kpiCodigo);
        if (reporte != null) {
            LOG.infof("KPI %s recuperado desde la base de datos local (PostgreSQL)", kpiCodigo);
            return reporte;
        }

        LOG.infof("KPI %s no existe localmente. Realizando consulta síncrona a MS-KPIs...", kpiCodigo);
        try {
            KpiDto kpiDto = kpiServiceClient.getKpiByCodigo(kpiCodigo);
            if (kpiDto != null) {
                reporte = new Reporte();
                reporte.kpiCodigo = kpiDto.kpiCodigo;
                reporte.nombre = kpiDto.nombre;
                reporte.descripcion = kpiDto.descripcion;
                reporte.kpiValor = kpiDto.valor;
                reporte.tipo = "KPI";
                reporte.estado = "CONSOLIDADO_REST_EMERGENCIA";
                reporte.fechaActualizacion = LocalDateTime.now();
                reporte.persist();
                LOG.infof("KPI %s guardado en base de datos local tras consulta síncrona exitosa", kpiCodigo);
                return reporte;
            }
        } catch (Exception e) {
            LOG.errorf(e, "Error al realizar la consulta síncrona al MS-KPIs para el código: %s", kpiCodigo);
        }

        return null;
    }

    /**
     * Construye un esquema de datos estructurado y dinámico para que el BFF pueda renderizar el Dashboard.
     *
     * @return Mapa estructurado con la información del Dashboard y configuraciones visuales recomendadas.
     */
    public Map<String, Object> buildDashboardSchema() {
        LOG.info("Construyendo esquema de datos consolidado para Dashboard...");
        List<Reporte> reportes = Reporte.listAll();
        
        Map<String, Object> schema = new LinkedHashMap<>();
        schema.put("titulo", "Plataforma de Monitoreo Gerencial - Universidad Cordillera");
        schema.put("fechaGeneracion", LocalDateTime.now().toString());
        
        List<Map<String, Object>> kpisList = new ArrayList<>();
        for (Reporte r : reportes) {
            Map<String, Object> kpiData = new LinkedHashMap<>();
            kpiData.put("codigo", r.kpiCodigo);
            kpiData.put("nombre", r.nombre);
            kpiData.put("valor", r.kpiValor);
            kpiData.put("estado", r.estado);
            kpiData.put("ultimaActualizacion", r.fechaActualizacion);
            kpisList.add(kpiData);
        }
        
        // Carga de datos semilla mockeados en memoria si la base de datos se encuentra vacía
        if (kpisList.isEmpty()) {
            kpisList.add(createKpiMap("RET_2026", "Tasa de Retención Estudiantil", 84.5, "MOCK_SEMILLA"));
            kpisList.add(createKpiMap("TIT_2026", "Tasa de Titulación Oportuna", 72.1, "MOCK_SEMILLA"));
            kpisList.add(createKpiMap("EMP_2026", "Tasa de Empleabilidad 1er Año", 91.2, "MOCK_SEMILLA"));
        }
        
        schema.put("kpis", kpisList);
        
        // Directrices visuales recomendadas para que el BFF las interprete
        Map<String, Object> configVisual = new LinkedHashMap<>();
        configVisual.put("layout", "grid");
        configVisual.put("columnas", 3);
        configVisual.put("graficoPrincipal", "BAR_CHARTS");
        schema.put("configuracionVisual", configVisual);
        
        return schema;
    }

    /**
     * Genera un archivo Excel real utilizando Apache POI a partir de los datos consolidados.
     *
     * @return Arreglo de bytes del archivo Excel generado.
     * @throws IOException En caso de problemas de escritura de flujo.
     */
    public byte[] exportToExcel() throws IOException {
        LOG.info("Iniciando la generación de reporte Excel...");
        List<Reporte> reportes = Reporte.listAll();
        if (reportes.isEmpty()) {
            reportes = createMockReportes();
        }

        try (Workbook workbook = new XSSFWorkbook(); ByteArrayOutputStream bos = new ByteArrayOutputStream()) {
            Sheet sheet = workbook.createSheet("Reporte KPIs");

            // Configurar fuentes del encabezado
            Font headerFont = workbook.createFont();
            headerFont.setBold(true);
            headerFont.setColor(IndexedColors.WHITE.getIndex());

            // Configurar estilos del encabezado
            CellStyle headerCellStyle = workbook.createCellStyle();
            headerCellStyle.setFont(headerFont);
            headerCellStyle.setFillForegroundColor(IndexedColors.DARK_BLUE.getIndex());
            headerCellStyle.setFillPattern(FillPatternType.SOLID_FOREGROUND);
            headerCellStyle.setAlignment(HorizontalAlignment.CENTER);

            // Crear encabezados de columna
            Row headerRow = sheet.createRow(0);
            String[] columns = {"Código KPI", "Nombre KPI", "Descripción", "Valor Consolidado", "Estado", "Última Actualización"};
            for (int i = 0; i < columns.length; i++) {
                Cell cell = headerRow.createCell(i);
                cell.setCellValue(columns[i]);
                cell.setCellStyle(headerCellStyle);
            }

            // Llenar el cuerpo del archivo Excel con los datos de Postgres
            int rowNum = 1;
            for (Reporte r : reportes) {
                Row row = sheet.createRow(rowNum++);
                row.createCell(0).setCellValue(r.kpiCodigo);
                row.createCell(1).setCellValue(r.nombre);
                row.createCell(2).setCellValue(r.descripcion);
                row.createCell(3).setCellValue(r.kpiValor != null ? r.kpiValor : 0.0);
                row.createCell(4).setCellValue(r.estado);
                row.createCell(5).setCellValue(r.fechaActualizacion != null ? r.fechaActualizacion.toString() : LocalDateTime.now().toString());
            }

            // Auto-ajustar ancho de las columnas
            for (int i = 0; i < columns.length; i++) {
                sheet.autoSizeColumn(i);
            }

            workbook.write(bos);
            return bos.toByteArray();
        }
    }

    /**
     * Genera un archivo PDF real utilizando OpenPDF/iText a partir de los datos consolidados.
     *
     * @return Arreglo de bytes del archivo PDF generado.
     */
    public byte[] exportToPdf() {
        LOG.info("Iniciando la generación de reporte PDF...");
        List<Reporte> reportes = Reporte.listAll();
        if (reportes.isEmpty()) {
            reportes = createMockReportes();
        }

        try (ByteArrayOutputStream bos = new ByteArrayOutputStream()) {
            Document document = new Document();
            PdfWriter.getInstance(document, bos);

            document.open();

            // Título principal del Reporte
            com.lowagie.text.Font titleFont = FontFactory.getFont(FontFactory.HELVETICA_BOLD, 22);
            Paragraph title = new Paragraph("UNIVERSIDAD CORDILLERA", titleFont);
            title.setAlignment(Paragraph.ALIGN_CENTER);
            document.add(title);

            Paragraph subtitle = new Paragraph("Reporte Ejecutivo de KPIs Gerenciales\n\n", FontFactory.getFont(FontFactory.HELVETICA_BOLD, 12));
            subtitle.setAlignment(Paragraph.ALIGN_CENTER);
            document.add(subtitle);

            // Generar contenido de cada KPI registrado
            for (Reporte r : reportes) {
                com.lowagie.text.Font kpiFont = FontFactory.getFont(FontFactory.HELVETICA_BOLD, 14);
                document.add(new Paragraph("KPI: " + r.nombre + " (" + r.kpiCodigo + ")", kpiFont));
                document.add(new Paragraph("Descripción: " + r.descripcion));
                document.add(new Paragraph("Valor Consolidado: " + (r.kpiValor != null ? r.kpiValor : "Sin datos")));
                document.add(new Paragraph("Estado del Registro: " + r.estado));
                document.add(new Paragraph("Última Sincronización: " + (r.fechaActualizacion != null ? r.fechaActualizacion : LocalDateTime.now())));
                document.add(new Paragraph("-------------------------------------------------------------------------------------------------------------------------"));
            }

            document.close();
            return bos.toByteArray();
        } catch (Exception e) {
            LOG.error("Error crítico durante la generación del reporte PDF", e);
            throw new RuntimeException("Error al generar PDF de Reportes", e);
        }
    }

    private Map<String, Object> createKpiMap(String codigo, String nombre, double valor, String estado) {
        Map<String, Object> map = new LinkedHashMap<>();
        map.put("codigo", codigo);
        map.put("nombre", nombre);
        map.put("valor", valor);
        map.put("estado", estado);
        map.put("ultimaActualizacion", LocalDateTime.now().toString());
        return map;
    }

    private List<Reporte> createMockReportes() {
        List<Reporte> mockList = new ArrayList<>();
        
        Reporte r1 = new Reporte();
        r1.kpiCodigo = "RET_2026";
        r1.nombre = "Tasa de Retención Estudiantil";
        r1.descripcion = "Porcentaje de alumnos que permanecen matriculados en la institución académica.";
        r1.kpiValor = 84.5;
        r1.estado = "SEMILLA";
        r1.fechaActualizacion = LocalDateTime.now();
        mockList.add(r1);

        Reporte r2 = new Reporte();
        r2.kpiCodigo = "TIT_2026";
        r2.nombre = "Tasa de Titulación Oportuna";
        r2.descripcion = "Tasa de titulación medida respecto a la duración teórica del programa formativo.";
        r2.kpiValor = 72.1;
        r2.estado = "SEMILLA";
        r2.fechaActualizacion = LocalDateTime.now();
        mockList.add(r2);

        return mockList;
    }
}
