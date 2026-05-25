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
        schema.put("titulo", "Plataforma de Monitoreo Inteligente - Grupo Cordillera");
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
            kpisList.add(createKpiMap("VTA_TOT", "Ingresos por Ventas Totales", 125000000.0, "DEMO"));
            kpisList.add(createKpiMap("TICKET_PROM", "Ticket Promedio por Cliente", 45600.0, "DEMO"));
            kpisList.add(createKpiMap("ROT_INV", "Rotacion de Inventario (veces)", 6.8, "DEMO"));
            kpisList.add(createKpiMap("ENT_REG", "Entregas a Tiempo (%)", 92.5, "DEMO"));
            kpisList.add(createKpiMap("MGN_BRU", "Margen Bruto (%)", 38.2, "DEMO"));
            kpisList.add(createKpiMap("STOCK_CRIT", "Productos con Stock Critico", 143.0, "DEMO"));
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
        r1.kpiCodigo = "VTA_TOT"; r1.nombre = "Ingresos por Ventas Totales";
        r1.descripcion = "Monto total de ingresos generados por ventas en el periodo evaluado.";
        r1.kpiValor = 125000000.0; r1.estado = "DEMO"; r1.fechaActualizacion = LocalDateTime.now();
        mockList.add(r1);

        Reporte r2 = new Reporte();
        r2.kpiCodigo = "TICKET_PROM"; r2.nombre = "Ticket Promedio por Cliente";
        r2.descripcion = "Valor promedio de compra realizada por cada cliente en las sucursales.";
        r2.kpiValor = 45600.0; r2.estado = "DEMO"; r2.fechaActualizacion = LocalDateTime.now();
        mockList.add(r2);

        Reporte r3 = new Reporte();
        r3.kpiCodigo = "ROT_INV"; r3.nombre = "Rotacion de Inventario (veces)";
        r3.descripcion = "Numero de veces que el inventario se renueva en un periodo determinado.";
        r3.kpiValor = 6.8; r3.estado = "DEMO"; r3.fechaActualizacion = LocalDateTime.now();
        mockList.add(r3);

        Reporte r4 = new Reporte();
        r4.kpiCodigo = "ENT_REG"; r4.nombre = "Entregas a Tiempo (%)";
        r4.descripcion = "Porcentaje de pedidos entregados dentro del plazo comprometido al cliente.";
        r4.kpiValor = 92.5; r4.estado = "DEMO"; r4.fechaActualizacion = LocalDateTime.now();
        mockList.add(r4);

        Reporte r5 = new Reporte();
        r5.kpiCodigo = "MGN_BRU"; r5.nombre = "Margen Bruto (%)";
        r5.descripcion = "Diferencia porcentual entre los ingresos por ventas y el costo de los bienes vendidos.";
        r5.kpiValor = 38.2; r5.estado = "DEMO"; r5.fechaActualizacion = LocalDateTime.now();
        mockList.add(r5);

        Reporte r6 = new Reporte();
        r6.kpiCodigo = "STOCK_CRIT"; r6.nombre = "Productos con Stock Critico";
        r6.descripcion = "Cantidad de productos cuyo nivel de inventario se encuentra por debajo del minimo requerido.";
        r6.kpiValor = 143.0; r6.estado = "DEMO"; r6.fechaActualizacion = LocalDateTime.now();
        mockList.add(r6);

        return mockList;
    }
}
