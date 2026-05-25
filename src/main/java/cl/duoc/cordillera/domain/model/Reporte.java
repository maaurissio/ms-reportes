package cl.duoc.cordillera.domain.model;

import io.quarkus.hibernate.orm.panache.PanacheEntity;
import jakarta.persistence.Entity;
import jakarta.persistence.Table;
import java.time.LocalDateTime;

/**
 * Entidad Reporte que representa los datos consolidados de KPIs y reportes
 * almacenados en la base de datos 'reportes_db'.
 * Utiliza el patrón Active Record de Panache.
 */
@Entity
@Table(name = "reportes")
public class Reporte extends PanacheEntity {

    public String nombre;
    public String descripcion;
    public String tipo; // e.g., "KPI", "DASHBOARD", "EXCEL", "PDF"
    public String kpiCodigo;
    public Double kpiValor;
    public String estado; // e.g., "PROCESADO", "ACTUALIZADO", "FALLIDO"
    public LocalDateTime fechaCreacion;
    public LocalDateTime fechaActualizacion;

    public Reporte() {
        this.fechaCreacion = LocalDateTime.now();
        this.fechaActualizacion = LocalDateTime.now();
    }

    /**
     * Busca un reporte o dato consolidado por el código del KPI.
     *
     * @param kpiCodigo Código único del KPI.
     * @return El reporte asociado, o null si no existe.
     */
    public static Reporte findByKpiCodigo(String kpiCodigo) {
        return find("kpiCodigo", kpiCodigo).firstResult();
    }
}
