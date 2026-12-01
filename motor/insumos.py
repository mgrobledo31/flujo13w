"""Estructuras de datos que recibe el motor.

Todo lo que hoy se pega o se captura en el Excel tiene aquí su equivalente.
La app web llenará estas mismas estructuras desde Business Central y desde
las pantallas de captura.
"""
from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from typing import Any


@dataclass
class Parametros:
    ancla: dt.date                     # lunes de W01
    escenario: str = "Base"            # "Base" o "Forecast"
    prob_min_base: float = 0.9
    dias_buffer: int = 0
    saldo_inicial: float = 0.0         # USD
    caja_minima: float = 0.0           # USD
    umbral_amarillo: float = 1.2
    rubro_inflows: str = "Cobros clientes (Fc emitidas)"
    tipos_cambio: dict[str, float] = field(default_factory=lambda: {"USD": 1.0})
    prob_por_rubro: dict[str, float] = field(default_factory=dict)
    n_semanas: int = 13
    # Cobro mayor a lo proyectado en un rubro de clientes:
    #   "anticipo": el excedente se presenta en "Antic/Fact. clientes" y no se descuenta
    #               de la semana siguiente (regla definida por Tesorería).
    #   "excel":    como el libro actual, la variación negativa se arrastra a la semana siguiente.
    regla_cobro_mayor: str = "anticipo"
    # Facturas de proveedor sin fecha de pago programada:
    #   "excluir":     no entran al 13W hasta que Tesorería las programe.
    #   "vencimiento": se proyectan en su fecha de vencimiento.
    cxp_sin_programar: str = "excluir"


@dataclass
class FilaOutflow:
    """Una fila del reporte de cuentas por pagar (hoja OUTFLOWS). Columnas usadas por el modelo."""
    fila: int                  # fila en la hoja (para trazabilidad)
    proveedor: Any             # B
    presupuesto: Any           # L  -> Rubro
    categoria: Any             # M  -> Subrubro
    fecha_doc: Any             # AQ -> Fecha original
    factura: Any               # AS
    no_doc: Any                # AT -> Documento
    descripcion: Any           # AU
    cliente_po: Any            # AV
    dias_credito: Any          # DY
    fecha_venc: Any            # DZ
    categ_13w: Any             # EK ("CAPEX" fuerza el rubro CAPEX)
    proyeccion_usd: Any        # ER
    fecha_pago: Any            # ES


@dataclass
class FilaInflow:
    """Una fila de la cartera de clientes (hoja INFLOWS)."""
    fila: int
    cliente: Any               # B
    fecha_registro: Any        # C
    tipo_doc: Any              # D
    no_doc: Any                # E
    numero_dte: Any            # F
    descripcion: Any           # G
    moneda: Any                # H
    importe: Any               # I
    dias_credito: Any          # J
    fecha_venc: Any            # K
    dias_vencidos: Any         # L


@dataclass
class FilaSeguimiento:
    """Ajuste manual (hoja SEGUIMIENTO)."""
    fila: int
    tipo: Any = None
    contraparte: Any = None
    documento: Any = None
    estado: Any = None
    nueva_fecha: Any = None
    probabilidad: Any = None
    monto_real: Any = None
    fecha_real: Any = None
    tratamiento: Any = None
    id_origen: Any = None
    factoraje: Any = None
    fecha_desembolso_factor: Any = None
    responsable: Any = None
    comentario: Any = None
    rubro_nuevo: Any = None
    monto_pronosticado_nuevo: Any = None


@dataclass
class MesPlanilla:
    mes: dt.date
    ordinario: float
    b37: float
    extras: float              # solo operativa
    igss: float
    tc: float


@dataclass
class Planilla:
    administrativa: list[MesPlanilla]
    operativa: list[MesPlanilla]
    extranjeros_usd: list[float]       # salario mensual en USD de cada extranjero
    pct_operativa_quincena: float = 0.5
    tc_igss: float = 7.64
    desfase_igss_meses: int = 1
    primera_semana: dt.date | None = None   # lunes de la primera fila de la tabla semanal
    n_semanas_tabla: int = 62


@dataclass
class Prestamo:
    banco: str
    fecha_vencimiento: dt.date | None
    renueva: str                       # "SI" / "NO"
    saldo: float


@dataclass
class Bancos:
    prestamos: list[Prestamo]
    # Desembolsos nuevos: (fecha, monto USD)
    desembolsos: list[tuple[dt.date | None, float]]
    # Intereses mensuales por préstamo (misma posición que `prestamos`), meses en `meses`
    meses: list[dt.date]
    intereses: list[list[float]]
    comisiones: list[float]
    banco_paga_dia_1: str              # banco cuyos intereses se pagan el día 1 del mes siguiente
    mes_previo: dt.date | None = None  # columna S: mes anterior al primero de la tabla
    intereses_mes_previo: list[float] = field(default_factory=list)
    comision_mes_previo: float = 0.0


@dataclass
class ContratoLeasing:
    contrato: Any
    dia_pago: int
    factura: Any
    cuota: float


@dataclass
class Leasing:
    contratos: list[ContratoLeasing]
    fecha_inicio: dt.date
    fecha_fin: dt.date


@dataclass
class PagoProgramado:
    """Decisión de Tesorería sobre una factura de proveedor."""
    fecha: dt.date            # día en que se pagará (normalmente el lunes de la semana elegida)
    monto: float | None = None   # USD; None = el saldo completo


@dataclass
class Insumos:
    parametros: Parametros
    outflows: list[FilaOutflow]
    inflows: list[FilaInflow]
    seguimiento: list[FilaSeguimiento]
    planilla: Planilla | None = None
    bancos: Bancos | None = None
    leasing: Leasing | None = None
    # Forzar "¿Semana cerrada?" de una semana: {"W01": "Sí"}; vacío = automático
    semana_cerrada_forzada: dict[str, str] = field(default_factory=dict)
    # Programación de pagos por Clave "Outflows|Proveedor|Documento" (en minúsculas)
    programacion_pagos: dict[str, PagoProgramado] = field(default_factory=dict)
