"""Detección de cambios en la tabla de programación de pagos."""
import math

import pandas as pd

from programacion import cambios_del_editor

SIN, PASADA, W01 = "Sin programar", "Semana pasada (va a W01)", "W01 · 30/11"


def tabla(filas):
    return pd.DataFrame(filas, columns=["Clave", "Pagar en", "Monto a pagar (USD)"])


def test_detecta_semana_monto_y_quitar():
    antes = tabla([["a", SIN, math.nan], ["b", SIN, math.nan], ["c", "W02 · 07/12", 500.0],
                   ["d", "W03 · 14/12", math.nan], ["e", PASADA, 100.0]])
    despues = tabla([["a", "W02 · 07/12", math.nan],      # programa saldo completo
                     ["b", "W03 · 14/12", 250.0],          # pago parcial
                     ["c", SIN, 500.0],                    # quita programación
                     ["d", "W03 · 14/12", math.nan],       # sin cambio
                     ["e", PASADA, 80.0]])                 # cambia monto de una vencida
    saldos = {"a": 1000.0, "b": 1000.0, "c": 500.0, "d": 10.0, "e": 100.0}
    c = cambios_del_editor(antes, despues, saldos, SIN, PASADA, W01)
    assert c == {"a": ("W02 · 07/12", None), "b": ("W03 · 14/12", 250.0), "c": (SIN, None),
                 "e": (W01, 80.0)}


def test_monto_igual_al_saldo_cuenta_como_completo():
    antes = tabla([["a", SIN, math.nan]])
    despues = tabla([["a", "W02 · 07/12", 1000.0]])
    assert cambios_del_editor(antes, despues, {"a": 1000.0}, SIN, PASADA, W01) == {"a": ("W02 · 07/12", None)}
