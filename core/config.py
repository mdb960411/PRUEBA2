from dataclasses import dataclass

@dataclass
class RulesConfig:
    embalaje_cm: float = 2.0
    max_peso_bulto_kg: float = 25.0
    factor_volumetrico: float = 250.0
    recargo_operativo: float = 0.05
    divisor_margen: float = 0.75
    espesor_default_mm: float = 1.0
    cobrar_rm_una_vez_global: bool = True
    cobrar_adicional_interior_una_vez: bool = True
    fila_encabezados_materiales: int = 6
    fila_inicio_datos: int = 7
    columna_codigo_default: int = 4
    comuna_directa_columna_a: bool = False
    separar_parante_madera: bool = False
    separar_bond_adhesivo_rollo: bool = True
    altura_maxima_rollo_cm: float = 180.0
    rut_cliente: str = ""
    usar_base_referencial_materiales: bool = True
    base_referencial_materiales_path: str = "data/BASE_REFERENCIAL_MATERIALES.xlsx"
