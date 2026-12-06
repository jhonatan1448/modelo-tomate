import io
import json
import os
from datetime import datetime

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="Modelo de Fertilización - TOMATE", layout="centered")

CONFIG_FILE = "modelo_tomate_config.json"
CATALOGO_FILE = "catalogo_fertilizantes.csv"
DOSIS_FILE = "dosis_semanales.csv"

NUTRIENTES = ["N_NO3", "N_NH4", "P2O5", "K2O", "CaO", "MgO", "S", "Fe", "Mn", "Zn", "B", "Cu", "Mo", "Co"]
REQ_NUT = ["N_Total", "P2O5", "K2O", "CaO", "MgO", "S", "Fe", "Mn", "Zn", "B", "Cu", "Mo", "Co"]
ETIQUETA = {"N_Total": "N Total", "N_NO3": "N-NO3", "N_NH4": "N-NH4", "S": "S Total"}
ETAPAS = ["Etapa 1 - Vegetativo", "Etapa 2 - Desarrollo", "Etapa 3 - Llenado"]

# ------------------------------------------------------------------
# Valores iniciales tomados de "Modelo Tomate.xlsx"
# (hojas Requerimientos Base 2019 y Dosis Etapa 1/2/3 TOM)
# ------------------------------------------------------------------
CONFIG_BASE = {
    "dist_surcos": 1.2,
    "dist_plantas": 0.3,
    "plantas_sembradas": 10000,
    "prod_estandar": 8.0,
    "prod_objetivo": 8.0,
    "factor_correccion": 1.0,
    "base_requerimiento": "Producción estándar",
    "frac_no3": 0.85,
    "extraccion": {"N_Total": 2.2, "P2O5": 1.14, "K2O": 4.7, "CaO": 2.22, "MgO": 0.67, "S": 0.63,
                   "Fe": 0.032, "Mn": 0.015, "Zn": 0.008, "B": 0.006, "Cu": 0.005, "Mo": 0.0001, "Co": 0.001},
    "aporte_suelo": {n: 1.0 for n in REQ_NUT},
    "etapas": {
        "Etapa 1 - Vegetativo": {"semanas": 5, "ferti_semana": 5,
            "pct": {"N_Total": 30, "P2O5": 38, "K2O": 23, "CaO": 30, "MgO": 30, "S": 38, "Fe": 25, "Mn": 25,
                    "Zn": 25, "B": 25, "Cu": 25, "Mo": 25, "Co": 25}},
        "Etapa 2 - Desarrollo": {"semanas": 5, "ferti_semana": 5,
            "pct": {"N_Total": 40, "P2O5": 32, "K2O": 32, "CaO": 40, "MgO": 40, "S": 32, "Fe": 30, "Mn": 30,
                    "Zn": 30, "B": 30, "Cu": 30, "Mo": 30, "Co": 30}},
        "Etapa 3 - Llenado": {"semanas": 5, "ferti_semana": 5,
            "pct": {"N_Total": 30, "P2O5": 30, "K2O": 45, "CaO": 30, "MgO": 30, "S": 30, "Fe": 45, "Mn": 45,
                    "Zn": 45, "B": 45, "Cu": 45, "Mo": 45, "Co": 45}},
    },
}

CATALOGO_BASE = [
    {'Producto': 'NATURMIX -L', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'MAG BORO', 'N_NO3': 10.8, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 15.5, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.1, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'SOLUTEC INICIO 13-36-12', 'N_NO3': 13.0, 'N_NH4': 0.0, 'P2O5': 36.0, 'K2O': 12.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.35, 'Fe': 0.03, 'Mn': 0.02, 'Zn': 0.3, 'B': 0.03, 'Cu': 0.0, 'Mo': 0.032, 'Co': 0.0},
    {'Producto': 'SOLUTEC DESARROLLO 20-5-10', 'N_NO3': 20.0, 'N_NH4': 0.0, 'P2O5': 5.0, 'K2O': 10.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 2.0, 'Fe': 0.09, 'Mn': 0.03, 'Zn': 0.02, 'B': 0.04, 'Cu': 0.01, 'Mo': 0.034, 'Co': 0.0},
    {'Producto': 'SOLUTEC PRODUCCION 5-10-43', 'N_NO3': 5.0, 'N_NH4': 0.0, 'P2O5': 10.0, 'K2O': 43.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.23, 'Fe': 0.09, 'Mn': 0.03, 'Zn': 0.02, 'B': 0.04, 'Cu': 0.01, 'Mo': 0.034, 'Co': 0.0},
    {'Producto': 'POLY-FEED GG 13-36-13 + ME', 'N_NO3': 3.7, 'N_NH4': 9.3, 'P2O5': 36.0, 'K2O': 13.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.1, 'Mn': 0.05, 'Zn': 0.015, 'B': 0.02, 'Cu': 0.011, 'Mo': 0.001, 'Co': 0.0},
    {'Producto': 'POLY - FEED GG 19-19-19 + ME', 'N_NO3': 5.5, 'N_NH4': 13.5, 'P2O5': 19.0, 'K2O': 19.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.1, 'Mn': 0.05, 'Zn': 0.015, 'B': 0.02, 'Cu': 0.011, 'Mo': 0.001, 'Co': 0.0},
    {'Producto': 'POLY-FEED GG 10-10-43 + ME', 'N_NO3': 10.0, 'N_NH4': 0.0, 'P2O5': 10.0, 'K2O': 43.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.1, 'Mn': 0.05, 'Zn': 0.015, 'B': 0.02, 'Cu': 0.011, 'Mo': 0.001, 'Co': 0.0},
    {'Producto': 'HAIFA - CAL(15-0-0-26)', 'N_NO3': 14.4, 'N_NH4': 1.1, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 26.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'HAIFA UP (17-44-0)', 'N_NO3': 0.0, 'N_NH4': 17.5, 'P2O5': 43.6, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.032, 'Co': 0.0},
    {'Producto': 'HAIFA MAP (12-61-0)', 'N_NO3': 0.0, 'N_NH4': 12.0, 'P2O5': 61.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'MULTI NPK (13-3-43)', 'N_NO3': 13.0, 'N_NH4': 0.0, 'P2O5': 3.0, 'K2O': 43.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'SOLUPOTASSE(0-0-50-18)', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 50.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 18.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'DKP HAIFA', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 41.0, 'K2O': 54.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'NATURQUEL FE 4,8', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 6.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'HAIFA MKP', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 52.0, 'K2O': 34.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'NATURZINC', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 13.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'NATURMANGANESO', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 13.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'ACTION BORO', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 2.25, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 15.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'KLIPBORO', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 20.5, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'KELLUS CU', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 13.5, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'MOLIB-K', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 10.0, 'Co': 0.0},
    {'Producto': 'MICRORRIEGO PRODUCCION(10-3-40)', 'N_NO3': 9.7, 'N_NH4': 0.3, 'P2O5': 3.0, 'K2O': 40.0, 'CaO': 0.0, 'MgO': 1.0, 'S': 1.0, 'Fe': 0.3, 'Mn': 0.3, 'Zn': 0.3, 'B': 0.2, 'Cu': 0.03, 'Mo': 0.005, 'Co': 1.0},
    {'Producto': 'SULFATO DE MAGNESIO TÉC PQP (0-0-0-16-13)', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 16.0, 'S': 13.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'AGRIMISN FERTIRRIEGO INICIO(15-30-15)', 'N_NO3': 4.0, 'N_NH4': 11.0, 'P2O5': 30.0, 'K2O': 15.0, 'CaO': 0.0, 'MgO': 16.4, 'S': 13.0, 'Fe': 0.03, 'Mn': 0.02, 'Zn': 0.1, 'B': 0.03, 'Cu': 0.02, 'Mo': 0.03, 'Co': 0.0},
    {'Producto': 'AGRIMISN FERTIRRIEGO PRODUCCION(11-6-39)', 'N_NO3': 10.0, 'N_NH4': 1.0, 'P2O5': 6.0, 'K2O': 39.0, 'CaO': 0.0, 'MgO': 16.4, 'S': 13.0, 'Fe': 3.0, 'Mn': 2.0, 'Zn': 10.0, 'B': 3.0, 'Cu': 2.0, 'Mo': 3.0, 'Co': 0.0},
    {'Producto': 'VAN IPEREN INICIO 11-32-11 + ME', 'N_NO3': 0.0, 'N_NH4': 11.0, 'P2O5': 32.0, 'K2O': 11.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 9.5, 'Fe': 0.05, 'Mn': 0.02, 'Zn': 0.01, 'B': 0.02, 'Cu': 0.01, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'VAN IPEREN DESARROLLO 20-20-20 + ME', 'N_NO3': 5.7, 'N_NH4': 14.3, 'P2O5': 20.0, 'K2O': 20.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.1, 'Mn': 0.05, 'Zn': 0.05, 'B': 0.02, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'VAN IPEREN PRODUCCION 12-5-40 + ME', 'N_NO3': 10.5, 'N_NH4': 1.5, 'P2O5': 5.0, 'K2O': 40.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'FOSFATO MONOPOTASICO SYS', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 52.0, 'K2O': 34.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'SULFATO DE MAGNESIO SYS', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 29.0, 'S': 22.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'KELASYS Fe (12)', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 12.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'KELASYS Mn(12)', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 12.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'KELASYS Zn (12)', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 12.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'SYS BORO K (18)', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 4.0, 'K2O': 3.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 18.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'KELASYS Cu (12)', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 12.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'SOLUACTIVE INICIO(15-45-10)', 'N_NO3': 10.62, 'N_NH4': 5.04, 'P2O5': 45.5, 'K2O': 10.5, 'CaO': 0.0, 'MgO': 0.01, 'S': 0.25, 'Fe': 0.06, 'Mn': 0.06, 'Zn': 0.07, 'B': 0.02, 'Cu': 0.02, 'Mo': 0.09, 'Co': 0.0},
    {'Producto': 'SOLUACTIVE DESARROLLO (18-18-18)', 'N_NO3': 16.34, 'N_NH4': 2.24, 'P2O5': 18.7, 'K2O': 18.6, 'CaO': 0.0, 'MgO': 0.01, 'S': 1.15, 'Fe': 0.04, 'Mn': 0.07, 'Zn': 0.11, 'B': 0.02, 'Cu': 0.02, 'Mo': 0.5, 'Co': 0.0},
    {'Producto': 'SOLUACTIVE PRODUCCION(13-3-43)', 'N_NO3': 12.88, 'N_NH4': 0.3, 'P2O5': 3.0, 'K2O': 43.0, 'CaO': 0.0, 'MgO': 0.17, 'S': 0.23, 'Fe': 0.08, 'Mn': 0.06, 'Zn': 0.07, 'B': 0.02, 'Cu': 0.02, 'Mo': 0.09, 'Co': 0.0},
    {'Producto': 'HIDROINICIO 10+40+13 + ME', 'N_NO3': 3.8, 'N_NH4': 9.2, 'P2O5': 40.0, 'K2O': 13.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 1.0, 'Fe': 0.025, 'Mn': 0.01, 'Zn': 0.02, 'B': 0.02, 'Cu': 0.01, 'Mo': 0.005, 'Co': 100.0},
    {'Producto': 'HIDROFOLLAJE 30+10+10 + ME', 'N_NO3': 2.7, 'N_NH4': 27.3, 'P2O5': 10.0, 'K2O': 10.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 2.24, 'Fe': 0.025, 'Mn': 0.01, 'Zn': 0.02, 'B': 0.02, 'Cu': 0.01, 'Mo': 0.005, 'Co': 0.0},
    {'Producto': 'HIDROKOSECHA 10+5+40 + ME', 'N_NO3': 5.3, 'N_NH4': 4.7, 'P2O5': 5.0, 'K2O': 40.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 3.0, 'Fe': 0.025, 'Mn': 0.01, 'Zn': 0.02, 'B': 0.02, 'Cu': 0.01, 'Mo': 0.005, 'Co': 100.0},
    {'Producto': 'HIDROKOFI 25+4+24+ ME', 'N_NO3': 0.0, 'N_NH4': 25.0, 'P2O5': 4.0, 'K2O': 24.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.38, 'Fe': 0.03, 'Mn': 0.02, 'Zn': 0.02, 'B': 0.04, 'Cu': 0.0, 'Mo': 0.005, 'Co': 0.0},
    {'Producto': 'HIDROINICIO GEL 7+21+8+ ME (LIQ)', 'N_NO3': 0.0, 'N_NH4': 7.49815, 'P2O5': 21.391562, 'K2O': 7.920059, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.177646, 'Mn': 0.103627, 'Zn': 0.133235, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'REKOLFOS 0+19+25+ ME (LIQ)', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 19.10828, 'K2O': 25.477707, 'CaO': 0.031847, 'MgO': 0.286624, 'S': 0.178344, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.127389, 'B': 0.127389, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'Ca-Bo-Mag-K + ME (LIQ)', 'N_NO3': 2.868852, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 3.278689, 'CaO': 4.098361, 'MgO': 0.819672, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.245902, 'B': 0.983607, 'Cu': 0.081967, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'KRISTASOL INICIAL', 'N_NO3': 7.5, 'N_NH4': 7.5, 'P2O5': 30.0, 'K2O': 15.0, 'CaO': 0.0, 'MgO': 1.0, 'S': 1.2, 'Fe': 0.04, 'Mn': 0.02, 'Zn': 0.06, 'B': 0.02, 'Cu': 0.01, 'Mo': 0.005, 'Co': 0.0},
    {'Producto': 'KRISTASOL CRECIMIENTO', 'N_NO3': 12.5, 'N_NH4': 12.5, 'P2O5': 10.0, 'K2O': 10.0, 'CaO': 0.0, 'MgO': 1.0, 'S': 1.0, 'Fe': 0.04, 'Mn': 0.02, 'Zn': 0.02, 'B': 0.01, 'Cu': 0.01, 'Mo': 0.001, 'Co': 0.0},
    {'Producto': 'KRISTASOL DESARROLLO', 'N_NO3': 9.0, 'N_NH4': 9.0, 'P2O5': 6.0, 'K2O': 18.0, 'CaO': 0.0, 'MgO': 2.0, 'S': 7.0, 'Fe': 0.04, 'Mn': 0.02, 'Zn': 0.02, 'B': 0.01, 'Cu': 0.01, 'Mo': 0.001, 'Co': 0.0},
    {'Producto': 'KRISTASOL PRODUCCIÓN', 'N_NO3': 11.7, 'N_NH4': 1.3, 'P2O5': 6.0, 'K2O': 40.0, 'CaO': 0.0, 'MgO': 1.0, 'S': 0.0, 'Fe': 0.04, 'Mn': 0.02, 'Zn': 0.02, 'B': 0.01, 'Cu': 0.01, 'Mo': 0.001, 'Co': 0.0},
    {'Producto': 'KRISTASOL MULTIPROPOSITO', 'N_NO3': 9.0, 'N_NH4': 9.0, 'P2O5': 18.0, 'K2O': 18.0, 'CaO': 0.0, 'MgO': 1.0, 'S': 1.0, 'Fe': 0.04, 'Mn': 0.02, 'Zn': 0.02, 'B': 0.01, 'Cu': 0.01, 'Mo': 0.001, 'Co': 0.0},
    {'Producto': "PRODUCCION D'AGRI", 'N_NO3': 12.0, 'N_NH4': 1.0, 'P2O5': 5.0, 'K2O': 40.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.1, 'Mn': 0.05, 'Zn': 0.02, 'B': 0.02, 'Cu': 0.011, 'Mo': 0.001, 'Co': 0.0},
    {'Producto': 'NITRATO P+K(13-3-43) BEDIS', 'N_NO3': 13.0, 'N_NH4': 0.0, 'P2O5': 3.0, 'K2O': 43.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'ACIDO FOSFORICO', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 27.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'ACIDO FOSFORICO PQP', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 40.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'ACIDO NÍTRICO', 'N_NO3': 55.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'FOSFATO DIAMONICO (DAP)', 'N_NO3': 0.0, 'N_NH4': 18.0, 'P2O5': 20.2, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'SULFATO DE MAGNESIO BEDIS', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 16.4, 'S': 13.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'NITRATO DE MAGNESIO', 'N_NO3': 10.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 16.1, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'NITRATO DE AMONIO', 'N_NO3': 10.5, 'N_NH4': 10.5, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'SULFATO DE AMONIO', 'N_NO3': 0.0, 'N_NH4': 21.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 24.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'UREA', 'N_NO3': 0.0, 'N_NH4': 46.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'SULF DE POTASIO BEDIS', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 50.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 18.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'SULF DE CALCIO', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'SULF DE HIERRO', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 10.0, 'Fe': 19.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'SULF DE MANGANESO', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'SULF DE ZINC', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 13.7, 'Fe': 28.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'SULF DE COBRE', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'CALCINIT', 'N_NO3': 14.4, 'N_NH4': 1.1, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 26.5, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'MioQ Fe BEDIS', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 13.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'MioQ Mn BEDIS', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 13.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'MioQ Zn BEDIS', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 15.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'Mio B BEDIS', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 20.5, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'COSMOQUEL Fe', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 12.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'COSMOQUEL Mn', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 12.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'COSMOQUEL Zn', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 12.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'COSMO ION B', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 4.0, 'K2O': 3.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 20.5, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'COSMOQUEL Cu', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 12.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'KELATEX Mg', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 9.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'BORAX TÉCNICO', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 10.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'MioQ Cu BEDIS', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 15.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'MOLIBDATO DE AMONIO', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 90.0, 'Co': 0.0},
    {'Producto': 'NITRATO DE MAGNESIO LÍQUIDO', 'N_NO3': 8.5, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 12.6, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'NUTRIPLAN MENORES', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'NITRATO DE CALCIO LIQ.COSMOAGRO', 'N_NO3': 14.4, 'N_NH4': 1.5, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 18.72, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'CLORURO DE POTASIO STD (KCL)', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 61.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'UREA FOSFATO BEDIS', 'N_NO3': 0.0, 'N_NH4': 17.0, 'P2O5': 44.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'FOSFATO MONO POTASICO BEDIS', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 52.0, 'K2O': 34.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'COSMOQUEL BALANCE MENORES (PPM)', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'COSMOR 14-8-19', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'COSMOCEL 20-30-10', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'PRODUCCION SOLUCIONES NUTRITIVAS', 'N_NO3': 0.0, 'N_NH4': 6.0, 'P2O5': 7.0, 'K2O': 42.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 3.3, 'Fe': 0.1, 'Mn': 0.0, 'Zn': 0.08, 'B': 0.04, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'NITROSMART', 'N_NO3': 35.0, 'N_NH4': 5.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 6.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'PEKACID', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 60.0, 'K2O': 20.0, 'CaO': 0.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'NUTRIFEED MENORES', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.3, 'K2O': 0.0, 'CaO': 0.0, 'MgO': 13.2, 'S': 11.0, 'Fe': 1.0, 'Mn': 0.5, 'Zn': 0.04, 'B': 0.06, 'Cu': 0.04, 'Mo': 0.02, 'Co': 0.0},
    {'Producto': 'NUTRIFEED INICIO', 'N_NO3': 1.0, 'N_NH4': 11.0, 'P2O5': 30.0, 'K2O': 10.0, 'CaO': 0.0, 'MgO': 0.4, 'S': 8.0, 'Fe': 0.05, 'Mn': 0.08, 'Zn': 0.03, 'B': 0.05, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'ALCAPLANT NEW (CaO 35%)', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 35.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
    {'Producto': 'ALCAPLANT NEW LÍQUIDO EN LITROS (CaO 51% p/v)', 'N_NO3': 0.0, 'N_NH4': 0.0, 'P2O5': 0.0, 'K2O': 0.0, 'CaO': 51.0, 'MgO': 0.0, 'S': 0.0, 'Fe': 0.0, 'Mn': 0.0, 'Zn': 0.0, 'B': 0.0, 'Cu': 0.0, 'Mo': 0.0, 'Co': 0.0},
]



# ------------------------------------------------------------------
# PERSISTENCIA (archivos locales, igual que la app HORIBA)
# ------------------------------------------------------------------
def cargar_config():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, encoding="utf-8") as f:
            cfg = json.load(f)
        for k, v in CONFIG_BASE.items():
            cfg.setdefault(k, v)
        # Actualización nov-2026: datos actuales del Excel y MgO que sumaba 110 %
        if cfg.get("version_datos", 1) < 2:
            if cfg.get("prod_estandar") == 5.0 and cfg.get("plantas_sembradas") == 4000:
                cfg["prod_estandar"], cfg["plantas_sembradas"] = 8.0, 10000
            pct3 = cfg["etapas"]["Etapa 3 - Llenado"]["pct"]
            suma_mg = sum(cfg["etapas"][e]["pct"]["MgO"] for e in ETAPAS)
            if abs(suma_mg - 110) < 0.01 and pct3["MgO"] == 40:
                pct3["MgO"] = 30
            cfg["version_datos"] = 2
            guardar_config(cfg)
        # Actualización: llenado con 5 semanas, igual que el Excel
        if cfg.get("version_datos", 1) < 3:
            if cfg["etapas"]["Etapa 3 - Llenado"]["semanas"] == 12:
                cfg["etapas"]["Etapa 3 - Llenado"]["semanas"] = 5
            cfg["version_datos"] = 3
            guardar_config(cfg)
        return cfg
    return json.loads(json.dumps(CONFIG_BASE))


def guardar_config(cfg):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


def cargar_catalogo():
    if os.path.exists(CATALOGO_FILE):
        df = pd.read_csv(CATALOGO_FILE)
    else:
        df = pd.DataFrame(CATALOGO_BASE)
        df.to_csv(CATALOGO_FILE, index=False)
    df = df.drop(columns=[c for c in ["Precio_kg"] if c in df.columns])
    # Productos agregados después de la primera versión del catálogo
    nuevos = [{"Producto": "ALCAPLANT NEW (CaO 35%)", "CaO": 35.0},
              {"Producto": "ALCAPLANT NEW LÍQUIDO EN LITROS (CaO 51% p/v)", "CaO": 51.0}]
    faltan_p = [n_ for n_ in nuevos if n_["Producto"] not in set(df["Producto"])]
    if faltan_p:
        df = pd.concat([df, pd.DataFrame(faltan_p)], ignore_index=True).fillna(0.0)
        df.to_csv(CATALOGO_FILE, index=False)
    # Calcinit con la composición de etiqueta (15,5 % N; 26,5 % CaO)
    m = (df["Producto"] == "CALCINIT") & (df["CaO"] == 26.0) & (df["N_NO3"] == 14.2)
    if m.any():
        df.loc[m, ["N_NO3", "N_NH4", "CaO"]] = [14.4, 1.1, 26.5]
        df.to_csv(CATALOGO_FILE, index=False)
    for c in NUTRIENTES:
        if c not in df.columns:
            df[c] = 0.0
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0.0)
    return df


COLS_DOSIS = ["Etapa", "Producto", "Dosis_lote_semana"]


def cargar_dosis():
    # Cada etapa empieza vacía: el usuario elige sus fertilizantes.
    if os.path.exists(DOSIS_FILE):
        df = pd.read_csv(DOSIS_FILE)
        if all(c in df.columns for c in COLS_DOSIS):
            return df[COLS_DOSIS]
    return pd.DataFrame(columns=COLS_DOSIS)


def guardar_dosis(df):
    df[COLS_DOSIS].to_csv(DOSIS_FILE, index=False)


# ------------------------------------------------------------------
# CÁLCULOS DEL MODELO
# ------------------------------------------------------------------
def diseno(cfg):
    dens = (100 / cfg["dist_surcos"]) * (100 / cfg["dist_plantas"])
    area = cfg["plantas_sembradas"] / dens
    ton_std = dens * cfg["prod_estandar"] / 1000
    ton_obj = dens * cfg["prod_objetivo"] / 1000
    ton_base = ton_std if cfg["base_requerimiento"] == "Producción estándar" else ton_obj
    return {"densidad": dens, "area_ha": area, "ton_std": ton_std, "ton_obj": ton_obj, "ton_base": ton_base,
            "plantas": cfg["plantas_sembradas"]}


def requerimiento_ciclo(cfg, d):
    return {n: cfg["extraccion"][n] * d["ton_base"] * cfg["factor_correccion"] * cfg["aporte_suelo"][n]
            for n in REQ_NUT}


def requerimiento_etapa(cfg, req, etapa):
    pct = cfg["etapas"][etapa]["pct"]
    out = {}
    n_etapa = req["N_Total"] * pct["N_Total"] / 100
    out["N_NO3"] = n_etapa * cfg["frac_no3"]
    out["N_NH4"] = n_etapa * (1 - cfg["frac_no3"])
    for n in REQ_NUT[1:]:
        out[n] = req[n] * pct[n] / 100
    return out


def calcular_dosis(df_dosis_etapa, catalogo, d, semanas, ferti_sem):
    """Dosis_lote_semana = kg (o L) por semana para TODAS las plantas del lote.
    Internamente se pasa a kg/ha solo para el balance contra el requerimiento."""
    df = df_dosis_etapa[["Producto", "Dosis_lote_semana"]].merge(catalogo, on="Producto", how="left").fillna(0.0)
    df["Dosis_lote_semana"] = pd.to_numeric(df["Dosis_lote_semana"], errors="coerce").fillna(0.0)
    df = df[df["Dosis_lote_semana"] > 0].copy()
    df["Dosis_semana"] = df["Dosis_lote_semana"] / d["area_ha"]
    df["Dosis_kg_ha"] = df["Dosis_semana"] * semanas
    for n in NUTRIENTES:
        df[n] = df["Dosis_kg_ha"] * df[n] / 100
    df["Lote_semana_kg"] = df["Dosis_lote_semana"]
    df["G_planta_semana"] = df["Dosis_lote_semana"] * 1000 / max(d["plantas"], 1)
    df["Por_aplicacion_kg"] = df["Lote_semana_kg"] / max(ferti_sem, 1)
    df["Cantidad_lote_kg"] = df["Lote_semana_kg"] * semanas
    return df


# Nutrientes que usa el cálculo automático y su peso (macros pesan más que menores)
OPT_PESOS = {"N_Total": 1.0, "P2O5": 1.0, "K2O": 1.0, "CaO": 1.0, "MgO": 1.0, "S": 0.7,
             "Fe": 0.4, "Mn": 0.4, "Zn": 0.4, "B": 0.4, "Cu": 0.4, "Mo": 0.2}


def calcular_dosis_automatica(productos, catalogo, req_semana, nutrientes_usar, iteraciones=4000, fijos=None):
    """Mínimos cuadrados no negativos sobre el error RELATIVO de cada nutriente.
    Los productos en `fijos` quedan con la cantidad que puso la persona y el resto se recalcula.
    Devuelve kg por semana (en las mismas unidades del requerimiento) de cada producto."""
    import numpy as np
    fijos = {p: v for p, v in (fijos or {}).items() if p in productos}
    libres = [p for p in productos if p not in fijos]
    if not libres:
        return {p: round(float(fijos[p]), 3) for p in productos}
    todos = list(productos)
    productos = libres
    cat = catalogo.set_index("Producto")
    filas, pesos, metas, aportado_fijo = [], [], [], []
    for n in nutrientes_usar:
        meta = req_semana.get(n, 0.0)
        if meta <= 0:
            continue
        if n == "N_Total":
            fila = [(cat.at[p, "N_NO3"] + cat.at[p, "N_NH4"]) / 100 for p in productos]
        else:
            fila = [cat.at[p, n] / 100 for p in productos]
        if n == "N_Total":
            ya = sum((cat.at[q, "N_NO3"] + cat.at[q, "N_NH4"]) / 100 * v for q, v in fijos.items())
        else:
            ya = sum(cat.at[q, n] / 100 * v for q, v in fijos.items())
        filas.append(fila); pesos.append(OPT_PESOS.get(n, 0.5)); metas.append(meta); aportado_fijo.append(ya)
    if not filas:
        return {**{p: 0.0 for p in productos}, **fijos}
    A = np.array(filas, dtype=float); b = np.array(metas, dtype=float)
    R = A / b[:, None]                              # aporte relativo (1 = 100 % del requerimiento)
    t = 1 - np.array(aportado_fijo) / b             # lo que falta después de los productos fijados
    activo = R.sum(axis=1) > 0                      # nutrientes que algún producto elegido puede aportar

    def nnls(w, x0):
        Aw = R * np.sqrt(w)[:, None]
        bw = t * np.sqrt(w)
        H = Aw.T @ Aw; g0 = Aw.T @ bw
        x = x0.copy(); diag = np.diag(H).copy()
        for _ in range(iteraciones):          # descenso por coordenadas con x >= 0
            cambio = 0.0
            for j in range(len(x)):
                if diag[j] <= 0:
                    continue
                nuevo = max(0.0, x[j] - (H[j] @ x - g0[j]) / diag[j])
                cambio = max(cambio, abs(nuevo - x[j])); x[j] = nuevo
            if cambio < 1e-9:
                break
        return x

    # Todos los nutrientes pesan igual. Luego se repondera (método de Lawson) para que
    # NINGÚN nutriente quede muy lejos del 100 %: se minimiza el peor desvío.
    w = np.ones(len(b))
    x = nnls(w, np.zeros(len(productos)))
    mejor_x, mejor_peor = x.copy(), np.inf
    for _ in range(30):
        e = np.abs(R @ x - t)
        peor = e[activo].max() if activo.any() else 0.0
        if peor < mejor_peor - 1e-6:
            mejor_x, mejor_peor = x.copy(), peor
        nuevo_w = w * (e + 1e-3)
        nuevo_w[~activo] = 0.0
        if nuevo_w.sum() <= 0:
            break
        nuevo_w = nuevo_w / nuevo_w[activo].mean()
        w = 0.5 * w + 0.5 * nuevo_w
        w[~activo] = 1e-6
        x = nnls(w, x)
    x = mejor_x
    salida = {p: round(float(v), 3) for p, v in zip(productos, x)}
    salida.update({p: round(float(v), 3) for p, v in fijos.items()})
    return {p: salida.get(p, 0.0) for p in todos}


def proponer_tanque(fila):
    """Regla clásica A/B: el calcio no puede ir con fosfatos ni sulfatos (precipitan)."""
    ca, p, s = fila["CaO"] >= 1, fila["P2O5"] >= 1, fila["S"] >= 1
    micro_quelato = (fila["Fe"] + fila["Mn"] + fila["Zn"] + fila["Cu"]) > 0 and not (p or s)
    if ca and (p or s):
        return "A", "⚠️ Trae calcio y también fosfato/sulfato: aplícalo aparte"
    if ca:
        return "A", "Lleva calcio"
    if p and s:
        return "B", "Lleva fosfato y sulfato"
    if p:
        return "B", "Lleva fosfato"
    if s:
        return "B", "Lleva sulfato"
    if micro_quelato:
        return "A", "Quelato de micros (mejor lejos de fosfatos)"
    return "A/B", "Compatible con ambos (se reparte para equilibrar)"


# Conversión a forma elemental / iónica para expresar ppm (mg/L)
PPM_FORMAS = [  # (etiqueta, nutriente del modelo, factor)
    ("N total", "N_Total", 1.0), ("N-NO3", "N_NO3", 1.0), ("NO3⁻ (HORIBA)", "N_NO3", 4.427),
    ("N-NH4", "N_NH4", 1.0), ("P", "P2O5", 0.4364), ("K", "K2O", 0.8301), ("Ca", "CaO", 0.7147),
    ("Mg", "MgO", 0.6030), ("S", "S", 1.0), ("Fe", "Fe", 1.0), ("Mn", "Mn", 1.0), ("Zn", "Zn", 1.0),
    ("B", "B", 1.0), ("Cu", "Cu", 1.0), ("Mo", "Mo", 1.0)]


def ppm_de(kg_nutriente_por_ferti, litros):
    """kg de nutriente disueltos en una fertilización del lote -> mg/L"""
    return kg_nutriente_por_ferti * 1e6 / litros if litros > 0 else 0.0


def tabla_cumplimiento(sol, aportes):
    calc = {n: float(aportes[n].sum()) if n in aportes else 0.0 for n in NUTRIENTES}
    filas = [{"Nutriente": "N Total", "Solicitado": sol["N_NO3"] + sol["N_NH4"],
              "Calculado": calc["N_NO3"] + calc["N_NH4"]}]
    for n in NUTRIENTES:
        filas.append({"Nutriente": ETIQUETA.get(n, n), "Solicitado": sol.get(n, 0.0), "Calculado": calc[n]})
    t = pd.DataFrame(filas)
    t["Cumplimiento_%"] = t.apply(lambda r: r["Calculado"] / r["Solicitado"] * 100 if r["Solicitado"] else None, axis=1)
    t["Diferencia"] = t["Calculado"] - t["Solicitado"]
    return t


def color_cumpl(v):
    if v is None or pd.isna(v):
        return ""
    if 90 <= v <= 110:
        return "background-color: #d4edda"
    if 75 <= v <= 125:
        return "background-color: #fff3cd"
    return "background-color: #f8d7da"


# ------------------------------------------------------------------
# CARGA
# ------------------------------------------------------------------
cfg = cargar_config()
catalogo = cargar_catalogo()
df_dosis = cargar_dosis()
d = diseno(cfg)
req = requerimiento_ciclo(cfg, d)

# ------------------------------------------------------------------
# AYUDAS PARA LA PANTALLA SENCILLA
# ------------------------------------------------------------------
NOMBRES = {"N_Total": "Nitrógeno (N)", "P2O5": "Fósforo (P)", "K2O": "Potasio (K)", "CaO": "Calcio (Ca)",
           "MgO": "Magnesio (Mg)", "S": "Azufre (S)", "Fe": "Hierro (Fe)", "Mn": "Manganeso (Mn)",
           "Zn": "Zinc (Zn)", "B": "Boro (B)", "Cu": "Cobre (Cu)", "Mo": "Molibdeno (Mo)"}
MACROS = ["N_Total", "P2O5", "K2O", "CaO", "MgO", "S"]
MICROS = ["Fe", "Mn", "Zn", "B", "Cu", "Mo"]
ICONO_ETAPA = {"Etapa 1 - Vegetativo": "🌱", "Etapa 2 - Desarrollo": "🌿", "Etapa 3 - Llenado": "🍅"}


def num(x, dec=2):
    """Número al estilo colombiano: 1.234,56"""
    return f"{x:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def co(dec=2):
    """Formateador de tablas al estilo colombiano."""
    return lambda v: "–" if v is None or pd.isna(v) else num(float(v), dec)


def cantidad(kg, liquido=False):
    if liquido:
        return f"{num(kg * 1000, 0)} mL" if kg < 1 else f"{num(kg, 2)} L"
    return f"{num(kg * 1000, 0)} g" if kg < 1 else f"{num(kg, 2)} kg"


def es_liquido(nombre):
    n = nombre.upper()
    return "LIQ" in n or "LÍQ" in n


def estado(pct):
    if pct is None:
        return "⚪", "Sin dato"
    if pct < 75:
        return "🔴", "Falta"
    if pct < 90:
        return "🟡", "Un poco bajo"
    if pct <= 110:
        return "✅", "Bien"
    if pct <= 125:
        return "🟡", "Un poco alto"
    return "🔴", "Se pasa"


def contenido(cat_row, n):
    return cat_row["N_NO3"] + cat_row["N_NH4"] if n == "N_Total" else cat_row[n]


@st.cache_data(show_spinner=False)
def dosis_auto_cache(productos, req_items, nutrientes, catalogo_df, fijos_items=()):
    return calcular_dosis_automatica(list(productos), catalogo_df, dict(req_items), list(nutrientes),
                                     fijos=dict(fijos_items))


def pcts_mezcla(productos, catalogo_df, req, nut, fijos, iters=1500):
    dos = calcular_dosis_automatica(list(productos), catalogo_df, req, list(nut), iteraciones=iters, fijos=fijos)
    cat = catalogo_df.set_index("Producto")
    out = {}
    for n in nut:
        if req.get(n, 0) <= 0:
            continue
        ap = sum(dos.get(q, 0.0) * contenido(cat.loc[q], n) / 100 for q in productos)
        out[n] = ap / req[n] * 100
    return out


def peor_desvio(pc):
    return max((abs(v - 100) for v in pc.values()), default=0.0)


def puntaje(pc):
    return sum(min(abs(v - 100), 150) ** 2 for v in pc.values())


@st.cache_data(show_spinner=False)
def buscar_cuadre(productos, req_items, nut, catalogo_df, fijos_items):
    """Busca qué fertilizante agregar (1 o 2) o quitar para que todo quede cerca del 100 %."""
    req, fijos, prods = dict(req_items), dict(fijos_items), list(productos)
    base = pcts_mezcla(prods, catalogo_df, req, nut, fijos)
    cat = catalogo_df.set_index("Producto")
    deficit = [n for n, v in base.items() if v < 95]
    cands = []
    for q in catalogo_df["Producto"]:
        if q in prods or "CLORURO" in q.upper():   # el cloruro no se sugiere en tomate (salinidad)
            continue
        fila = cat.loc[q]
        if deficit and not any(contenido(fila, n) > 0 for n in deficit):
            continue
        if not any(contenido(fila, n) > 0 for n in nut):
            continue
        cands.append(q)
    opciones = []
    for q in cands:
        pc = pcts_mezcla(prods + [q], catalogo_df, req, nut, fijos)
        opciones.append((puntaje(pc), "agregar", [q], pc))
    for q in prods:
        if q in fijos or len(prods) < 2:
            continue
        resto = [x for x in prods if x != q]
        pc = pcts_mezcla(resto, catalogo_df, req, nut, fijos)
        opciones.append((puntaje(pc), "quitar", [q], pc))
    if not opciones:
        return {"base": base, "accion": None}
    opciones.sort(key=lambda o: o[0])
    mejor = opciones[0]
    if mejor[1] == "agregar" and peor_desvio(mejor[3]) > 10:
        # probar un segundo producto sobre los 5 mejores primeros
        primeros = [o for o in opciones if o[1] == "agregar"][:5]
        for _, _, (q1,), _ in primeros:
            for q2 in cands:
                if q2 == q1:
                    continue
                pc = pcts_mezcla(prods + [q1, q2], catalogo_df, req, nut, fijos)
                if puntaje(pc) < mejor[0] * 0.8:
                    mejor = (puntaje(pc), "agregar", [q1, q2], pc)
    if mejor[0] >= puntaje(base) * 0.95:
        return {"base": base, "accion": None}
    return {"base": base, "accion": mejor[1], "productos": mejor[2], "pcts": mejor[3],
            "ok": peor_desvio(mejor[3]) <= 10}


def quitar_producto(key, prod):
    st.session_state[key] = [x for x in st.session_state.get(key, []) if x != prod]


def aplicar_cuadre(key, accion, prods):
    if accion == "agregar":
        for q in prods:
            agregar_producto(key, q)
    else:
        for q in prods:
            quitar_producto(key, q)


def fijar_dosis(e, prod, key):
    f = dict(cfg["etapas"][e].get("fijos", {}))
    f[prod] = float(st.session_state[key])
    cfg["etapas"][e]["fijos"] = f
    guardar_config(cfg)


def liberar_dosis(e, prod, key):
    f = dict(cfg["etapas"][e].get("fijos", {}))
    f.pop(prod, None)
    cfg["etapas"][e]["fijos"] = f
    guardar_config(cfg)
    st.session_state.pop(key, None)


def liberar_todas(e):
    cfg["etapas"][e]["fijos"] = {}
    guardar_config(cfg)
    for k in [k for k in st.session_state if k.startswith(f"dose_{e}_")]:
        del st.session_state[k]


DIAS = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
PATRON_DIAS = {1: [0], 2: [0, 3], 3: [0, 2, 4], 4: [0, 1, 3, 4], 5: [0, 1, 2, 3, 4], 6: [0, 1, 2, 3, 4, 5],
               7: [0, 1, 2, 3, 4, 5, 6]}
MODOS_PLAN = ["📅 Por días: un solo tanque cada día (más fácil)", "🅰️🅱️ Dos tanques A y B todos los días"]
TIPO_DIA = {"ca": "🟦 Día de calcio", "ps": "🟧 Día de fósforo, potasio y azufre", "todo": "Mezcla completa"}


def plan_por_dias(res, cat_i, fxs):
    """Reparte la dosis semanal en días. El calcio va en días distintos a fosfatos y sulfatos."""
    grupo = {}
    for p in res["Producto"]:
        t, _ = proponer_tanque(cat_i.loc[p])
        grupo[p] = "ca" if t == "A" and cat_i.at[p, "CaO"] >= 1 else ("ps" if t == "B" or cat_i.at[p, "CaO"] >= 1 else "todo")
    # quelatos sin calcio (t == "A") se aplican con el calcio, lejos de los fosfatos
    for p in res["Producto"]:
        t, _ = proponer_tanque(cat_i.loc[p])
        if t == "A" and grupo[p] == "todo":
            grupo[p] = "ca_suave"
    kg = dict(zip(res["Producto"], res["Lote_semana_kg"]))
    w_ca = sum(v for p, v in kg.items() if grupo[p] == "ca")
    w_ps = sum(v for p, v in kg.items() if grupo[p] == "ps")
    idx = PATRON_DIAS[min(max(fxs, 1), 7)]
    n = len(idx)
    if w_ca > 0 and w_ps > 0:
        if n < 2:
            return None
        n_ca = min(max(round(n * w_ca / (w_ca + w_ps)), 1), n - 1)
        pos_ca = {int((i + 0.5) * n / n_ca) for i in range(n_ca)}
        tipos = ["ca" if i in pos_ca else "ps" for i in range(n)]
    else:
        tipos = ["todo"] * n
    plan = [{"dia": DIAS[j], "tipo": tipos[i], "items": []} for i, j in enumerate(idx)]
    for p, v in kg.items():
        g = grupo[p]
        if g == "ca":
            dias_p = [d_ for d_ in plan if d_["tipo"] in ("ca", "todo")]
        elif g == "ps":
            dias_p = [d_ for d_ in plan if d_["tipo"] in ("ps", "todo")]
        elif g == "ca_suave":
            dias_p = [d_ for d_ in plan if d_["tipo"] in ("ca", "todo")] or plan
        else:
            dias_p = plan
        for d_ in dias_p:
            d_["items"].append((p, v / len(dias_p)))
    return plan


def agregar_producto(key, prod):
    actual = list(st.session_state.get(key, []))
    if prod not in actual:
        actual.append(prod)
    st.session_state[key] = actual


def guardar_si_cambia(e, clave, valor):
    if cfg["etapas"][e].get(clave) != valor:
        cfg["etapas"][e][clave] = valor
        guardar_config(cfg)


# ------------------------------------------------------------------
# ENCABEZADO
# ------------------------------------------------------------------
st.title("🍅 Fertilización del Tomate")
st.write("Elige tus fertilizantes y la app te dice **cuánto aplicar** y **cómo preparar los tanques**.")

tab_main, tab_res, tab_adv = st.tabs(["🍅 Mi fertilización", "📋 Resumen y copia", "⚙️ Configuración avanzada"])

# ==========================================
# PESTAÑA PRINCIPAL (SENCILLA)
# ==========================================
def _principal():
    global df_dosis
    with st.expander("❓ ¿Cómo se usa? (toca aquí)"):
        st.markdown(
            "1. Escribe **cuántas plantas** tienes y en qué **etapa** está el cultivo.\n"
            "2. **Elige los fertilizantes** que tienes en la finca.\n"
            "3. La app calcula **sola** cuánto aplicar y te dice si a la planta le **falta** o le **sobra** algo.\n"
            "4. Mira **cómo preparar los tanques A y B** y descarga la receta.\n\n"
            "Todo se guarda solo. Lo técnico (extracciones, % por etapa, catálogo) está en ⚙️ Configuración avanzada.")

    # ---------------- PASO 1 ----------------
    st.markdown("### 1️⃣ Tu cultivo")
    with st.container(border=True):
        c1, c2 = st.columns(2)
        if "plantas_main" not in st.session_state:
            st.session_state["plantas_main"] = int(cfg["plantas_sembradas"])
        plantas = c1.number_input("🌱 ¿Cuántas plantas tienes?", min_value=1, step=100, key="plantas_main")
        campo_prod = "prod_estandar" if cfg["base_requerimiento"] == "Producción estándar" else "prod_objetivo"
        if "prod_main" not in st.session_state:
            st.session_state["prod_main"] = float(cfg[campo_prod])
        prod = c2.number_input("🍅 ¿Cuántos kg de tomate esperas por planta?", min_value=0.5, max_value=30.0,
                               step=0.5, format="%.1f", key="prod_main")
        if int(plantas) != cfg["plantas_sembradas"] or float(prod) != float(cfg[campo_prod]):
            cfg["plantas_sembradas"], cfg[campo_prod] = int(plantas), float(prod)
            guardar_config(cfg)
        d = diseno(cfg)
        req = requerimiento_ciclo(cfg, d)

        etapa = st.radio("📅 ¿En qué etapa está el cultivo?", ETAPAS, horizontal=True, key="etapa_sel",
                         format_func=lambda e: f"{ICONO_ETAPA[e]} {e.split(' - ')[1]} ({cfg['etapas'][e]['semanas']} sem)")
        info = cfg["etapas"][etapa]
        k_fxs = f"fxs_{etapa}"
        if k_fxs not in st.session_state:
            st.session_state[k_fxs] = int(info["ferti_semana"])
        fxs = st.number_input("💧 ¿Cuántas veces fertilizas por semana?", min_value=1, max_value=7, step=1, key=k_fxs)
        guardar_si_cambia(etapa, "ferti_semana", int(fxs))
        sem = max(int(info["semanas"]), 1)
        fxs = max(int(fxs), 1)

        if "nivel_main" not in st.session_state:
            st.session_state["nivel_main"] = int(cfg.get("nivel", 100))
        nivel = st.select_slider("💰 ¿A qué nivel quieres fertilizar?", options=[20, 30, 40, 50, 60, 70, 80, 90, 100],
                                 key="nivel_main",
                                 format_func=lambda v: f"{v}%" + (" (lo ideal)" if v == 100 else ""),
                                 help="100% = todo lo que la planta necesita. Si el presupuesto no alcanza, bájalo.")
        if int(nivel) != int(cfg.get("nivel", 100)):
            cfg["nivel"] = int(nivel)
            guardar_config(cfg)
        if nivel < 100:
            st.warning(f"Vas a aplicar el **{nivel}%** de lo que la planta necesita. Ahorras fertilizante, "
                       "pero la producción puede bajar.")

    sol = requerimiento_etapa(cfg, req, etapa)
    fac = d["area_ha"] / sem   # kg/ha-etapa -> kg por semana para las plantas
    req_ideal = {"N_Total": (sol["N_NO3"] + sol["N_NH4"]) * fac, **{n: sol[n] * fac for n in REQ_NUT[1:]}}
    req_sem = {n: v * nivel / 100 for n, v in req_ideal.items()}   # lo que se va a aplicar según el nivel

    # ---------------- PASO 2 ----------------
    st.markdown("### 2️⃣ Elige tus fertilizantes")
    k_sel = f"sel_{etapa}"
    if k_sel not in st.session_state:
        previos = info.get("productos")
        if previos is None:
            previos = df_dosis[df_dosis["Etapa"] == etapa]["Producto"].tolist()
        st.session_state[k_sel] = [p for p in previos if p in set(catalogo["Producto"])]
    with st.container(border=True):
        elegidos = st.multiselect("Escribe el nombre para buscarlo y tócalo para agregarlo",
                                  options=sorted(catalogo["Producto"].tolist()), key=k_sel,
                                  placeholder="Ej: Calcinit, MKP, Sulfato de magnesio…")
        guardar_si_cambia(etapa, "productos", list(elegidos))
        k_mic = f"micros_{etapa}"
        if k_mic not in st.session_state:
            st.session_state[k_mic] = bool(info.get("micros", False))
        micros = st.toggle("Incluir también micronutrientes (hierro, zinc, boro…)", key=k_mic)
        guardar_si_cambia(etapa, "micros", bool(micros))

    nut_eval = MACROS + (MICROS if micros else [])

    if not elegidos:
        st.info("👆 Elige al menos un fertilizante para ver cuánto aplicar.")
        return

    # Cálculo automático, respetando los productos que la persona fijó
    fijos = {p: float(v) for p, v in info.get("fijos", {}).items() if p in elegidos}
    dosis_final = dosis_auto_cache(tuple(elegidos), tuple(sorted(req_sem.items())), tuple(nut_eval), catalogo,
                                   tuple(sorted(fijos.items())))
    dosis_final = {p: float(dosis_final.get(p, 0.0)) for p in elegidos}
    if nivel < 100:
        dosis_100 = dosis_auto_cache(tuple(elegidos), tuple(sorted(req_ideal.items())), tuple(nut_eval), catalogo,
                                     tuple(sorted(fijos.items())))
    else:
        dosis_100 = dosis_final

    # guardar dosis usadas (para el resumen del ciclo)
    actuales = df_dosis[df_dosis["Etapa"] == etapa]
    if dict(zip(actuales["Producto"], actuales["Dosis_lote_semana"].round(6))) != {p: round(v, 6) for p, v in dosis_final.items()}:
        df_dosis = pd.concat([df_dosis[df_dosis["Etapa"] != etapa],
                              pd.DataFrame({"Etapa": etapa, "Producto": list(dosis_final),
                                            "Dosis_lote_semana": list(dosis_final.values())})], ignore_index=True)
        guardar_dosis(df_dosis)

    df_uso = pd.DataFrame({"Producto": list(dosis_final), "Dosis_lote_semana": list(dosis_final.values())})
    res = calcular_dosis(df_uso, catalogo, d, sem, fxs)
    cat_i = catalogo.set_index("Producto")

    # ---------------- PASO 3 ----------------
    st.markdown("### 3️⃣ Cuánto aplicar en la semana")
    st.caption(f"Cantidades para **todas tus {num(d['plantas'], 0)} plantas juntas**, en una semana. "
               f"En el paso 4 está cómo repartirlo día por día.")
    if nivel < 100:
        tot_100, tot_niv = sum(dosis_100.values()), sum(dosis_final.values())
        with st.container(border=True):
            st.markdown(f"💰 **Fertilización al {nivel}%**  \n"
                        f"Al 100% serían **{num(tot_100, 2)} kg** por semana · al {nivel}% son **{num(tot_niv, 2)} kg**  \n"
                        f"<span style='color:green'>Ahorras {num(max(tot_100 - tot_niv, 0), 2)} kg de fertilizante "
                        f"por semana</span>", unsafe_allow_html=True)
    st.info("✋ ¿Quieres más de un producto y menos de otro? Súbele o bájale con **−** y **+**. "
            "La app ajusta los demás para que la planta siga recibiendo lo que necesita.")
    for p in elegidos:
        liq = es_liquido(p)
        fijo = p in fijos
        k = f"dose_{etapa}_{p}"
        if not fijo or k not in st.session_state:
            st.session_state[k] = round(float(dosis_final[p]), 2)
        with st.container(border=True):
            st.markdown(f"**{p}**  \n" + ("<span style='color:#b26a00'>🔒 Cantidad puesta por ti</span>" if fijo
                                          else "<span style='color:gray'>🤖 Calculado por la app</span>"),
                        unsafe_allow_html=True)
            st.number_input(f"{'Litros' if liq else 'kg'} por semana (todo el lote)", min_value=0.0, step=0.1,
                            format="%.2f", key=k, on_change=fijar_dosis, args=(etapa, p, k))
            g_pl = dosis_final[p] * 1000 / max(d["plantas"], 1)
            if dosis_final[p] > 0:
                st.caption(f"= {num(g_pl, 2)} {'mL' if liq else 'g'} por planta a la semana")
            else:
                st.caption("La app no lo necesita con esta mezcla. Súbele si de todas formas quieres aplicarlo.")
            if fijo:
                st.button("↩️ Que lo calcule la app", key=f"lib_{etapa}_{p}", on_click=liberar_dosis,
                          args=(etapa, p, k))
    if len(fijos) > 1:
        st.button("↩️ Volver todo a automático", on_click=liberar_todas, args=(etapa,), key=f"lib_all_{etapa}")

    # ¿Cubre lo que necesita la planta?
    st.markdown("#### ¿La planta recibe lo que necesita?")
    aporte = {n: 0.0 for n in nut_eval}
    for n in nut_eval:
        if n == "N_Total":
            aporte[n] = (res["N_NO3"].sum() + res["N_NH4"].sum()) * fac if not res.empty else 0.0
        else:
            aporte[n] = res[n].sum() * fac if not res.empty else 0.0
    pcts = {n: (aporte[n] / req_sem[n] * 100 if req_sem.get(n) else None) for n in nut_eval}
    pcts_ideal = {n: (aporte[n] / req_ideal[n] * 100 if req_ideal.get(n) else None) for n in nut_eval}
    if nivel < 100:
        st.caption(f"El semáforo compara contra tu plan al **{nivel}%**. Frente a lo ideal (100%), la planta recibe "
                   f"en promedio el **{num(sum(v for v in pcts_ideal.values() if v) / max(len([v for v in pcts_ideal.values() if v]), 1), 0)}%**.")
    with st.container(border=True):
        lineas = []
        for n in nut_eval:
            ico, txt = estado(pcts[n])
            lineas.append(f"{ico} **{NOMBRES[n]}** — {txt}" + (f" ({num(pcts[n], 0)}%)" if pcts[n] is not None else ""))
        st.markdown("  \n".join(lineas))

    fuera = [n for n in nut_eval if pcts[n] is not None and not 90 <= pcts[n] <= 110]
    if fuera:
        cat_sel = catalogo.set_index("Producto").loc[elegidos]
        sin_fuente = [n for n in nut_eval if req_sem.get(n) and
                      not any(contenido(cat_sel.loc[q], n) > 0 for q in elegidos)]
        texto = ("ℹ️ **Esto es lo más cerca del 100 % que se puede llegar con los fertilizantes que elegiste.** "
                 "Cada fertilizante trae varios nutrientes juntos (por ejemplo, el Calcinit da calcio pero también "
                 "nitrógeno), así que al subir uno se mueve otro. La app reparte la diferencia para que ningún "
                 "nutriente quede muy lejos.")
        if sin_fuente:
            texto += ("  \n❗ Ninguno de tus fertilizantes trae " +
                      ", ".join(NOMBRES[n].split(" (")[0].lower() for n in sin_fuente) + ".")
        if fijos:
            texto += "  \n🔒 Tienes cantidades puestas por ti; si las sueltas, la app puede acercarse más."
        st.info(texto)

    with st.expander("🔢 Ver el detalle en números"):
        det = pd.DataFrame({"Nutriente": [NOMBRES[n] for n in nut_eval],
                            "Ideal 100% (kg/semana)": [req_ideal[n] for n in nut_eval],
                            f"Plan al {nivel}% (kg/semana)": [req_sem[n] for n in nut_eval],
                            "Recibe (kg/semana)": [aporte[n] for n in nut_eval],
                            "% del plan": [pcts[n] for n in nut_eval],
                            "% de lo ideal": [pcts_ideal[n] for n in nut_eval]})
        st.dataframe(det.style.format({c: co(3) for c in det.columns[1:4]} |
                                      {"% del plan": lambda v: "–" if pd.isna(v) else f"{num(v, 0)}%", "% de lo ideal": lambda v: "–" if pd.isna(v) else f"{num(v, 0)}%"}, na_rep="-"),
                     hide_index=True, width="stretch")

    # ---------------- PASO 4 ----------------
    st.markdown("### 4️⃣ Plan de la semana")
    tq_txt = pd.DataFrame()
    plan_df = pd.DataFrame()
    plan = None
    k_modo = f"modo_plan_{etapa}"
    st.session_state.setdefault(k_modo, info.get("modo_plan", MODOS_PLAN[0]))
    modo_plan = st.radio("¿Cómo quieres aplicar?", MODOS_PLAN, key=k_modo,
                         help="Por días: cada día preparas UN solo tanque. Dos tanques: todos los días inyectas A y B.")
    guardar_si_cambia(etapa, "modo_plan", modo_plan)
    if res.empty:
        st.info("Cuando haya cantidades a aplicar, aquí verás el plan.")
    elif modo_plan == MODOS_PLAN[0]:
        plan = plan_por_dias(res, cat_i, fxs)
        if plan is None:
            st.warning("Con 1 sola fertilización por semana no se puede separar el calcio de los fosfatos y "
                       "sulfatos. Fertiliza al menos 2 veces por semana o usa la opción de dos tanques A y B.")
        else:
            k_vd = f"vol_dia_{etapa}"
            st.session_state.setdefault(k_vd, float(info.get("vol_dia", 200.0)))
            vol_dia = st.number_input("Litros del tanque donde preparas la mezcla", min_value=1.0, step=10.0,
                                      format="%.0f", key=k_vd)
            guardar_si_cambia(etapa, "vol_dia", float(vol_dia))
            st.caption("El calcio va en días distintos a los fosfatos y sulfatos. Así, lo de cada día se mezcla "
                       "en **un solo tanque** sin que se forme piedra.")
            filas_plan = []
            for dia in plan:
                for prod_, kg_ in dia["items"]:
                    filas_plan.append({"Día": dia["dia"], "Producto": prod_, "kg": round(kg_, 3)})
            grupos = []   # días con exactamente la misma mezcla se muestran juntos
            for dia in plan:
                firma_d = (dia["tipo"], tuple((p_, round(k_, 3)) for p_, k_ in dia["items"]))
                for g_ in grupos:
                    if g_["firma"] == firma_d:
                        g_["dias"].append(dia["dia"])
                        break
                else:
                    grupos.append({"firma": firma_d, "dias": [dia["dia"]], "dia": dia})
            for g_ in grupos:
                dia = g_["dia"]
                nombres = g_["dias"]
                titulo = nombres[0] if len(nombres) == 1 else ", ".join(nombres[:-1]) + " y " + nombres[-1]
                with st.container(border=True):
                    st.markdown(f"#### {titulo}  \n<span style='color:gray'>{TIPO_DIA[dia['tipo']]}</span>",
                                unsafe_allow_html=True)
                    lineas = [f"- **{cantidad(kg_, es_liquido(prod_))}** de {prod_}" for prod_, kg_ in dia["items"]]
                    st.markdown("\n".join(lineas))
                    if len(nombres) > 1:
                        st.caption(f"La misma mezcla cada uno de esos {len(nombres)} días.")
                    tot = sum(k for _, k in dia["items"])
                    conc = tot * 1000 / vol_dia
                    if conc > 250:
                        st.warning(f"Muy concentrado ({num(conc, 0)} g por litro). Usa un tanque más grande.")
            plan_df = pd.DataFrame(filas_plan)
            st.caption("👉 Llena 2/3 del tanque con agua, disuelve un producto a la vez revolviendo y completa con agua.")

    if modo_plan.startswith("🅰️"):
        if res.empty:
            st.info("Cuando haya cantidades a aplicar, aquí verás qué va en cada tanque.")
        else:
            with st.container(border=True):
                t1, t2, t3 = st.columns(3)
                k_base = f"tq_base_{etapa}"
                base_tq = t1.radio("Preparo los tanques para:", ["Cada fertilización", "Toda la semana"], key=k_base,
                                   help=f"Cada fertilización = lo de un día de riego con fertilizante ({fxs} por semana)")
                k_va, k_vb = f"vol_a_{etapa}", f"vol_b_{etapa}"
                st.session_state.setdefault(k_va, float(info.get("vol_a", 200.0)))
                st.session_state.setdefault(k_vb, float(info.get("vol_b", 200.0)))
                vol_a = t2.number_input("Litros del tanque A", min_value=1.0, step=10.0, format="%.0f", key=k_va)
                vol_b = t3.number_input("Litros del tanque B", min_value=1.0, step=10.0, format="%.0f", key=k_vb)
                guardar_si_cambia(etapa, "vol_a", float(vol_a))
                guardar_si_cambia(etapa, "vol_b", float(vol_b))

            col_kg = "Por_aplicacion_kg" if base_tq == "Cada fertilización" else "Lote_semana_kg"
            tq = res[["Producto", col_kg]].rename(columns={col_kg: "kg"}).reset_index(drop=True)
            props = [proponer_tanque(cat_i.loc[p]) for p in tq["Producto"]]
            tq["Tanque"] = [t for t, _ in props]
            tq["Motivo"] = [m for _, m in props]
            carga = {"A": tq.loc[tq["Tanque"] == "A", "kg"].sum(), "B": tq.loc[tq["Tanque"] == "B", "kg"].sum()}
            for i_, r in tq[tq["Tanque"] == "A/B"].sort_values("kg", ascending=False).iterrows():
                destino = "A" if carga["A"] <= carga["B"] else "B"
                tq.at[i_, "Tanque"] = destino
                carga[destino] += r["kg"]
            cambios = dict(info.get("tanques", {}))
            tq["Tanque"] = [cambios.get(p_, t_) for p_, t_ in zip(tq["Producto"], tq["Tanque"])]

            ca_, cb_ = st.columns(2)
            for col_, t_, vol, color in [(ca_, "A", vol_a, "🟦"), (cb_, "B", vol_b, "🟧")]:
                sub = tq[tq["Tanque"] == t_]
                with col_.container(border=True):
                    st.markdown(f"#### {color} Tanque {t_}")
                    st.caption(f"{num(vol, 0)} litros de agua")
                    if sub.empty:
                        st.write("— Vacío —")
                        continue
                    for _, r in sub.iterrows():
                        st.markdown(f"- **{cantidad(r['kg'], es_liquido(r['Producto']))}** de {r['Producto']}")
                    conc = sub["kg"].sum() * 1000 / vol
                    if conc > 250:
                        st.warning(f"Muy concentrado ({num(conc, 0)} g por litro): puede no disolverse. "
                                   "Usa más agua o prepáralo para cada fertilización.")

            comp_tq = {t_: tq.loc[tq["Tanque"] == t_, "Producto"].tolist() for t_ in "AB"}
            problema = False
            for t_ in "AB":
                con_ca = [p_ for p_ in comp_tq[t_] if cat_i.at[p_, "CaO"] >= 1]
                con_ps = [p_ for p_ in comp_tq[t_] if cat_i.at[p_, "P2O5"] >= 1 or cat_i.at[p_, "S"] >= 1]
                if [x for x in con_ca if x not in con_ps] and [x for x in con_ps if x not in con_ca]:
                    problema = True
                    st.error(f"❌ En el tanque {t_} hay calcio junto con fosfatos o sulfatos. Se forma una piedra "
                             "que tapa los goteros. Cámbialos de tanque abajo.")
                for x in [x for x in con_ca if x in con_ps]:
                    st.warning(f"⚠️ {x} trae calcio y fosfato/sulfato juntos. Revisa la etiqueta o aplícalo aparte.")
            if not problema:
                st.success("✅ La mezcla está bien: el calcio (tanque A) no se junta con fosfatos ni sulfatos (tanque B).")

            with st.expander("🔄 Cambiar un fertilizante de tanque"):
                st.caption("La app ya los separó. Cámbialos solo si sabes lo que haces.")
                for _, r in tq.iterrows():
                    cc1, cc2 = st.columns([3, 1])
                    cc1.markdown(f"{r['Producto']}  \n<small>{r['Motivo']}</small>", unsafe_allow_html=True)
                    nuevo = cc2.radio("Tanque", ["A", "B"], index=0 if r["Tanque"] == "A" else 1, horizontal=True,
                                      key=f"mv_{etapa}_{r['Producto']}", label_visibility="collapsed")
                    if nuevo != r["Tanque"]:
                        cambios[r["Producto"]] = nuevo
                        guardar_si_cambia(etapa, "tanques", cambios)
                        st.rerun()
                if cambios and st.button("↩️ Volver a la propuesta de la app", key=f"reset_tq_{etapa}"):
                    guardar_si_cambia(etapa, "tanques", {})
                    for k in [k for k in st.session_state if k.startswith(f"mv_{etapa}_")]:
                        del st.session_state[k]
                    st.rerun()
            st.caption("👉 Llena 2/3 del tanque con agua, disuelve un producto a la vez revolviendo y completa con agua.")
            tq_txt = tq


    # ---------------- PASO 5: PPM ----------------
    st.markdown("### 5️⃣ ppm que aportas")
    ppm_nut_df = pd.DataFrame()
    if res.empty:
        st.info("Cuando haya cantidades a aplicar, aquí verás cuántas ppm aportan.")
    else:
        with st.container(border=True):
            k_cc = f"cc_riego_{etapa}"
            st.session_state.setdefault(k_cc, int(info.get("cc_riego", 1200)))
            cc = st.number_input("💧 ¿Cuánta agua recibe cada planta en cada riego con fertilizante? (cc)",
                                 min_value=50, max_value=10000, step=100, key=k_cc,
                                 help="Depende de la etapa. Ej: 1.200 cc = 1,2 litros por planta en cada riego")
            guardar_si_cambia(etapa, "cc_riego", int(cc))
            litros_riego = cc * d["plantas"] / 1000
            litros_sem = litros_riego * fxs
            st.caption(f"= **{num(litros_riego, 0)} litros** en cada riego para tus {num(d['plantas'], 0)} plantas · "
                       f"{num(litros_sem, 0)} litros en la semana ({fxs} riegos)")
            oxido = st.toggle("Ver P, K, Ca y Mg como óxido (P2O5, K2O, CaO, MgO)", key="ppm_oxido")

        formas = [(et, n, f) for et, n, f in PPM_FORMAS]
        if oxido:
            cambio = {"P2O5": "P2O5", "K2O": "K2O", "CaO": "CaO", "MgO": "MgO"}
            formas = [(cambio[n], n, 1.0) if n in cambio else (et, n, f) for et, n, f in formas]

        # gramos de cada nutriente en la semana -> por riego (promedio)
        kg_sem = {n: res[n].sum() * fac for n in NUTRIENTES}
        kg_sem["N_Total"] = kg_sem["N_NO3"] + kg_sem["N_NH4"]
        rq_sem_n = {"N_Total": req_sem["N_Total"],
                    "N_NO3": sol["N_NO3"] * fac * nivel / 100, "N_NH4": sol["N_NH4"] * fac * nivel / 100,
                    **{n: req_sem[n] for n in REQ_NUT[1:]}}
        filas = []
        for et, n, f in formas:
            g_r = kg_sem[n] * f * 1000 / fxs          # gramos del nutriente en cada riego
            if g_r <= 0 and n in MICROS and not micros:
                continue
            ppm_r = g_r * 1000 / litros_riego
            filas.append({"Nutriente": et,
                          "ppm en cada riego": ppm_r,
                          "ppm que necesita (cada riego)": rq_sem_n[n] * f * 1e6 / fxs / litros_riego,
                          "Gramos por riego": g_r,
                          "ppm acumuladas en la semana": ppm_r * fxs,
                          f"ppm acumuladas en {sem} semanas": ppm_r * fxs * sem})
        ppm_nut_df = pd.DataFrame(filas)
        st.markdown("**Por nutriente** (en cada riego)")
        vista_n = ppm_nut_df[["Nutriente", "ppm en cada riego", "ppm que necesita (cada riego)"]].rename(
            columns={"ppm en cada riego": "Pones", "ppm que necesita (cada riego)": "Necesita"})
        st.dataframe(vista_n.style.format({c: co(1) for c in ["Pones", "Necesita"]}),
                     hide_index=True, width="stretch")
        with st.expander("Ver gramos por riego y ppm acumuladas (semana y etapa)"):
            st.dataframe(ppm_nut_df.drop(columns=["ppm en cada riego", "ppm que necesita (cada riego)"]).style.format(
                {c: co(1) for c in ppm_nut_df.columns if c != "Nutriente"}), hide_index=True, width="stretch")
        st.caption("ppm = gramos × 1.000 ÷ litros de agua del riego. Las **ppm acumuladas** suman todos los riegos "
                   f"({fxs} por semana, {fxs * sem} en la etapa). NO3⁻ (ion) es el valor que se compara con el HORIBA."
                   + (" En el plan por días, cada día lleva productos distintos: esto es el promedio; abajo ves cada día."
                      if plan else ""))

        st.markdown("**Por fertilizante**")
        vistas = ["Cada riego", "La semana", f"Las {sem} semanas"]
        vista_ppm = st.radio("Ver", vistas, horizontal=True, key=f"vista_ppm_{etapa}", label_visibility="collapsed")
        mult = {vistas[0]: 1, vistas[1]: fxs, vistas[2]: fxs * sem}[vista_ppm]
        filas_p = []
        for _, r in res.iterrows():
            fila = {"Fertilizante": r["Producto"], "Gramos": r["Lote_semana_kg"] * 1000 / fxs * mult}
            for et, n, f in formas:
                if n in ("N_NO3", "N_NH4"):
                    continue
                kg_n = (r["N_NO3"] + r["N_NH4"]) * fac if n == "N_Total" else r[n] * fac
                fila[f"ppm {et}"] = kg_n * f * 1e6 / fxs / litros_riego * mult
            filas_p.append(fila)
        pp = pd.DataFrame(filas_p)
        pp = pp.loc[:, (pp != 0).any(axis=0)]
        tot = {"Fertilizante": "TOTAL", **{c: pp[c].sum() for c in pp.columns if c != "Fertilizante"}}
        pp = pd.concat([pp, pd.DataFrame([tot])], ignore_index=True)
        st.dataframe(pp.style.format({c: co(1) for c in pp.columns if c != "Fertilizante"}),
                     hide_index=True, width="stretch")
        st.caption("Gramos para todo el lote. " + {1: "ppm de un riego (promedio).", fxs: "ppm acumuladas en la semana.",
                                                    fxs * sem: f"ppm acumuladas en {sem} semanas."}[mult])

        if plan:
            with st.expander("📅 Ver ppm de cada día del plan"):
                filas_d = []
                for dia in plan:
                    fila = {"Día": dia["dia"]}
                    for et, n, f in formas:
                        if n in ("N_NO3", "N_NH4") or (n in MICROS and not micros):
                            continue
                        g = 0.0
                        for prod_, kg_ in dia["items"]:
                            c_ = cat_i.loc[prod_]
                            pct_ = (c_["N_NO3"] + c_["N_NH4"]) if n == "N_Total" else c_[n]
                            g += kg_ * 1000 * pct_ / 100 * f
                        fila[f"ppm {et}"] = g * 1000 / litros_riego
                    filas_d.append(fila)
                pdia = pd.DataFrame(filas_d)
                pdia = pdia.loc[:, (pdia != 0).any(axis=0)]
                st.dataframe(pdia.style.format({c: co(1) for c in pdia.columns if c != "Día"}),
                             hide_index=True, width="stretch")


    # ---------------- DESCARGA ----------------
    receta = res[["Producto", "Por_aplicacion_kg", "Lote_semana_kg", "G_planta_semana", "Cantidad_lote_kg"]].rename(columns={
        "Por_aplicacion_kg": "kg en cada fertilización", "Lote_semana_kg": "kg por semana",
        "G_planta_semana": "g por planta por semana", "Cantidad_lote_kg": "kg toda la etapa"})
    if not tq_txt.empty:
        receta = receta.merge(tq_txt[["Producto", "Tanque"]], on="Producto", how="left")
    estado_df = pd.DataFrame({"Nutriente": [NOMBRES[n] for n in nut_eval],
                              "Estado": [estado(pcts[n])[1] for n in nut_eval],
                              "% del plan": [round(pcts[n] or 0) for n in nut_eval],
                              "% de lo ideal": [round(pcts_ideal[n] or 0) for n in nut_eval]})
    datos_df = pd.DataFrame({"Dato": ["Etapa", "Plantas", "Fertilizaciones por semana", "Semanas de la etapa",
                                      "Nivel de fertilización", "Fecha"],
                             "Valor": [etapa, d["plantas"], fxs, sem, f"{nivel}%", f"{datetime.now():%Y-%m-%d}"]})
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        datos_df.to_excel(w, index=False, sheet_name="Receta", startrow=0)
        receta.to_excel(w, index=False, sheet_name="Receta", startrow=len(datos_df) + 2)
        estado_df.to_excel(w, index=False, sheet_name="Nutrientes")
        if not plan_df.empty:
            plan_df.to_excel(w, index=False, sheet_name="Plan semanal")
        if not ppm_nut_df.empty:
            ppm_nut_df.to_excel(w, index=False, sheet_name="ppm")
    st.download_button("📥 Descargar la receta (Excel)", data=buf.getvalue(), type="primary", width="stretch",
                       file_name=f"receta_{etapa.split(' - ')[1].lower()}_{datetime.now():%Y%m%d}.xlsx")


with tab_main:
    _principal()

d = diseno(cfg)
req = requerimiento_ciclo(cfg, d)

# ==========================================
# PESTAÑA RESUMEN Y COPIA
# ==========================================
with tab_res:
    st.header("Resumen del ciclo")
    resumen, aportes_ciclo, detalle = [], [], []
    for e in ETAPAS:
        info_e = cfg["etapas"][e]
        r_e = calcular_dosis(df_dosis[df_dosis["Etapa"] == e], catalogo, d,
                             max(int(info_e["semanas"]), 1), max(int(info_e["ferti_semana"]), 1))
        t_e = tabla_cumplimiento(requerimiento_etapa(cfg, req, e), r_e)
        t_e["Etapa"] = e
        aportes_ciclo.append(t_e)
        r_e["Etapa"] = e
        detalle.append(r_e)
        resumen.append({"Etapa": e, "Semanas": info_e["semanas"], "Productos": len(r_e),
                        "g/planta por semana": r_e["G_planta_semana"].sum(), "Total kg lote": r_e["Cantidad_lote_kg"].sum(),
                        "Lote kg/semana": r_e["Lote_semana_kg"].sum(),
                        "Lote kg por fertilización": r_e["Por_aplicacion_kg"].sum()})
    df_resumen = pd.DataFrame(resumen)
    k1, k2, k3 = st.columns(3)
    k1.metric("Semanas de fertilización", f"{df_resumen['Semanas'].sum()}")
    k2.metric("Plantas del lote", num(d["plantas"], 0))
    k3.metric("Total fertilizantes del lote (kg)", num(df_resumen["Total kg lote"].sum(), 2))
    st.dataframe(df_resumen.style.format({"g/planta por semana": co(2),
                                          "Total kg lote": co(2), "Lote kg/semana": co(3),
                                          "Lote kg por fertilización": co(3)}),
                 hide_index=True, width="stretch")

    st.subheader("Cumplimiento por etapa (%)")
    df_ap = pd.concat(aportes_ciclo)
    piv = df_ap.pivot_table(index="Nutriente", columns="Etapa", values="Cumplimiento_%", sort=False, dropna=False)
    sin_conf = [e for e in ETAPAS if df_dosis[(df_dosis["Etapa"] == e) & (df_dosis["Dosis_lote_semana"] > 0)].empty]
    for e in sin_conf:
        if e in piv.columns:
            piv[e] = float("nan")
    piv = piv[(piv.fillna(0) > 0).any(axis=1)]   # quita nutrientes que nadie aporta (ej. micros apagados)
    if sin_conf:
        st.caption("Sin fertilizantes elegidos todavía: " + ", ".join(sin_conf) + " (se muestran con –).")
    if piv.empty:
        st.info("Todavía no has elegido fertilizantes en ninguna etapa.")
    else:
        piv = piv.astype(float)
        piv_txt = piv.map(lambda v: "–" if pd.isna(v) else f"{num(v, 0)}%")
        st.dataframe(piv_txt.style.apply(lambda col: [color_cumpl(piv.at[i, col.name]) for i in col.index]),
                     width="stretch")

    st.subheader("Productos necesarios (todo el ciclo)")
    df_det = pd.concat(detalle) if detalle else pd.DataFrame()
    if not df_det.empty:
        cot = df_det.groupby("Producto", as_index=False).agg(
            Kg_lote=("Cantidad_lote_kg", "sum")).sort_values("Kg_lote", ascending=False)
        cot["g_por_planta_ciclo"] = cot["Kg_lote"] * 1000 / d["plantas"]
        cot = cot.rename(columns={"Kg_lote": "kg para todo el lote", "g_por_planta_ciclo": "g por planta en el ciclo"})
        st.dataframe(cot.style.format({"kg para todo el lote": co(2), "g por planta en el ciclo": co(2)}),
                     hide_index=True, width="stretch")

        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            pd.DataFrame([{**{k: v for k, v in cfg.items() if not isinstance(v, dict)}, **d}]).T.to_excel(
                writer, sheet_name="Diseño", header=["Valor"])
            df_resumen.to_excel(writer, index=False, sheet_name="Resumen")
            cot.to_excel(writer, index=False, sheet_name="Productos")
            df_ap.to_excel(writer, index=False, sheet_name="Cumplimiento")
            df_det.to_excel(writer, index=False, sheet_name="Detalle dosis")
        st.download_button("📥 Descargar programa en Excel", data=output.getvalue(),
                           file_name=f"programa_tomate_{datetime.now():%Y%m%d}.xlsx")

    st.markdown("---")
    st.subheader("💾 Copia de seguridad")
    st.caption("Si la app se reinicia en internet puede perder lo que guardaste. Descarga una copia de vez en "
               "cuando y súbela si ves que se borró.")
    copia = json.dumps({"config": cfg, "dosis": df_dosis.to_dict(orient="records")}, ensure_ascii=False, indent=1)
    st.download_button("📥 Descargar copia", data=copia.encode("utf-8"),
                       file_name=f"copia_fertilizacion_tomate_{datetime.now():%Y%m%d}.json", mime="application/json")
    subido = st.file_uploader("Subir una copia guardada", type="json")
    if subido is not None and st.button("♻️ Recuperar esta copia"):
        try:
            datos = json.load(subido)
            guardar_config(datos["config"])
            guardar_dosis(pd.DataFrame(datos["dosis"], columns=COLS_DOSIS))
            st.session_state.clear()
            st.success("✅ Copia recuperada")
            st.rerun()
        except Exception:
            st.error("Ese archivo no es una copia válida de esta app.")

# ==========================================
# PESTAÑA CONFIGURACIÓN AVANZADA
# ==========================================
with tab_adv:
    st.info("🔧 Esta parte es para el técnico. Si solo vas a fertilizar, no necesitas tocar nada aquí.")
    sub_dis, sub_etp, sub_cat = st.tabs(["Diseño y extracción", "Reparto por etapas", "Catálogo de fertilizantes"])
    with sub_dis:
        st.header("Diseño agronómico")
        with st.form("form_diseno"):
            c1, c2, c3 = st.columns(3)
            with c1:
                dist_surcos = st.number_input("Distancia entre surcos / caminos (m)", 0.1, 5.0, float(cfg["dist_surcos"]), 0.05)
                dist_plantas = st.number_input("Espaciamiento entre plantas (m)", 0.05, 3.0, float(cfg["dist_plantas"]), 0.01)
                plantas = st.number_input("Plantas sembradas en el lote", 1, 10_000_000, int(cfg["plantas_sembradas"]), 100)
            with c2:
                prod_std = st.number_input("Producción estándar (kg/planta)", 0.1, 30.0, float(cfg["prod_estandar"]), 0.5)
                prod_obj = st.number_input("Producción objetivo (kg/planta)", 0.1, 30.0, float(cfg["prod_objetivo"]), 0.5)
                fc = st.number_input("Factor de corrección (F.C.)", 0.1, 3.0, float(cfg["factor_correccion"]), 0.05)
            with c3:
                base = st.radio("Calcular requerimiento con:", ["Producción estándar", "Producción objetivo"],
                                index=0 if cfg["base_requerimiento"] == "Producción estándar" else 1)
                frac_no3 = st.slider("Fracción del N como nitrato (NO3)", 0.0, 1.0, float(cfg["frac_no3"]), 0.05)

            st.markdown("**Extracción (kg por tonelada producida) y % de aporte a suplir con fertilizante**")
            df_ext = pd.DataFrame({
                "Nutriente": [ETIQUETA.get(n, n) for n in REQ_NUT],
                "Extraccion_kg_ton": [cfg["extraccion"][n] for n in REQ_NUT],
                "Factor_suelo": [cfg["aporte_suelo"][n] for n in REQ_NUT],
            })
            df_ext_ed = st.data_editor(df_ext, hide_index=True, width="stretch", disabled=["Nutriente"],
                                       key="ed_ext",
                                       column_config={"Factor_suelo": st.column_config.NumberColumn(
                                           "Factor suelo (1 = 100%)", help="Reduce si el análisis de suelo aporta parte del nutriente")})
            guardar = st.form_submit_button("💾 Guardar diseño")
        if guardar:
            cfg.update({"dist_surcos": dist_surcos, "dist_plantas": dist_plantas, "plantas_sembradas": int(plantas),
                        "prod_estandar": prod_std, "prod_objetivo": prod_obj, "factor_correccion": fc,
                        "base_requerimiento": base, "frac_no3": frac_no3})
            cfg["extraccion"] = dict(zip(REQ_NUT, df_ext_ed["Extraccion_kg_ton"].astype(float)))
            cfg["aporte_suelo"] = dict(zip(REQ_NUT, df_ext_ed["Factor_suelo"].astype(float)))
            guardar_config(cfg)
            for k in ["plantas_main", "prod_main"]:
                st.session_state.pop(k, None)
            st.success("✅ Diseño guardado")
            st.rerun()

        st.markdown("---")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Densidad de siembra", f"{d['densidad']:,.0f} pl/ha")
        m2.metric("Área del lote", f"{d['area_ha']:.3f} ha")
        m3.metric("Prod. estándar", f"{d['ton_std']:,.1f} t/ha")
        m4.metric("Prod. objetivo", f"{d['ton_obj']:,.1f} t/ha")

        st.subheader(f"Requerimiento del ciclo (kg/ha) — base: {cfg['base_requerimiento'].lower()}")
        df_req = pd.DataFrame({"Nutriente": [ETIQUETA.get(n, n) for n in REQ_NUT],
                               "kg/ha-ciclo": [req[n] for n in REQ_NUT],
                               "kg en el lote": [req[n] * d["area_ha"] for n in REQ_NUT],
                               "g por planta-ciclo": [req[n] * d["area_ha"] * 1000 / d["plantas"] for n in REQ_NUT]})
        st.dataframe(df_req.style.format({"kg/ha-ciclo": co(3), "kg en el lote": co(3), "g por planta-ciclo": co(3)}),
                     hide_index=True, width="stretch")
    with sub_etp:
        st.header("Distribución del requerimiento por etapa fenológica")
        st.write("✏️ Edita el % de cada nutriente por etapa, las semanas y las fertilizaciones por semana. Cada columna debería sumar 100%.")
        filas = []
        for e in ETAPAS:
            fila = {"Etapa": e, "Semanas": cfg["etapas"][e]["semanas"], "Ferti/semana": cfg["etapas"][e]["ferti_semana"]}
            fila.update({ETIQUETA.get(n, n): cfg["etapas"][e]["pct"][n] for n in REQ_NUT})
            filas.append(fila)
        df_pct = pd.DataFrame(filas)
        df_pct_ed = st.data_editor(df_pct, hide_index=True, width="stretch", disabled=["Etapa"], key="ed_pct")

        sumas = {ETIQUETA.get(n, n): df_pct_ed[ETIQUETA.get(n, n)].sum() for n in REQ_NUT}
        malas = {k: v for k, v in sumas.items() if abs(v - 100) > 0.01}
        if malas:
            st.warning("⚠️ Estos nutrientes no suman 100% entre las 3 etapas: " +
                       ", ".join(f"{k} = {v:g}%" for k, v in malas.items()))
        if st.button("💾 Guardar distribución por etapas"):
            for _, r in df_pct_ed.iterrows():
                e = r["Etapa"]
                cfg["etapas"][e]["semanas"] = int(r["Semanas"])
                cfg["etapas"][e]["ferti_semana"] = int(r["Ferti/semana"])
                cfg["etapas"][e]["pct"] = {n: float(r[ETIQUETA.get(n, n)]) for n in REQ_NUT}
            guardar_config(cfg)
            for k in [k for k in st.session_state if k.startswith("fxs_")]:
                del st.session_state[k]
            st.success("✅ Distribución guardada")
            st.rerun()

        total_sem = sum(cfg["etapas"][e]["semanas"] for e in ETAPAS)
        st.caption(f"Duración total de las etapas: {total_sem} semanas ({total_sem * 7} días)")

        st.subheader(f"Requerimiento por etapa (kg para {d['plantas']:,} plantas)")
        filas = []
        for e in ETAPAS:
            r = requerimiento_etapa(cfg, req, e)
            a = d["area_ha"]
            fila = {"Etapa": e, "N Total": (r["N_NO3"] + r["N_NH4"]) * a}
            fila.update({ETIQUETA.get(n, n): r[n] * a for n in NUTRIENTES})
            filas.append(fila)
        df_req_et = pd.DataFrame(filas)
        st.dataframe(df_req_et.style.format({c: co(3) for c in df_req_et.columns if c != "Etapa"}),
                     hide_index=True, width="stretch")
        df_plot = df_req_et.melt(id_vars="Etapa", value_vars=["N Total", "P2O5", "K2O", "CaO", "MgO", "S Total"],
                                 var_name="Nutriente", value_name="kg lote")
        st.plotly_chart(px.bar(df_plot, x="Nutriente", y="kg lote", color="Etapa", barmode="group"),
                        width="stretch")
    with sub_cat:
        st.header("Catálogo de fertilizantes")
        st.write("✏️ Composición en % (N y formas como N; P como P2O5; K como K2O; Ca como CaO; Mg como MgO; "
                 "S y menores como elemento). Para líquidos, el % ya está convertido a kg por litro aplicado.")
        filtro = st.text_input("🔎 Buscar producto")
        vista = catalogo[catalogo["Producto"].str.contains(filtro, case=False, na=False)] if filtro else catalogo
        cat_ed = st.data_editor(vista, num_rows="dynamic", width="stretch", hide_index=True, key="ed_cat")
        if st.button("💾 Guardar catálogo"):
            resto = catalogo[~catalogo.index.isin(vista.index)]
            nuevo = pd.concat([resto, cat_ed], ignore_index=True).dropna(subset=["Producto"])
            nuevo = nuevo.drop_duplicates(subset="Producto", keep="last").sort_values("Producto")
            nuevo.to_csv(CATALOGO_FILE, index=False)
            st.success("✅ Catálogo actualizado")
            st.rerun()
