import streamlit as st
import pandas as pd
import numpy as np
import folium
import io
import zipfile
import html
import re
import time
import gc
import os
import requests
import math
import hashlib
import base64
import json
import csv
from urllib.parse import urlencode
from folium.plugins import MarkerCluster
from streamlit_folium import st_folium
from datetime import datetime




# Adaptacao exclusiva da leitura da planilha. O motor e os exportadores abaixo
# sao os mesmos do modulo original Lista Continua.
import unicodedata
from sklearn.cluster import DBSCAN
from openpyxl.styles import PatternFill, Font, Alignment

# Ordem solicitada para os detalhes das obras nos cards do KML.
# Campos solicitados para os cartoes KML e a tabela de obras (15 campos).
# A ordem corresponde a BASE_LISTA_CONTINUA_LEVANTAMENTO(6).xlsx,
# independentemente da posicao fisica das colunas na planilha.
CAMPOS_KML_SOLICITADOS = [
    'TIPO NOTA', 'PROTOCOLO', 'CONTA CONTRATO', 'INSTALAÇÃO', 'NOME',
    'REGIONAL', 'MUNICIPIO', 'ENDEREÇO', 'LOCALIDADE', 'LATITUDE',
    'LONGITUDE', 'INFORMAÇÕES', 'CONTATO', 'PRIORIDADE', 'FASE'
]

# Apenas os campos escolhidos pelo usuario podem aparecer nas exportacoes de obras.
# INFORMAÇÕES EXTRAS nao faz parte do seletor e nao e incorporada a INFORMACOES.
CAMPOS_VISIVEIS_NIP = CAMPOS_KML_SOLICITADOS.copy()

# O icone fornecido pelo usuario fica incorporado ao .py.
# Os mapas exportados incluem a imagem e nao dependem de arquivo externo.
ICONE_CASA_ARQUIVO = 'CASINHA_ORIGEM.png'
# Casinha publica do catalogo oficial do Google Earth. Nos KMLs avulsos,
# o PNG embutido no ZIP original NAO acompanha o arquivo quando importado
# isoladamente (especialmente no Google Earth Web). Usar o simbolo publico
# evita o marcador invisivel e nao exige manter outro arquivo na pasta.
ICONE_CASA_PUBLICO_URL = 'https://maps.google.com/mapfiles/kml/shapes/homegardenbusiness.png'
ICONE_CASA_BASE64 = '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'


def imagem_casa_bytes():
    return base64.b64decode(ICONE_CASA_BASE64)


def gerar_kmz_lista(texto_kml):
    """Empacota KMZ com casinha incorporada, propria para Google Earth Pro.

    O KML avulso aponta para o icone publico (Google Earth Web / Pro com rede).
    Apenas a copia INTERNA do KMZ troca o URL publico pelo arquivo incorporado.
    Isto preserva a portabilidade de ambos os formatos sem depender do PNG
    como arquivo avulso ao lado do KML.
    """
    marcador_remoto = f'<href>{ICONE_CASA_PUBLICO_URL}</href>'
    marcador_local = f'<href>{ICONE_CASA_ARQUIVO}</href>'
    if marcador_remoto not in texto_kml:
        raise ValueError('O KML nao possui o icone de origem esperado.')
    texto_kml_interno = texto_kml.replace(marcador_remoto, marcador_local)
    buffer_kmz = io.BytesIO()
    with zipfile.ZipFile(buffer_kmz, 'w', zipfile.ZIP_DEFLATED) as kmz:
        kmz.writestr('doc.kml', texto_kml_interno.encode('utf-8'))
        kmz.writestr(ICONE_CASA_ARQUIVO, imagem_casa_bytes())
    return buffer_kmz.getvalue()

# Google Maps: links universais oficiais (sem chave de API), CSV para My Maps e
# painel HTML local para reorganizar visitas sem alterar a rota central da NIP.
# Para garantir compatibilidade com navegadores de celular, cada link tem no
# maximo 4 obras (destino + ate 3 waypoints). O restante vai em outras etapas.
GOOGLE_MAPS_MAX_OBRAS_ETAPA = 4


def texto_seguro_maps(valor):
    """Texto legivel para etiquetas, sem NaN nem '123.0' para identificadores."""
    try:
        if pd.isna(valor):
            return ''
    except (ValueError, TypeError):
        pass
    if isinstance(valor, float) and math.isfinite(valor) and valor.is_integer():
        return str(int(valor))
    resultado = str(valor).strip()
