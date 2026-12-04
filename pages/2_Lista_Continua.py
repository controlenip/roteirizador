                        nr['SUPER_PONTO'] = sp_text
                        linhas_gerais.append(nr)
                else:
                    rn = r.copy()
                    rn['DIA_SEMANA'] = dia_semana_str
                    rn['DIA_MES'] = dia_mes_str
                    rn['SUPER_PONTO'] = sp_text
                    linhas_gerais.append(rn)
            
            df_excel_full = pd.DataFrame(linhas_gerais)
            
            for c in df_excel_full.columns:
                if 'POSTE' in c.upper():
                    df_excel_full[c] = pd.to_numeric(df_excel_full[c], errors='coerce').apply(lambda x: str(int(x)) if pd.notna(x) else '')

            # A mesma selecao col_exibir, definida antes do empacotamento,
            # e reutilizada em todas as exportacoes de obras.

            dfg_total = limpar_colunas_lista(df_excel_full.drop(columns=['MUN_LIMPO', 'COR_ICONE', 'COORD_KEY', 'ALERTA_TOPOLOGIA', 'ROTA_GEOMETRIA', 'PERIODO', '_HORA_INICIO_DT', '_HORA_FIM_DT', 'HORA_INICIO', 'HORA_FIM', 'TEMPO_VIAGEM_MINUTOS', '_ORIGINAL_ROWS'], errors='ignore'), col_exibir)
            dfg_total = dfg_total.loc[:, ~dfg_total.columns.duplicated()].copy()
            for cc in dfg_total.columns:
                if str(dfg_total[cc].dtype) == 'object': dfg_total[cc] = dfg_total[cc].astype(str).replace('nan', '')
            partes_xlsx_total = escrever_excel_em_partes(
                zx, f"Demanda_ListaContinua_Total - {d_fmt}.xlsx", df_excel_full,
                lambda fatia: gerar_excel_lista(fatia, col_exibir))
            inventario_xlsx.extend(partes_xlsx_total)

            # --- TXT TOTAL: nao separar uma obra no meio, salvo bloco individual gigante ---
            partes_txt_total = escrever_txt_em_partes(
                zt, f"Demanda_ListaContinua_Total - {d_fmt}.txt", df_excel_full)
            inventario_txt.extend(partes_txt_total)
            st.session_state.partes_excel_txt_lista = {
                'EXCEL TOTAL': partes_xlsx_total, 'TXT TOTAL': partes_txt_total,
            }
            
            dfk_total = df_routed[~df_routed['PROTOCOLO'].isin(['RETORNO_BASE', 'PAUSA_ALMOCO'])].copy()
            if not dfk_total.empty:
                dfk_total['DIA_SEMANA'] = dia_semana_str
                dfk_total['DIA_MES'] = dia_mes_str
                dfk_total['SUPER_PONTO'] = dfk_total.apply(lambda row_k: f"SIM ({len(row_k['_ORIGINAL_ROWS'])} Obras)" if isinstance(row_k.get('_ORIGINAL_ROWS'), list) and len(row_k['_ORIGINAL_ROWS'])>1 else "NÃO", axis=1)
                
                ks_tot = gerar_kml_lista(dfk_total, "ROTA TOTAL", col_exibir, df_routed['BASE_ATRIBUIDA'].unique().tolist(), formatar_valor_coluna)
                # Exportacao unica: KML/KMZ da rota completa, com divisao automatica.
                partes_total = criar_mapas_kml_kmz_em_partes(
                    ks_tot, f'ROTA_TOTAL_{d_fmt}', kmz_com_casinha=True)
                st.session_state.partes_exportacao_lista = {'TOTAL': partes_total}
                for parte in partes_total:
                    zk.writestr(parte['kml_nome'], parte['kml'])
                    zk.writestr(parte['kmz_nome'], parte['kmz'])
            else:
                st.session_state.partes_exportacao_lista = {'TOTAL': []}

            coletores_equipes = {}
            for base in df_routed['BASE_ATRIBUIDA'].unique():
                b_safe = re.sub(r'[^A-Za-z0-9_ -]', '', str(base)).strip()
                # Coletor isolado: nenhum XLSX, TXT ou mapa individual vai para
                # um ZIP geral ou para o pacote de outro levantador.
                coletor_equipe = ColetorArquivosEquipe()
                dados_pacote_equipe = {
                    'coletor': coletor_equipe, 'excel': [], 'txt': [], 'gpx': [], 'registros': 0,
                }
                coletores_equipes[str(base)] = dados_pacote_equipe
                
                df_base_excel = df_excel_full[df_excel_full['BASE_ATRIBUIDA'] == base]
                if not df_base_excel.empty:
                    dfg = limpar_colunas_lista(df_base_excel.drop(columns=['MUN_LIMPO', 'COR_ICONE', 'COORD_KEY', 'ALERTA_TOPOLOGIA', 'ROTA_GEOMETRIA', 'PERIODO', '_HORA_INICIO_DT', '_HORA_FIM_DT', 'HORA_INICIO', 'HORA_FIM', 'TEMPO_VIAGEM_MINUTOS', '_ORIGINAL_ROWS'], errors='ignore'), col_exibir)
                    dfg = dfg.loc[:, ~dfg.columns.duplicated()].copy()
                    for cc in dfg.columns:
                        if str(dfg[cc].dtype) == 'object': dfg[cc] = dfg[cc].astype(str).replace('nan', '')
                    # Sempre um pacote por equipe; dentro dele a divisao por
                    # tamanho gera PARTE_001, PARTE_002 etc. se necessaria.
                    dados_pacote_equipe['excel'] = escrever_excel_em_partes(
                        coletor_equipe, f"Excel/Rota_{b_safe}.xlsx", df_base_excel,
                        lambda fatia: gerar_excel_lista(fatia, col_exibir))
                    dados_pacote_equipe['txt'] = escrever_txt_em_partes(
                        coletor_equipe, f"TXT/Relatorio_{b_safe}.txt", df_base_excel)
                    dados_pacote_equipe['registros'] = len(df_base_excel)
                    
                dfk_base = df_routed[(df_routed['BASE_ATRIBUIDA'] == base) & (~df_routed['PROTOCOLO'].isin(['RETORNO_BASE', 'PAUSA_ALMOCO']))].copy()
                if not dfk_base.empty:
                    dfk_base['DIA_SEMANA'] = dia_semana_str
                    dfk_base['DIA_MES'] = dia_mes_str
                    dfk_base['SUPER_PONTO'] = dfk_base.apply(lambda row_k: f"SIM ({len(row_k['_ORIGINAL_ROWS'])} Obras)" if isinstance(row_k.get('_ORIGINAL_ROWS'), list) and len(row_k['_ORIGINAL_ROWS'])>1 else "NÃO", axis=1)
                    
                    ks = gerar_kml_lista(dfk_base, f"Rota {b_safe}", col_exibir, [base], formatar_valor_coluna)
                    partes_individuais = criar_mapas_kml_kmz_em_partes(
                        ks, f'Rota_{b_safe}', kmz_com_casinha=True)
                    for parte in partes_individuais:
                        coletor_equipe.writestr(f"Mapas/{parte['kml_nome']}", parte['kml'])
                        coletor_equipe.writestr(f"Mapas/{parte['kmz_nome']}", parte['kmz'])

                    # GPX individual: origem + pontos ordenados (sem geometria viaria ficticia).
                    # Nao reativa os pacotes Google Maps, GPS ou HTML offline.
                    from xml.etree import ElementTree as ET
                    gpx_equipe = gerar_gpx_offline_paradas(dfk_base, str(base)).encode('utf-8')
                    xml_gpx = ET.fromstring(gpx_equipe)
                    ns_gpx = {'g': 'http://www.topografix.com/GPX/1/1'}
                    if len(xml_gpx.findall('g:rte/g:rtept', ns_gpx)) != len(dfk_base) + 1:
                        raise ValueError(f'GPX da equipe {base} com numero incorreto de paradas.')
                    nome_gpx = f'GPX/Pontos_Offline_{b_safe}.gpx'
                    coletor_equipe.writestr(nome_gpx, gpx_equipe)
                    dados_pacote_equipe['gpx'] = [{'nome': nome_gpx, 'conteudo': gpx_equipe}]

            # Cada equipe vai em um ZIP separado; a colecao geral fica limpa.
            pacotes_equipes_prontos, zip_mestre_equipes = montar_pacotes_individuais(
                coletores_equipes, d_fmt)
            st.session_state.pacotes_equipes_lista = pacotes_equipes_prontos
            st.session_state.bytes_zip_equipes_lista = zip_mestre_equipes

            zx.writestr('LEIA_ME_DIVISAO_EXCEL.txt',
                manifesto_divisao_documentos('EXCEL', inventario_xlsx, LIMITE_EXCEL_PARTE_BYTES))
            zt.writestr('LEIA_ME_DIVISAO_TXT.txt',
                manifesto_divisao_documentos('TXT', inventario_txt, LIMITE_TXT_PARTE_BYTES))

        st.session_state.bytes_zip_xl_lista = bu_xl.getvalue()
        st.session_state.bytes_zip_kml_lista = bu_kml.getvalue()
        st.session_state.bytes_zip_txt_lista = bu_txt.getvalue()
        st.session_state.roteamento_concluido_lista = True; st.session_state.vrp_status_lista = "IDLE"; tentar_rerun()
    except Exception as e: st.error(f"🚨 ERRO: {e}"); st.session_state.vrp_status_lista = "IDLE"
