import os
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
import tkinter as tk

from excel_engine import MiniXLSX, SpreadsheetIO
from comparator import (
    ORIGIN_1,
    ORIGIN_2,
    ORIGIN_BOTH,
    TABLE2_PATTERN_1,
    TABLE2_PATTERN_2,
    build_single_workbook_specs,
    compare_tables,
    count_filtered_rows,
    detect_best_column,
    detect_table2_pattern,
    find_column_ci,
    get_unique_column_values,
    normalize_plaqueta,
    validate_table2_pattern,
)
from main import PlanilhasBotApp, build_base_filename


class TestPlanilhasBot(unittest.TestCase):
    def test_normalize_plaqueta(self):
        self.assertEqual(normalize_plaqueta(" 1063511.0 "), "1063511")
        self.assertEqual(normalize_plaqueta("00128012", strip_leading_zeros=True), "128012")
        self.assertEqual(normalize_plaqueta("00128012", strip_leading_zeros=False), "00128012")
        self.assertEqual(normalize_plaqueta("1.063.511", ignore_punctuation_spaces=True), "1063511")
        self.assertEqual(normalize_plaqueta("  "), "")
        self.assertEqual(normalize_plaqueta(None), "")

    def test_xlsx_roundtrip_and_special_chars(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "special.xlsx")
            rows = [
                ["Col A", "Col B & C", "Num"],
                ["Texto <especial> & \"aspas\"", "Linha 1\nLinha 2", 1063511],
                ["", "Valor B", "47.887"],
            ]
            MiniXLSX.write_workbook(path, [{"name": "Aba:1/Teste", "rows": rows}])
            sheets = MiniXLSX.list_sheets(path)
            self.assertEqual(len(sheets), 1)
            _, read_rows = MiniXLSX.read_sheet(path, sheets[0])
            self.assertEqual(len(read_rows), 3)
            self.assertEqual(read_rows[1][0], 'Texto <especial> & "aspas"')
            self.assertEqual(read_rows[1][2], "1063511")
            self.assertEqual(read_rows[2][0], "")
            self.assertEqual(read_rows[2][2], "47.887")

    def test_csv_roundtrip_ptbr(self):
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = os.path.join(tmp, "dados.csv")
            rows = [
                ["TIPO", "PLAQUETA", "obsapp"],
                ["MOVEL", "128012", "Ventilador de teto — sala 1"],
                ["MOVEL", "999111", "Armário de aço 2 portas"],
            ]
            SpreadsheetIO.write_csv(csv_path, rows)
            headers, data_rows, active = SpreadsheetIO.read_table(csv_path)
            self.assertEqual(active, "CSV")
            self.assertEqual(headers, ["TIPO", "PLAQUETA", "obsapp"])
            self.assertEqual(len(data_rows), 2)
            self.assertEqual(data_rows[0][2], "Ventilador de teto — sala 1")

    def test_full_comparison_workflow(self):
        h1 = [
            "idinv", "invunidade", "dsestadoconservacao", "idapp", "dtlancamento",
            "marca", "idbem", "plaqueta", "obsapp", "invdescricao",
            "descricaochecada", "qtd", "colaborador", "isbemterceiro",
            "matchPercentage", "matchedBy", "origem", "Fase", "plaquetasgiig",
        ]
        r1 = [
            ["47.887", "EM Vila Shalon", "Regular", "23.948", "45.924", "", "420157", "1063511",
             "Etiqueta 1063511, armário de aço 2 portas - secretaria.", "armario em aco com 02 portas",
             "", "1", "plaquetas", "0", "", "", "m", "Fase 1", "1063511"],
            ["47.888", "EM Vila Shalon", "Bom", "23.949", "45.924", "", "420158", "128012",
             "Ventilador sala 1", "Ventilador de teto",
             "", "1", "plaquetas", "0", "", "", "m", "Fase 1", "128012"],
            ["47.889", "EM Vila Shalon", "Bom", "23.950", "45.924", "", "420159", "55555",
             "Mesa fallback", "Mesa escolar",
             "", "1", "plaquetas", "0", "", "", "m", "Fase 1", ""],
        ]

        h2 = ["TIPO", "PLAQUETA", "obsapp"]
        r2 = [
            ["MOVEL", "128012", "Ventilador de teto"],
            ["MOVEL", "55555", "Mesa escolar"],
            ["INFORMATICA", "777888", "Impressora HP"],
        ]

        # 1. Sem fallback e com colunas padrão enxutas (7 colunas incluindo dsestadoconservacao)
        res_strict = compare_tables(h1, r1, "plaquetasgiig", h2, r2, "PLAQUETA")
        expected_headers = [
            "Tabela de Origem",
            "Situação",
            "Número da Plaqueta",
            "Plaqueta P1 (plaquetasgiig)",
            "Plaqueta P2 (PLAQUETA)",
            "Resumo Planilha 1",
            "dsestadoconservacao",
        ]
        self.assertEqual(res_strict.consolidated_rows[0], expected_headers)
        self.assertEqual(res_strict.duplicates_rows[0], expected_headers)
        self.assertEqual(res_strict.only_1_rows[0], expected_headers)
        self.assertEqual(res_strict.only_2_rows[0], expected_headers)
        self.assertEqual(res_strict.empty_rows[0], expected_headers)
        for row in res_strict.consolidated_rows[1:]:
            self.assertEqual(len(row), 7)
        estado_by_plaq = {row[2]: row[6] for row in res_strict.consolidated_rows[1:]}
        self.assertEqual(estado_by_plaq["128012"], "Bom")
        self.assertEqual(estado_by_plaq["1063511"], "Regular")
        self.assertEqual(estado_by_plaq["777888"], "")

        self.assertEqual(res_strict.unique_matched, 1)  # 128012
        self.assertEqual(res_strict.unique_only_1, 1)   # 1063511
        self.assertEqual(res_strict.unique_only_2, 2)   # 55555, 777888
        self.assertEqual(res_strict.empty_plaqueta_1, 1)

        # Verifica modo com colunas extras originais habilitadas
        res_extra = compare_tables(
            h1, r1, "plaquetasgiig", h2, r2, "PLAQUETA", include_extra_columns=True
        )
        self.assertGreater(len(res_extra.consolidated_rows[0]), 7)

        # Verifica identificação de origem na Terceira Tabela
        origins = [row[0] for row in res_strict.consolidated_rows[1:]]
        self.assertIn(ORIGIN_BOTH, origins)
        self.assertIn(ORIGIN_1, origins)
        self.assertIn(ORIGIN_2, origins)

        # 2. Com fallback para 'plaqueta': 55555 agora dá match
        res_fb = compare_tables(
            h1, r1, "plaquetasgiig", h2, r2, "PLAQUETA", fallback_col1_name="plaqueta"
        )
        self.assertEqual(res_fb.unique_matched, 2)  # 128012 e 55555
        self.assertEqual(res_fb.unique_only_1, 1)   # 1063511
        self.assertEqual(res_fb.unique_only_2, 1)   # 777888
        self.assertEqual(res_fb.empty_plaqueta_1, 0)

        # 3. Gera Excel consolidado e lê de volta
        with tempfile.TemporaryDirectory() as tmp:
            out_xlsx = os.path.join(tmp, "saida.xlsx")
            SpreadsheetIO.write_xlsx(out_xlsx, build_single_workbook_specs(res_strict))
            sheets = MiniXLSX.list_sheets(out_xlsx)
            self.assertEqual(
                sheets,
                [
                    "Terceira Tabela (Geral)",
                    "Duplicados (Em Ambas)",
                    "Apenas Planilha 1",
                    "Apenas Planilha 2",
                    "Resumo",
                    "Sem Plaqueta",
                ],
            )

    def test_invunidade_helpers(self):
        headers = ["idinv", "InvUnidade", "plaquetasgiig"]
        rows = [
            ["1", "EM Vila Shalon", "100"],
            ["2", "CMEI Flor", "200"],
            ["3", "EM Vila Shalon", "300"],
            ["4", "", "400"],
        ]
        col = find_column_ci(headers, "invunidade")
        self.assertEqual(col, "InvUnidade")
        vals = get_unique_column_values(headers, rows, col)
        self.assertEqual(vals, [("CMEI Flor", 1), ("EM Vila Shalon", 2), ("(Vazio)", 1)])
        self.assertEqual(count_filtered_rows(headers, rows, col, {"EM Vila Shalon"}), 2)
        self.assertEqual(count_filtered_rows(headers, rows, col, None), 4)

    def test_gui_smoke_and_save(self):
        root = tk.Tk()
        root.withdraw()
        try:
            app = PlanilhasBotApp(root)
            with tempfile.TemporaryDirectory() as tmp:
                p1 = os.path.join(tmp, "t1.xlsx")
                p2 = os.path.join(tmp, "t2.xlsx")
                MiniXLSX.write_workbook(
                    p1,
                    [{"name": "Dados", "rows": [["invunidade", "plaquetasgiig", "obsapp"], ["EM Vila Shalon", "1063511", "Armário"], ["EM Teste", "128012", "Ventilador"]]}],
                )
                MiniXLSX.write_workbook(
                    p2,
                    [{"name": "Dados2", "rows": [["TIPO", "PLAQUETA", "obsapp"], ["MOVEL", "128012", "Ventilador de teto"], ["MOVEL", "999000", "Cadeira"]]}],
                )

                h1, r1, s1 = SpreadsheetIO.read_table(p1)
                h2, r2, s2 = SpreadsheetIO.read_table(p2)
                app.file1_path.set(p1)
                app.file2_path.set(p2)
                app._on_loaded(1, [s1], s1, h1, r1)
                app._on_loaded(2, [s2], s2, h2, r2)

                self.assertEqual(app.col1_var.get(), "plaquetasgiig")
                self.assertEqual(app.col2_var.get(), "PLAQUETA")
                self.assertEqual(app.invunidade_col_name, "invunidade")
                self.assertEqual(app.invunidade_filter_var.get(), "(Todas as unidades)")

                # Testa dropdown pesquisável (busca sem acento, popup, navegação e seleção por Enter)
                app.combo_invunidade.set_values(["(Todas as unidades)", "EM São José", "EM Vila Shalon", "CMEI Flor"])
                self.assertEqual(app.combo_invunidade.filter_options("sao jose"), ["EM São José"])
                self.assertEqual(app.combo_invunidade.filter_options("shalon"), ["EM Vila Shalon"])
                app.invunidade_filter_var.set("em ")
                app.combo_invunidade._show_popup(app.combo_invunidade.filter_options("em "), highlight_first=True)
                self.assertIsNotNone(app.combo_invunidade._popup)
                self.assertEqual(app.combo_invunidade._listbox.size(), 2)
                app.combo_invunidade._on_key_down(None)
                app.combo_invunidade._on_return(None)
                self.assertEqual(app.invunidade_filter_var.get(), "EM Vila Shalon")
                self.assertEqual(app.selected_invunidades, {"EM Vila Shalon"})
                self.assertIsNone(app.combo_invunidade._popup)

                # Testa commit_pending com texto vazio -> volta para Todas as unidades
                app.invunidade_filter_var.set("")
                app.combo_invunidade.commit_pending()
                self.assertEqual(app.invunidade_filter_var.get(), "(Todas as unidades)")
                self.assertIsNone(app.selected_invunidades)

                # Restaura lista real da planilha carregada para os testes seguintes
                app._on_loaded(1, [s1], s1, h1, r1)

                # Testa seleção de filtro invunidade na GUI
                app.combo_invunidade.set_display_text("EM Vila Shalon")
                app._on_invunidade_combo_selected()
                self.assertEqual(app.selected_invunidades, {"EM Vila Shalon"})
                self.assertIn("Filtrado (invunidade): 1 linhas", app.info1_var.get())

                res_filtered = compare_tables(
                    h1, r1, "plaquetasgiig", h2, r2, "PLAQUETA",
                    filter1_col=app.invunidade_col_name,
                    filter1_values=app.selected_invunidades,
                )
                # Com filtro em EM Vila Shalon: 1063511 é exclusivo P1; 128012 (que era da EM Teste) não entra da P1 e aparece como exclusivo P2
                self.assertEqual(res_filtered.total_rows_1, 1)
                self.assertEqual(res_filtered.unique_only_1, 1)
                self.assertEqual(res_filtered.unique_only_2, 2)

                # Volta para Todas as unidades
                app.invunidade_filter_var.set("(Todas as unidades)")
                app._on_invunidade_combo_selected()
                self.assertIsNone(app.selected_invunidades)

                res = compare_tables(h1, r1, "plaquetasgiig", h2, r2, "PLAQUETA")
                opts = {
                    "fmt": "Ambos (.xlsx e .csv)",
                    "gen_single": True,
                    "gen_sep": True,
                    "single_name": "MeuRelatorio",
                    "sep_cons": "MinhaTerceiraTabela",
                    "sep_dups": "MeusDuplicados",
                    "sep_o1": "SoPlanilha1",
                    "sep_o2": "SoPlanilha2",
                    "out_dir": tmp,
                }
                saved = app._save_outputs(res, opts)
                self.assertTrue(any(p.endswith("MeuRelatorio.xlsx") for p in saved))
                self.assertTrue(any(p.endswith("MinhaTerceiraTabela.xlsx") for p in saved))
                self.assertTrue(any(p.endswith("MinhaTerceiraTabela.csv") for p in saved))
                for p in saved:
                    self.assertTrue(os.path.exists(p), f"Arquivo não criado: {p}")

                app.last_result = res
                app._refresh_preview_table()
                self.assertEqual(len(app.tree.get_children()), 3)
        finally:
            root.destroy()

    def test_local_filter_default_sheet_and_filename(self):
        # 1. Testa padrão de nome de arquivo {código} - {invunidade}
        self.assertEqual(build_base_filename("105", {"EM Vila Shalon"}), "105 - EM Vila Shalon")
        self.assertEqual(build_base_filename("007", None), "007 - Todas as unidades")
        self.assertEqual(build_base_filename("", {"EM Vila Shalon"}), "EM Vila Shalon")
        self.assertEqual(build_base_filename("42", {"EM A / Anexo"}), "42 - EM A - Anexo")

        # 2. Testa seleção padrão da aba 'planilha_comparação_oxy' na Planilha 2
        self.assertEqual(
            PlanilhasBotApp.choose_default_sheet(2, ["Resumo", "planilha_comparação_oxy", "Dados"], None),
            "planilha_comparação_oxy",
        )
        self.assertEqual(
            PlanilhasBotApp.choose_default_sheet(2, ["Resumo", "Planilha_Comparacao_Oxy"], None),
            "Planilha_Comparacao_Oxy",
        )
        self.assertEqual(
            PlanilhasBotApp.choose_default_sheet(1, ["Resumo", "planilha_comparação_oxy"], None),
            "Resumo",
        )

        # 3. Testa filtro simultâneo invunidade (P1) + Local (P2) e sincronização do nome de arquivo na GUI
        root = tk.Tk()
        root.withdraw()
        try:
            app = PlanilhasBotApp(root)
            with tempfile.TemporaryDirectory() as tmp:
                p1 = os.path.join(tmp, "p1.xlsx")
                p2 = os.path.join(tmp, "p2.xlsx")
                MiniXLSX.write_workbook(
                    p1,
                    [{
                        "name": "Patrimonios",
                        "rows": [
                            ["invunidade", "plaquetasgiig", "obsapp"],
                            ["EM Vila Shalon", "1063511", "Armário"],
                            ["EM Vila Shalon", "128012", "Ventilador"],
                            ["CMEI Flor", "888888", "Berço"],
                        ],
                    }],
                )
                MiniXLSX.write_workbook(
                    p2,
                    [
                        {"name": "OutraAba", "rows": [["TIPO", "PLAQUETA", "Local"], ["X", "1", "Outra"]]},
                        {
                            "name": "planilha_comparação_oxy",
                            "rows": [
                                ["TIPO", "PLAQUETA", "obsapp", "Local"],
                                ["MOVEL", "128012", "Ventilador de teto", "EM VILA SHALON"],
                                ["MOVEL", "999000", "Cadeira", "EM Vila Shalon"],
                                ["MOVEL", "888888", "Berço", "CMEI Flor"],
                            ],
                        },
                    ],
                )

                sheets2 = MiniXLSX.list_sheets(p2)
                chosen2 = app.choose_default_sheet(2, sheets2, None)
                self.assertEqual(chosen2, "planilha_comparação_oxy")

                h1, r1, s1 = SpreadsheetIO.read_table(p1)
                h2, r2, s2 = SpreadsheetIO.read_table(p2, chosen2)

                app.file1_path.set(p1)
                app.file2_path.set(p2)
                app._on_loaded(1, ["Patrimonios"], s1, h1, r1)
                app._on_loaded(2, sheets2, s2, h2, r2)

                self.assertEqual(app.sheet2_var.get(), "planilha_comparação_oxy")
                self.assertEqual(app.local2_col_name, "Local")

                # Define código e seleciona invunidade
                app.file_code_var.set("321")
                app.combo_invunidade.set_display_text("EM Vila Shalon")
                app._on_invunidade_combo_selected()

                self.assertEqual(app.generated_name_preview_var.get(), "321 - EM Vila Shalon.xlsx")
                self.assertEqual(app.single_filename_var.get(), "321 - EM Vila Shalon")
                self.assertIn("Filtrado (invunidade): 2 linhas", app.info1_var.get())
                self.assertIn("Itens com match (Local): 2 linhas", app.info2_var.get())
                self.assertNotIn("Carregado:", app.info2_var.get())

                res = compare_tables(
                    h1, r1, "plaquetasgiig", h2, r2, "PLAQUETA",
                    filter1_col=app.invunidade_col_name,
                    filter1_values=app.selected_invunidades,
                    filter2_col=app.local2_col_name,
                    filter2_values=app.selected_invunidades,
                )
                # Somente EM Vila Shalon em ambas: 128012 duplicado, 1063511 apenas P1, 999000 apenas P2 (888888 do CMEI Flor fica fora de ambas!)
                self.assertEqual(res.total_rows_1, 2)
                self.assertEqual(res.total_rows_2, 2)
                self.assertEqual(res.unique_matched, 1)
                self.assertEqual(res.unique_only_1, 1)
                self.assertEqual(res.unique_only_2, 1)
        finally:
            root.destroy()

    def test_table2_patterns(self):
        h_p1 = ["Local", "TIPO", "PLAQUETA"]
        h_p2 = ["Local", "Transferência", "Plaqueta", "Ano Bem", "Bem", "Estado de Conservação"]

        self.assertEqual(detect_table2_pattern(h_p1), TABLE2_PATTERN_1)
        self.assertEqual(detect_table2_pattern(h_p2), TABLE2_PATTERN_2)
        self.assertEqual(validate_table2_pattern(h_p1, TABLE2_PATTERN_1), (True, []))
        self.assertEqual(validate_table2_pattern(h_p2, TABLE2_PATTERN_2), (True, []))
        ok_mismatch, missing = validate_table2_pattern(h_p1, TABLE2_PATTERN_2)
        self.assertFalse(ok_mismatch)
        self.assertIn("Transferência", missing)

        root = tk.Tk()
        root.withdraw()
        try:
            app = PlanilhasBotApp(root)
            h1 = ["invunidade", "plaquetasgiig", "obsapp"]
            r1 = [["EM Vila Shalon", "1063511", "Armário"], ["EM Vila Shalon", "128012", "Ventilador"]]
            r2 = [
                ["EM Vila Shalon", "T-01", "128012", "2020", "Ventilador de teto", "Bom"],
                ["CMEI Flor", "T-02", "555555", "2021", "Mesa", "Regular"],
            ]

            app._on_loaded(1, ["Dados"], "Dados", h1, r1)
            app._on_loaded(2, ["planilha_comparação_oxy"], "planilha_comparação_oxy", h_p2, r2)

            self.assertEqual(app.table2_pattern_var.get(), TABLE2_PATTERN_2)
            self.assertEqual(app.col2_var.get(), "Plaqueta")
            self.assertEqual(app.local2_col_name, "Local")

            # Troca para padrão 1 manualmente deve acusar aviso de coluna TIPO ausente
            app.table2_pattern_var.set(TABLE2_PATTERN_1)
            app._on_table2_pattern_changed()
            self.assertIn("Aviso faltam: TIPO", app.info2_var.get())

            # Volta para padrão 2 e compara com filtro invunidade -> Local
            app.table2_pattern_var.set(TABLE2_PATTERN_2)
            app._on_table2_pattern_changed()
            self.assertNotIn("Aviso faltam", app.info2_var.get())

            res = compare_tables(
                h1, r1, "plaquetasgiig", h_p2, r2, "Plaqueta",
                filter1_col="invunidade", filter1_values={"EM Vila Shalon"},
                filter2_col="Local", filter2_values={"EM Vila Shalon"},
                include_extra_columns=True,
                table2_pattern=TABLE2_PATTERN_2,
            )
            self.assertEqual(res.consolidated_rows[0][:7], [
                "Tabela de Origem",
                "Situação",
                "Número da Plaqueta",
                "Plaqueta P1 (plaquetasgiig)",
                "Plaqueta P2 (Plaqueta)",
                "Resumo Planilha 1",
                "dsestadoconservacao",
            ])
            self.assertEqual(res.unique_matched, 1)
            self.assertEqual(res.unique_only_1, 1)
            self.assertEqual(res.unique_only_2, 0)
            # Resumo Planilha 2 (extra col index 7) deve usar Bem | Estado de Conservação | ...
            dup_row = res.duplicates_rows[1]
            self.assertIn("Ventilador de teto", dup_row[7])
        finally:
            root.destroy()

    def test_multi_select_dropdown_and_separate_reports_and_local_count_only(self):
        root = tk.Tk()
        root.withdraw()
        try:
            app = PlanilhasBotApp(root)
            with tempfile.TemporaryDirectory() as tmp:
                p1 = os.path.join(tmp, "p1.xlsx")
                p2 = os.path.join(tmp, "p2.xlsx")
                h1 = ["invunidade", "plaquetasgiig", "obsapp"]
                r1 = [
                    ["EM Vila Shalon", "1063511", "Armário"],
                    ["EM Vila Shalon", "128012", "Ventilador"],
                    ["CMEI Flor", "888888", "Berço"],
                    ["EM Teste", "777777", "Quadra"],
                ]
                h2 = ["Local", "TIPO", "PLAQUETA"]
                r2 = [
                    ["EM Vila Shalon", "MOVEL", "128012"],
                    ["EM VILA SHALON", "MOVEL", "999000"],
                    ["CMEI Flor", "MOVEL", "888888"],
                    ["Outro Local 1", "MOVEL", "111001"],
                    ["Outro Local 2", "MOVEL", "111002"],
                    ["Outro Local 3", "MOVEL", "111003"],
                    ["Outro Local 4", "MOVEL", "111004"],
                    ["Outro Local 5", "MOVEL", "111005"],
                ]

                MiniXLSX.write_workbook(p1, [{"name": "Patrimonios", "rows": [h1] + r1}])
                MiniXLSX.write_workbook(p2, [{"name": "planilha_comparação_oxy", "rows": [h2] + r2}])

                app.file1_path.set(p1)
                app.file2_path.set(p2)
                app._on_loaded(1, ["Patrimonios"], "Patrimonios", h1, r1)
                app._on_loaded(2, ["planilha_comparação_oxy"], "planilha_comparação_oxy", h2, r2)

                # Status bar e label da Planilha 2 NÃO exibem total bruto (8 linhas); mostram apenas match com Local (3 linhas)
                self.assertEqual(app.status_bar_var.get(), "Planilha 2 carregada com sucesso.")
                self.assertIn("Itens com match (Local): 3 linhas", app.info2_var.get())
                self.assertNotIn("8 linhas", app.info2_var.get())
                self.assertNotIn("Carregado:", app.info2_var.get())

                # Multi-seleção direta no dropdown pesquisável
                app.combo_invunidade._show_popup(app.combo_invunidade._all_values)
                app.combo_invunidade._toggle_raw_value("EM Vila Shalon")
                self.assertIsNotNone(app.combo_invunidade._popup)
                self.assertEqual(app.selected_invunidades, {"EM Vila Shalon"})
                self.assertIn("Itens com match (Local): 2 linhas", app.info2_var.get())

                app.combo_invunidade._toggle_raw_value("CMEI Flor")
                self.assertIsNotNone(app.combo_invunidade._popup)
                self.assertEqual(app.selected_invunidades, {"EM Vila Shalon", "CMEI Flor"})
                self.assertIn("Itens com match (Local): 3 linhas", app.info2_var.get())

                app.combo_invunidade._finish_multi_popup()
                self.assertIsNone(app.combo_invunidade._popup)
                self.assertEqual(app.invunidade_filter_var.get(), "(2 unidades selecionadas)")

                # Código e preview para múltiplos relatórios separados
                app.file_code_var.set("500")
                app._sync_output_filenames()
                self.assertIn("2 relatórios separados", app.generated_name_preview_var.get())
                self.assertIn("500 - CMEI Flor.xlsx", app.generated_name_preview_var.get())
                self.assertIn("500 - EM Vila Shalon.xlsx", app.generated_name_preview_var.get())

                # Gera relatórios separados via plano de execução
                opts = {
                    "col1": "plaquetasgiig",
                    "col2": "PLAQUETA",
                    "fb_col1": "",
                    "file1_name": "p1.xlsx",
                    "file2_name": "p2.xlsx",
                    "sheet1_name": "Patrimonios",
                    "sheet2_name": "planilha_comparação_oxy",
                    "file_code": "500",
                    "strip_leading_zeros": True,
                    "ignore_punctuation_spaces": True,
                    "case_insensitive": True,
                    "include_empty_in_consolidated": False,
                    "include_extra_columns": False,
                    "filter1_col": app.invunidade_col_name,
                    "filter1_values": set(app.selected_invunidades),
                    "filter2_col": app.local2_col_name,
                    "filter2_values": set(app.selected_invunidades),
                    "local2_col_name": app.local2_col_name,
                    "table2_pattern": app.table2_pattern_var.get(),
                    "fmt": "Excel (.xlsx)",
                    "gen_single": True,
                    "gen_sep": False,
                    "single_name": app.single_filename_var.get(),
                    "sep_cons": "c",
                    "sep_dups": "d",
                    "sep_o1": "o1",
                    "sep_o2": "o2",
                    "out_dir": tmp,
                }
                display_res, saved, report_count = app._execute_comparison_plan(opts, save_files=True)
                self.assertEqual(report_count, 2)
                self.assertEqual(len(saved), 2)

                path_cmei = os.path.join(tmp, "500 - CMEI Flor.xlsx")
                path_shalon = os.path.join(tmp, "500 - EM Vila Shalon.xlsx")
                self.assertTrue(os.path.exists(path_cmei))
                self.assertTrue(os.path.exists(path_shalon))

                # Confere isolamento dos dados em cada relatório separado e ausência do total bruto na aba Resumo
                _, cmei_rows = MiniXLSX.read_sheet(path_cmei, "Terceira Tabela (Geral)")
                cmei_plaq = [row[2] for row in cmei_rows[1:]]
                self.assertEqual(cmei_plaq, ["888888"])

                _, shalon_rows = MiniXLSX.read_sheet(path_shalon, "Terceira Tabela (Geral)")
                shalon_plaq = sorted(row[2] for row in shalon_rows[1:])
                self.assertEqual(shalon_plaq, ["1063511", "128012", "999000"])

                _, cmei_summary = MiniXLSX.read_sheet(path_cmei, "Resumo")
                summary_text = "\n".join(" ".join(str(c) for c in r) for r in cmei_summary)
                self.assertNotIn("de 8", summary_text)

                self.assertEqual(display_res.total_rows_1, 3)
                self.assertEqual(display_res.total_rows_2, 3)
        finally:
            root.destroy()

    def test_localizado_column_counts_and_red_highlight(self):
        h1 = ["invunidade", "plaquetasgiig", "obsapp", "dsestadoconservacao"]
        r1 = [
            ["EM Vila Shalon", "1063511", "Armário", "Regular"],
            ["EM Vila Shalon", "128012", "Ventilador", "Bom"],
            ["EM Vila Shalon", "333333", "Mesa", "Ruim"],
        ]
        # Planilha 2 com coluna Localizado (valores variados de Sim/Não, além de outro Local fora do filtro)
        h2 = ["Local", "TIPO", "PLAQUETA", "Localizado"]
        r2 = [
            ["EM Vila Shalon", "MOVEL", "128012", "Sim"],
            ["EM Vila Shalon", "MOVEL", "333333", "nao"],
            ["EM Vila Shalon", "MOVEL", "999000", "Não"],
            ["EM Vila Shalon", "MOVEL", "444444", "SIM"],
            ["Outro Local", "MOVEL", "555555", "Não"],
        ]

        res = compare_tables(
            h1, r1, "plaquetasgiig", h2, r2, "PLAQUETA",
            filter1_col="invunidade", filter1_values={"EM Vila Shalon"},
            filter2_col="Local", filter2_values={"EM Vila Shalon"},
        )
        self.assertTrue(res.has_localizado)
        self.assertEqual(res.localizado_col_name, "Localizado")
        self.assertEqual(res.localizado_sim_count, 2)
        self.assertEqual(res.localizado_nao_count, 2)

        self.assertEqual(res.consolidated_rows[0], [
            "Tabela de Origem",
            "Situação",
            "Número da Plaqueta",
            "Plaqueta P1 (plaquetasgiig)",
            "Plaqueta P2 (PLAQUETA)",
            "Resumo Planilha 1",
            "dsestadoconservacao",
            "Localizado",
            "Qtd Encontrado (Sim)",
            "Qtd Não Encontrado (Não)",
        ])

        # Verifica linhas no XML gerado e destaque vermelho (estilo 7) para Localizado = Não
        with tempfile.TemporaryDirectory() as tmp:
            out_xlsx = os.path.join(tmp, "localizado.xlsx")
            MiniXLSX.write_workbook(out_xlsx, build_single_workbook_specs(res))

            with zipfile.ZipFile(out_xlsx, "r") as zf:
                styles_xml = zf.read("xl/styles.xml").decode("utf-8")
                self.assertIn("FFFFC7CE", styles_xml)
                self.assertIn("FF9C0006", styles_xml)

                sheet1_tree = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
                rows_by_idx = {}
                for elem in sheet1_tree.iter():
                    if elem.tag.endswith("}row"):
                        r_num = int(elem.attrib["r"])
                        styles_in_row = [int(c.attrib.get("s", "0")) for c in elem]
                        rows_by_idx[r_num] = styles_in_row

                # Cabeçalho -> estilo 1
                self.assertTrue(all(s == MiniXLSX.STYLE_HEADER for s in rows_by_idx[1]))
                # Todas as linhas de dados onde Localizado == Não devem ter todas as células com STYLE_NOT_FOUND_RED (7)
                for row_offset, data_row in enumerate(res.consolidated_rows[1:], start=2):
                    loc_val = data_row[7]
                    if loc_val == "Não":
                        self.assertTrue(
                            all(s == MiniXLSX.STYLE_NOT_FOUND_RED for s in rows_by_idx[row_offset]),
                            f"Linha {row_offset} (Localizado=Não) deveria estar toda vermelha: {rows_by_idx[row_offset]}",
                        )
                    else:
                        self.assertNotIn(MiniXLSX.STYLE_NOT_FOUND_RED, rows_by_idx[row_offset])

        # Verifica tag vermelha também na pré-visualização Treeview da GUI e ausência sem coluna Localizado
        res_no_loc = compare_tables(h1, r1, "plaquetasgiig", ["Local", "TIPO", "PLAQUETA"], [r[:3] for r in r2], "PLAQUETA")
        self.assertFalse(res_no_loc.has_localizado)
        self.assertEqual(len(res_no_loc.consolidated_rows[0]), 7)

        root = tk.Tk()
        root.withdraw()
        try:
            app = PlanilhasBotApp(root)
            app._on_loaded(1, ["Dados"], "Dados", h1, r1)
            app._on_loaded(2, ["planilha_comparação_oxy"], "planilha_comparação_oxy", h2, r2)
            self.assertIn("Coluna 'Localizado' detectada", app.info2_var.get())
            app.last_result = res
            app._refresh_preview_table()
            red_items = [iid for iid in app.tree.get_children() if "not_found_red" in app.tree.item(iid, "tags")]
            self.assertEqual(len(red_items), 2)
        finally:
            root.destroy()

    def test_dataflex_origem_yellow_highlight(self):
        h1 = ["invunidade", "plaquetasgiig", "dsestadoconservacao", "origem"]
        r1 = [
            ["EM Vila Shalon", "1001", "Bom", "dataflex"],
            ["EM Vila Shalon", "1002", "Regular", "DATAFLEX"],
            ["EM Vila Shalon", "1003", "Bom", "m"],
        ]
        h2 = ["Local", "TIPO", "PLAQUETA"]
        r2 = [
            ["EM Vila Shalon", "MOVEL", "1001"],
            ["EM Vila Shalon", "MOVEL", "9999"],
        ]

        res = compare_tables(h1, r1, "plaquetasgiig", h2, r2, "PLAQUETA")
        with tempfile.TemporaryDirectory() as tmp:
            out_xlsx = os.path.join(tmp, "dataflex.xlsx")
            MiniXLSX.write_workbook(out_xlsx, build_single_workbook_specs(res))

            with zipfile.ZipFile(out_xlsx, "r") as zf:
                styles_xml = zf.read("xl/styles.xml").decode("utf-8")
                self.assertIn("FFFFEB9C", styles_xml)
                self.assertIn("FF9C6500", styles_xml)

                sheet1_tree = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
                rows_by_idx = {}
                for elem in sheet1_tree.iter():
                    if elem.tag.endswith("}row"):
                        r_num = int(elem.attrib["r"])
                        rows_by_idx[r_num] = [int(c.attrib.get("s", "0")) for c in elem]

                for row_offset, data_row in enumerate(res.consolidated_rows[1:], start=2):
                    plaq = data_row[2]
                    if plaq in ("1001", "1002"):
                        self.assertTrue(
                            all(s == MiniXLSX.STYLE_DATAFLEX_YELLOW for s in rows_by_idx[row_offset]),
                            f"Linha {row_offset} (plaqueta {plaq}, origem=dataflex) deveria estar toda amarela",
                        )
                    else:
                        self.assertNotIn(MiniXLSX.STYLE_DATAFLEX_YELLOW, rows_by_idx[row_offset])

        root = tk.Tk()
        root.withdraw()
        try:
            app = PlanilhasBotApp(root)
            app.last_result = res
            app._refresh_preview_table()
            yellow_items = [iid for iid in app.tree.get_children() if "dataflex_yellow" in app.tree.item(iid, "tags")]
            self.assertEqual(len(yellow_items), 2)
        finally:
            root.destroy()

    def test_result_viewer_page_and_io(self):
        """Testa o carregamento e renderização de arquivos de resultado na página do visualizador."""
        h1 = [
            "idinv", "invunidade", "dsestadoconservacao", "idapp", "dtlancamento",
            "marca", "idbem", "plaqueta", "obsapp", "invdescricao",
            "descricaochecada", "qtd", "colaborador", "isbemterceiro",
            "matchPercentage", "matchedBy", "origem", "Fase", "plaquetasgiig",
        ]
        r1 = [
            ["1", "Setor A", "Bom", "1", "1", "M", "101", "2001", "Item Comum", "Mesa", "", "1", "c", "0", "", "", "sistema", "F1", "2001"],
            ["2", "Setor A", "Regular", "2", "2", "M", "102", "2002", "Item Dataflex", "Cadeira", "", "1", "c", "0", "", "", "dataflex", "F1", "2002"],
            ["3", "Setor A", "Ruim", "3", "3", "M", "103", "2003", "Item So P1", "Armario", "", "1", "c", "0", "", "", "sistema", "F1", "2003"],
        ]
        h2 = ["Local", "TIPO", "PLAQUETA", "Localizado"]
        r2 = [
            ["Setor A", "MOVEL", "2001", "Sim"],
            ["Setor A", "MOVEL", "2002", "Não"],
            ["Setor A", "MOVEL", "2004", "Sim"],
        ]

        res = compare_tables(
            headers1=h1,
            rows1=r1,
            col1_name="plaquetasgiig",
            headers2=h2,
            rows2=r2,
            col2_name="PLAQUETA",
            filter1_col="invunidade",
            filter1_values={"Setor A"},
            filter2_col="Local",
            filter2_values={"Setor A"},
            table2_pattern=TABLE2_PATTERN_1,
        )

        with tempfile.TemporaryDirectory() as tmp:
            xlsx_path = os.path.join(tmp, "Resultado_Completo.xlsx")
            specs = build_single_workbook_specs(res)
            SpreadsheetIO.write_xlsx(xlsx_path, specs)

            csv_path = os.path.join(tmp, "Resultado_Terceira_Tabela.csv")
            SpreadsheetIO.write_csv(csv_path, res.consolidated_rows)

            # 1. Leitura via SpreadsheetIO.read_result_file (.xlsx)
            parsed_xlsx = SpreadsheetIO.read_result_file(xlsx_path)
            self.assertTrue(parsed_xlsx["has_resumo"])
            self.assertIn("Terceira Tabela (Geral)", parsed_xlsx["sheets"])
            self.assertIn("Resumo", parsed_xlsx["sheets"])
            self.assertEqual(parsed_xlsx["active_sheet"], "Terceira Tabela (Geral)")
            self.assertEqual(parsed_xlsx["kpis"]["both"], "2")
            self.assertEqual(parsed_xlsx["kpis"]["only1"], "1")
            self.assertEqual(parsed_xlsx["kpis"]["only2"], "1")
            self.assertEqual(parsed_xlsx["kpis"]["loc_sim"], "2")
            self.assertEqual(parsed_xlsx["kpis"]["loc_nao"], "1")

            # Verifica se linha com Localizado=Não foi marcada como vermelha
            self.assertTrue(len(parsed_xlsx["red_rows"]) >= 1)

            # 2. Leitura via SpreadsheetIO.read_result_file (.csv)
            parsed_csv = SpreadsheetIO.read_result_file(csv_path)
            self.assertFalse(parsed_csv["has_resumo"])
            self.assertEqual(parsed_csv["sheets"], ["CSV"])
            self.assertEqual(parsed_csv["kpis"]["both"], "2")
            self.assertEqual(parsed_csv["kpis"]["only1"], "1")
            self.assertEqual(parsed_csv["kpis"]["only2"], "1")
            self.assertEqual(parsed_csv["kpis"]["loc_sim"], "2")
            self.assertEqual(parsed_csv["kpis"]["loc_nao"], "1")

            # 3. Teste de UI / GUI na aba "Visualizar Resultado"
            root = tk.Tk()
            root.withdraw()
            try:
                app = PlanilhasBotApp(root)
                # Estado inicial
                self.assertEqual(app.viewer_file_path.get(), "")
                self.assertEqual(app.viewer_info_var.get(), "Nenhum arquivo de resultado carregado.")
                self.assertEqual(app.notebook.index(app.notebook.select()), 0)

                # Integração com botão "Ver Detalhes na Página de Resultado"
                app.last_generated_files = [xlsx_path]
                app._view_latest_in_tab()
                self.assertEqual(app.viewer_file_path.get(), xlsx_path)
                self.assertEqual(app.notebook.index(app.notebook.select()), 1)

                # Simula dados carregados no visualizador
                app._on_viewer_file_loaded(parsed_xlsx)

                self.assertEqual(app.viewer_sheet_var.get(), "Terceira Tabela (Geral)")
                self.assertEqual(app.viewer_kpi_both_var.get(), "2")
                self.assertEqual(app.viewer_kpi_only1_var.get(), "1")
                self.assertEqual(app.viewer_kpi_only2_var.get(), "1")
                self.assertIn("Localizado = Sim: 2", app.viewer_badges_text_var.get())
                self.assertIn("Localizado = Não: 1", app.viewer_badges_text_var.get())

                # Verifica linhas na Treeview
                tree_items = app.viewer_tree.get_children()
                self.assertEqual(len(tree_items), 4)

                # Verifica se tags de cores foram aplicadas
                red_items = [iid for iid in tree_items if "not_found_red" in app.viewer_tree.item(iid, "tags")]
                self.assertTrue(len(red_items) >= 1)

                both_items = [iid for iid in tree_items if "both" in app.viewer_tree.item(iid, "tags")]
                self.assertTrue(len(both_items) >= 1)

                # Filtro: Duplicados
                app.viewer_filter_var.set("duplicates")
                app._on_viewer_filter_change()
                self.assertEqual(len(app.viewer_tree.get_children()), 2)

                # Filtro: Apenas Planilha 1
                app.viewer_filter_var.set("only1")
                app._on_viewer_filter_change()
                self.assertEqual(len(app.viewer_tree.get_children()), 1)

                # Filtro: Apenas Planilha 2
                app.viewer_filter_var.set("only2")
                app._on_viewer_filter_change()
                self.assertEqual(len(app.viewer_tree.get_children()), 1)

                # Filtro: Não Encontrado (Vermelho)
                app.viewer_filter_var.set("red_only")
                app._on_viewer_filter_change()
                self.assertEqual(len(app.viewer_tree.get_children()), 1)

                # Restaura filtro Todos
                app.viewer_filter_var.set("all")
                app._on_viewer_filter_change()
                self.assertEqual(len(app.viewer_tree.get_children()), 4)

                # Busca textual
                app.viewer_search_var.set("2003")
                app._refresh_viewer_table()
                self.assertEqual(len(app.viewer_tree.get_children()), 1)

                app._clear_viewer_search()
                self.assertEqual(len(app.viewer_tree.get_children()), 4)

                # Ordenação de colunas
                app._sort_viewer_by_col(2)
                self.assertEqual(app.viewer_sort_col, 2)
                self.assertFalse(app.viewer_sort_reverse)
                app._sort_viewer_by_col(2)
                self.assertTrue(app.viewer_sort_reverse)
            finally:
                root.destroy()

    def test_preview_copy_row_and_cell(self):
        """Testa as funcionalidades de copiar célula e copiar linha na tabela de pré-visualização e no visualizador."""
        h1 = [
            "idinv", "invunidade", "dsestadoconservacao", "idapp", "dtlancamento",
            "marca", "idbem", "plaqueta", "obsapp", "invdescricao",
            "descricaochecada", "qtd", "colaborador", "isbemterceiro",
            "matchPercentage", "matchedBy", "origem", "Fase", "plaquetasgiig",
        ]
        r1 = [
            ["1", "Setor Central", "Bom", "1", "1", "M", "101", "7001", "Obs 1", "Mesa", "", "1", "c", "0", "", "", "sistema", "F1", "7001"],
            ["2", "Setor Central", "Regular", "2", "2", "M", "102", "7002", "Obs 2", "Cadeira", "", "1", "c", "0", "", "", "sistema", "F1", "7002"],
        ]
        h2 = ["Local", "TIPO", "PLAQUETA"]
        r2 = [
            ["Setor Central", "MOVEL", "7001"],
            ["Setor Central", "MOVEL", "7003"],
        ]

        res = compare_tables(
            headers1=h1,
            rows1=r1,
            col1_name="plaquetasgiig",
            headers2=h2,
            rows2=r2,
            col2_name="PLAQUETA",
        )

        root = tk.Tk()
        root.withdraw()
        try:
            app = PlanilhasBotApp(root)
            app.last_result = res
            app._refresh_preview_table()

            children = app.tree.get_children()
            self.assertEqual(len(children), 3)

            # Botões existem na interface
            self.assertTrue(hasattr(app, "btn_copy_cell"))
            self.assertTrue(hasattr(app, "btn_copy_row"))
            self.assertTrue(hasattr(app, "btn_v_copy_cell"))
            self.assertTrue(hasattr(app, "btn_v_copy_row"))

            first_id = children[0]
            first_vals = list(app.tree.item(first_id, "values"))
            app.tree.selection_set(first_id)

            # Verifica a coluna de número de linha (estilo Excel)
            self.assertEqual(str(first_vals[0]), "1")

            # 1. Copiar Célula (coluna da plaqueta, índice 3)
            app._copy_tree_cell(app.tree, item_id=first_id, col_idx=3)
            expected_cell = str(first_vals[3])
            self.assertEqual(root.clipboard_get(), expected_cell)
            self.assertIn("Célula", app.status_bar_var.get())

            # Copiar Célula do Nº da Linha (índice 0)
            app._copy_tree_cell(app.tree, item_id=first_id, col_idx=0)
            self.assertEqual(root.clipboard_get(), "1")

            # 2. Copiar Linha (tabulada - copia colunas de dados como no Excel, excluindo coluna Nº)
            app._copy_tree_row(app.tree, item_id=first_id, with_headers=False)
            expected_row = "\t".join(str(c) for c in first_vals[1:])
            self.assertEqual(root.clipboard_get(), expected_row)
            self.assertIn("Linha", app.status_bar_var.get())

            # 3. Copiar Linha com Cabeçalhos
            app._copy_tree_row(app.tree, item_id=first_id, with_headers=True)
            copied_text = root.clipboard_get()
            lines = copied_text.splitlines()
            self.assertEqual(len(lines), 2)
            self.assertIn("Número da Plaqueta", lines[0])
            self.assertEqual(lines[1], expected_row)

            # 4. Copiar Todas as Linhas Visíveis
            app._copy_all_tree_rows(app.tree)
            all_copied = root.clipboard_get().splitlines()
            self.assertEqual(len(all_copied), 1 + len(children))  # cabeçalho + 3 linhas

            # 5. Comportamento: 1 clique seleciona a linha inteira para copiar
            class DummyEvent:
                def __init__(self, x=0, y=0):
                    self.x = x
                    self.y = y

            # Simula identificar linha e coluna no evento de 1 clique
            orig_identify_row = app.tree.identify_row
            orig_identify_col = app.tree.identify_column
            app.tree.identify_row = lambda y: first_id
            app.tree.identify_column = lambda x: "#4"

            app._on_tree_click(DummyEvent(), tree=app.tree)
            self.assertEqual(app.tree._copy_target, "row")
            self.assertIn("Linha 1 selecionada para copiar", app.status_bar_var.get())

            # Ctrl+C após 1 clique copia a linha inteira
            app._on_tree_ctrl_c(event=None, tree=app.tree, with_shift=False)
            self.assertEqual(root.clipboard_get(), expected_row)

            # 6. Comportamento: 2 cliques (duplo clique) seleciona somente a célula clicada
            app._on_tree_double_click(DummyEvent(), tree=app.tree)
            self.assertEqual(app.tree._copy_target, "cell")
            self.assertEqual(app.tree._selected_cell, (first_id, 3))
            # Automaticamente copia a célula no duplo clique
            self.assertEqual(root.clipboard_get(), expected_cell)
            self.assertIn("Célula", app.status_bar_var.get())

            # Ctrl+C quando uma célula foi selecionada por duplo clique copia a célula
            app._on_tree_ctrl_c(event=None, tree=app.tree, with_shift=False)
            self.assertEqual(root.clipboard_get(), expected_cell)

            # Restaurar identify
            app.tree.identify_row = orig_identify_row
            app.tree.identify_column = orig_identify_col
        finally:
            root.destroy()

    def test_matching_edge_cases_and_smart_fallback(self):
        """Garante que formatações diversas, caracteres invisíveis e coluna alternativa encontrem o match corretamente."""
        # 1. Normalização avançada de plaquetas
        self.assertEqual(normalize_plaqueta("1063511,0"), "1063511")
        self.assertEqual(normalize_plaqueta("1063511,00"), "1063511")
        self.assertEqual(normalize_plaqueta("1.063.511,00"), "1063511")
        self.assertEqual(normalize_plaqueta("1,063,511.00"), "1063511")
        self.assertEqual(normalize_plaqueta("1.000"), "1000")
        self.assertEqual(normalize_plaqueta("100.000"), "100000")
        self.assertEqual(normalize_plaqueta("1,000"), "1000")
        self.assertEqual(normalize_plaqueta("1.063511E+6"), "1063511")
        self.assertEqual(normalize_plaqueta("1,063511E+06"), "1063511")
        self.assertEqual(normalize_plaqueta("1063511.0000000001"), "1063511")
        self.assertEqual(normalize_plaqueta("1063510.9999999999"), "1063511")
        self.assertEqual(normalize_plaqueta("\ufeff1063511\u200b"), "1063511")
        self.assertEqual(normalize_plaqueta("'1063511"), "1063511")

        # 2. Match entre Planilha 1 e Planilha 2 com formatações variadas e fallback inteligente
        h1 = ["invunidade", "plaqueta", "plaquetasgiig", "obsapp"]
        r1 = [
            ["Setor A", "1063511", "1063511,00", "Match com virgula decimal"],
            ["Setor A", "1000", "1.000", "Match milhar com ponto"],
            ["Setor A", "222222", "0", "Fallback quando plaquetasgiig eh zero"],
            ["Setor A", "333333", "S/P", "Fallback quando plaquetasgiig eh placeholder"],
            ["Setor A", "444444", "999999", "Fallback quando plaquetasgiig nao bate mas plaqueta bate na P2"],
            ["Setor B", "555555", "555555", "Pertence a outro setor"],
        ]
        h2 = ["Local", "TIPO", "PLAQUETA"]
        r2 = [
            ["Setor A", "MOVEL", "1.063.511"],
            ["Setor A", "MOVEL", "001000"],
            ["Setor A", "MOVEL", "222222\u200b"],
            ["Setor A", "MOVEL", "333333.00"],
            ["Setor A", "MOVEL", "444444"],
            ["Setor A", "MOVEL", "555555"],
        ]

        res = compare_tables(
            h1, r1, "plaquetasgiig",
            h2, r2, "PLAQUETA",
            fallback_col1_name="plaqueta",
            filter1_col="invunidade",
            filter1_values={"Setor A"},
            filter2_col="Local",
            filter2_values={"Setor A"},
        )
        # Todos os 5 itens de Setor A devem dar match! Apenas 555555 fica em P2 (com dica de Setor B)
        self.assertEqual(res.unique_matched, 5)
        self.assertEqual(res.unique_only_1, 0)
        self.assertEqual(res.unique_only_2, 1)
        only2_row = res.only_2_rows[1]
        self.assertEqual(only2_row[2], "555555")
        self.assertIn("Setor B", only2_row[1])

        # 3. Auto-habilitação da coluna alternativa na GUI quando P1 tem plaquetasgiig + plaqueta
        root = tk.Tk()
        root.withdraw()
        try:
            app = PlanilhasBotApp(root)
            app._on_loaded(1, ["Dados"], "Dados", h1, r1)
            self.assertEqual(app.col1_var.get(), "plaquetasgiig")
            self.assertEqual(app.fallback_col1_var.get(), "plaqueta")
            self.assertTrue(app.use_fallback1_var.get())
        finally:
            root.destroy()


if __name__ == "__main__":
    unittest.main(verbosity=2)

