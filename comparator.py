from collections import defaultdict
from datetime import datetime
from decimal import Decimal, InvalidOperation
import re
import unicodedata
from excel_engine import MiniXLSX


_INVISIBLE_CHARS_RE = re.compile(r"[\u200b-\u200f\u202a-\u202e\u2060\ufeff\u00ad]")
_PLACEHOLDER_PLAQUETAS = {
    "",
    "0",
    "SP",
    "SEMPLAQUETA",
    "SEM",
    "SEMETIQUETA",
    "SEMPATRIMONIO",
    "NA",
    "NULL",
    "NONE",
    "NI",
    "NAOINFORMADO",
    "NAOPOSSUI",
    "NAOTEM",
    "SEMINFORMACAO",
}


STATUS_BOTH = "Duplicado (Em Ambas as Tabelas)"
STATUS_ONLY_1 = "Não consta na Planilha 2 (Apenas P1)"
STATUS_ONLY_2 = "Não consta na Planilha 1 (Apenas P2)"
STATUS_EMPTY_1 = "Sem Plaqueta (Planilha 1)"
STATUS_EMPTY_2 = "Sem Plaqueta (Planilha 2)"

ORIGIN_BOTH = "Ambas (Planilha 1 e Planilha 2)"
ORIGIN_1 = "Planilha 1"
ORIGIN_2 = "Planilha 2"

EMPTY_FILTER_LABEL = "(Vazio)"

TABLE2_PATTERN_1 = "padrao1"
TABLE2_PATTERN_2 = "padrao2"

TABLE2_PATTERNS = {
    TABLE2_PATTERN_1: {
        "label": "Padrão 1: Local | TIPO | PLAQUETA",
        "expected_cols": ["Local", "TIPO", "PLAQUETA"],
        "plaqueta_candidates": ["PLAQUETA", "plaqueta", "plaquetasgiig", "patrimonio"],
        "summary_cols": ["TIPO", "obsapp", "DESCRICAO", "descricao", "Local"],
    },
    TABLE2_PATTERN_2: {
        "label": "Padrão 2: Local | Transferência | Plaqueta | Ano Bem | Bem | Estado de Conservação",
        "expected_cols": ["Local", "Transferência", "Plaqueta", "Ano Bem", "Bem", "Estado de Conservação"],
        "plaqueta_candidates": ["Plaqueta", "PLAQUETA", "plaquetasgiig", "patrimonio"],
        "summary_cols": ["Bem", "Estado de Conservação", "Ano Bem", "Transferência", "Local"],
    },
}


def normalize_plaqueta(
    value,
    strip_leading_zeros: bool = True,
    ignore_punctuation_spaces: bool = True,
    case_insensitive: bool = True,
) -> str:
    """Normaliza o número da plaqueta para comparação confiável entre planilhas."""
    if value is None:
        return ""
    s = _INVISIBLE_CHARS_RE.sub("", str(value)).strip().strip("'\"")
    if not s:
        return ""

    # Converte notação científica mesmo em células de texto/CSV (ex: "1.063511E+6" ou "1,063511E+06")
    if re.match(r"^-?\d+(?:[.,]\d+)?[eE][+-]?\d+$", s):
        try:
            d = Decimal(s.replace(",", "."))
            rounded = d.to_integral_value()
            if abs(d - rounded) < Decimal("1e-7"):
                s = str(int(rounded))
        except (InvalidOperation, ValueError):
            pass
    elif re.match(r"^-?\d+\.\d{7,}$", s):
        # Corrige imprecisão de ponto flutuante IEEE-754 (ex: "1063511.0000000001")
        try:
            d = Decimal(s)
            rounded = d.to_integral_value()
            if abs(d - rounded) < Decimal("1e-7"):
                s = str(int(rounded))
        except (InvalidOperation, ValueError):
            pass

    # Remove sufixo decimal .0 / ,0 (ex: "1063511.0", "1063511,00", "1.063.511,00"),
    # preservando separadores de milhar como "1.000" ou "100.000"
    m_br_mixed = re.match(r"^(-?\d{1,3}(?:\.\d{3})+),0+$", s)
    m_us_mixed = re.match(r"^(-?\d{1,3}(?:,\d{3})+)\.0+$", s)
    if m_br_mixed:
        s = m_br_mixed.group(1)
    elif m_us_mixed:
        s = m_us_mixed.group(1)
    else:
        m_dec = re.match(r"^(-?\d+)[.,](0+)$", s)
        if m_dec:
            int_part, zeros = m_dec.groups()
            if not (len(zeros) == 3 and 1 <= len(int_part.lstrip("-")) <= 3):
                s = int_part

    if case_insensitive:
        s = s.upper()

    if ignore_punctuation_spaces:
        # Remove espaços, pontos, vírgulas, hífens, barras e aspas comuns
        s = re.sub(r"[\s.\-_/\\,'\"]+", "", s)
    else:
        s = s.strip()

    if strip_leading_zeros and s:
        # Remove zeros à esquerda somente se sobrar algum dígito/caractere
        stripped = s.lstrip("0")
        s = stripped if stripped else "0"

    return s


def _is_placeholder_plaqueta(raw_val: str, norm_val: str) -> bool:
    """Identifica valores vazios ou marcadores sem número real de plaqueta."""
    if not norm_val:
        return True
    cleaned_alpha = re.sub(r"[^A-Z0-9]", "", normalize_unit_name(raw_val).upper())
    return norm_val.upper() in _PLACEHOLDER_PLAQUETAS or cleaned_alpha in _PLACEHOLDER_PLAQUETAS


def _build_summary_text(row: list, headers: list, preferred_cols: list) -> str:
    """Cria um texto resumido amigável com as colunas mais informativas de uma linha."""
    h_lower_map = {h.strip().lower(): idx for idx, h in enumerate(headers)}
    h_norm_map = {normalize_unit_name(h): idx for idx, h in enumerate(headers)}
    parts = []
    for col in preferred_cols:
        idx = h_lower_map.get(col.lower())
        if idx is None:
            idx = h_norm_map.get(normalize_unit_name(col))
        if idx is not None and idx < len(row):
            val = str(row[idx]).strip()
            if val:
                parts.append(val)
    return " | ".join(parts)


def detect_best_column(headers: list, candidates: list, fallback_to_first: bool = True) -> str:
    """Encontra automaticamente a coluna mais provável baseada em candidatos em ordem de prioridade."""
    if not headers:
        return ""
    lower_map = {h.strip().lower(): h for h in headers}
    norm_map = {normalize_unit_name(h): h for h in headers}
    for cand in candidates:
        c_low = cand.strip().lower()
        if c_low in lower_map:
            return lower_map[c_low]
        c_norm = normalize_unit_name(cand)
        if c_norm in norm_map:
            return norm_map[c_norm]
    # Busca parcial
    for cand in candidates:
        c_norm = normalize_unit_name(cand)
        for h in headers:
            if cand.lower() in h.strip().lower() or (c_norm and c_norm in normalize_unit_name(h)):
                return h
    return headers[0] if fallback_to_first else ""


def find_column_ci(headers: list, target_name: str) -> str:
    """Retorna o nome exato da coluna caso exista (sem diferenciar maiúsculas/minúsculas/acentos)."""
    target = target_name.strip().lower()
    for h in headers:
        if h.strip().lower() == target:
            return h
    target_norm = normalize_unit_name(target_name)
    for h in headers:
        if normalize_unit_name(h) == target_norm:
            return h
    return ""


def detect_table2_pattern(headers: list) -> str | None:
    """Detecta automaticamente se os cabeçalhos pertencem ao Padrão 1 ou Padrão 2."""
    if not headers:
        return None
    norm_headers = {normalize_unit_name(h) for h in headers}
    has_p2_markers = bool(norm_headers & {"transferencia", "ano bem", "bem", "estado de conservacao"})
    has_p1_markers = "tipo" in norm_headers
    if has_p2_markers and not has_p1_markers:
        return TABLE2_PATTERN_2
    if has_p1_markers and not has_p2_markers:
        return TABLE2_PATTERN_1
    return None


def validate_table2_pattern(headers: list, pattern_key: str) -> tuple[bool, list]:
    """Verifica se todas as colunas esperadas do padrão selecionado estão presentes."""
    spec = TABLE2_PATTERNS.get(pattern_key, TABLE2_PATTERNS[TABLE2_PATTERN_1])
    missing = [col for col in spec["expected_cols"] if not find_column_ci(headers, col)]
    return (len(missing) == 0, missing)


def get_unique_column_values(headers: list, rows: list, column_name: str) -> list:
    """Retorna lista ordenada de tuplas (valor, contagem) para uma coluna."""
    if not column_name or column_name not in headers:
        return []
    col_idx = headers.index(column_name)
    counts = defaultdict(int)
    for row in rows:
        raw = str(row[col_idx]).strip() if col_idx < len(row) and row[col_idx] is not None else ""
        key = raw if raw else EMPTY_FILTER_LABEL
        counts[key] += 1

    non_empty = sorted((k for k in counts if k != EMPTY_FILTER_LABEL), key=lambda s: s.lower())
    result = [(k, counts[k]) for k in non_empty]
    if EMPTY_FILTER_LABEL in counts:
        result.append((EMPTY_FILTER_LABEL, counts[EMPTY_FILTER_LABEL]))
    return result


def normalize_unit_name(text: str) -> str:
    """Normaliza nome de unidade/local (sem acentos, sem invisíveis, espaços colapsados, minúsculo)."""
    cleaned = _INVISIBLE_CHARS_RE.sub("", text or "")
    s = re.sub(r"\s+", " ", cleaned.strip())
    nfkd = unicodedata.normalize("NFKD", s)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch)).lower()


def normalize_localizado(value) -> str:
    """Normaliza os valores da coluna Localizado ('Sim' / 'Não')."""
    raw = str(value).strip() if value is not None else ""
    if not raw:
        return ""
    norm = normalize_unit_name(raw)
    if norm == "sim":
        return "Sim"
    if norm == "nao":
        return "Não"
    return raw


def _compile_filter_matcher(selected_values: set | None):
    if selected_values is None:
        return None
    include_empty = EMPTY_FILTER_LABEL in selected_values
    norm_vals = {
        normalize_unit_name(v) for v in selected_values if v != EMPTY_FILTER_LABEL and normalize_unit_name(v)
    }
    return norm_vals, include_empty


def _row_matches_filter(row: list, col_idx: int, matcher) -> bool:
    if matcher is None:
        return True
    norm_vals, include_empty = matcher
    raw = str(row[col_idx]).strip() if col_idx < len(row) and row[col_idx] is not None else ""
    if not raw:
        return include_empty
    return normalize_unit_name(raw) in norm_vals


def _format_filter_summary(selected_values: set | None) -> str:
    if selected_values is None:
        return "Todas as unidades (sem filtro)"
    sorted_vals = sorted(selected_values, key=lambda s: s.lower())
    if len(sorted_vals) <= 3:
        return ", ".join(sorted_vals)
    return f"{len(sorted_vals)} unidades selecionadas ({', '.join(sorted_vals[:2])}...)"


def count_filtered_rows(headers: list, rows: list, column_name: str, selected_values: set | None) -> int:
    """Conta quantas linhas permanecem após aplicar o filtro na coluna."""
    if selected_values is None or not column_name or column_name not in headers:
        return len(rows)
    col_idx = headers.index(column_name)
    matcher = _compile_filter_matcher(selected_values)
    return sum(1 for row in rows if _row_matches_filter(row, col_idx, matcher))


class ComparisonResult:
    def __init__(self):
        self.file1_name = ""
        self.file2_name = ""
        self.sheet1_name = ""
        self.sheet2_name = ""
        self.col1_name = ""
        self.col2_name = ""
        self.fallback_col1_name = ""
        self.timestamp = ""

        self.headers1 = []
        self.headers2 = []

        # Estatísticas
        self.total_rows_1 = 0
        self.total_rows_1_unfiltered = 0
        self.total_rows_2 = 0
        self.total_rows_2_unfiltered = 0
        self.filter1_summary = ""
        self.filter2_summary = ""
        self.empty_plaqueta_1 = 0
        self.empty_plaqueta_2 = 0
        self.unique_plaquetas_1 = 0
        self.unique_plaquetas_2 = 0
        self.unique_matched = 0
        self.unique_only_1 = 0
        self.unique_only_2 = 0
        self.internal_dups_1 = 0
        self.internal_dups_2 = 0

        # Tabelas de saída (lista de linhas incluindo cabeçalho na posição 0)
        self.consolidated_rows = []
        self.duplicates_rows = []
        self.only_1_rows = []
        self.only_2_rows = []
        self.empty_rows = []
        self.summary_rows = []

        # Contagens de linhas de dados (sem cabeçalho)
        self.count_duplicates_rows = 0
        self.count_only_1_rows = 0
        self.count_only_2_rows = 0
        self.count_empty_rows = 0
        self.count_consolidated_rows = 0

        # Suporte à coluna opcional Localizado (Planilha 2)
        self.has_localizado = False
        self.localizado_col_name = ""
        self.localizado_sim_count = 0
        self.localizado_nao_count = 0
        self.consolidated_red_rows = set()
        self.duplicates_red_rows = set()
        self.only_1_red_rows = set()
        self.only_2_red_rows = set()
        self.empty_red_rows = set()

        # Suporte a destaque amarelo para origem = dataflex (Planilha 1)
        self.consolidated_yellow_rows = set()
        self.duplicates_yellow_rows = set()
        self.only_1_yellow_rows = set()
        self.only_2_yellow_rows = set()
        self.empty_yellow_rows = set()


def compare_tables(
    headers1: list,
    rows1: list,
    col1_name: str,
    headers2: list,
    rows2: list,
    col2_name: str,
    file1_name: str = "Planilha 1",
    file2_name: str = "Planilha 2",
    sheet1_name: str = "",
    sheet2_name: str = "",
    fallback_col1_name: str = "",
    strip_leading_zeros: bool = True,
    ignore_punctuation_spaces: bool = True,
    case_insensitive: bool = True,
    include_empty_in_consolidated: bool = True,
    include_extra_columns: bool = False,
    filter1_col: str = "",
    filter1_values: set | None = None,
    filter2_col: str = "",
    filter2_values: set | None = None,
    table2_pattern: str = TABLE2_PATTERN_1,
) -> ComparisonResult:
    """Executa a comparação completa entre Planilha 1 e Planilha 2."""
    if col1_name not in headers1:
        raise ValueError(f"Coluna '{col1_name}' não encontrada na Planilha 1.")
    if col2_name not in headers2:
        raise ValueError(f"Coluna '{col2_name}' não encontrada na Planilha 2.")

    filter1_idx = None
    matcher1 = None
    if filter1_values is not None and filter1_col:
        if filter1_col not in headers1:
            raise ValueError(f"Coluna de filtro '{filter1_col}' não encontrada na Planilha 1.")
        filter1_idx = headers1.index(filter1_col)
        matcher1 = _compile_filter_matcher(filter1_values)

    filter2_idx = None
    matcher2 = None
    if filter2_values is not None and filter2_col:
        if filter2_col not in headers2:
            raise ValueError(f"Coluna de filtro '{filter2_col}' não encontrada na Planilha 2.")
        filter2_idx = headers2.index(filter2_col)
        matcher2 = _compile_filter_matcher(filter2_values)

    idx1 = headers1.index(col1_name)
    idx2 = headers2.index(col2_name)
    fb_idx1 = headers1.index(fallback_col1_name) if (fallback_col1_name and fallback_col1_name in headers1) else None

    res = ComparisonResult()
    res.file1_name = file1_name
    res.file2_name = file2_name
    res.sheet1_name = sheet1_name
    res.sheet2_name = sheet2_name
    res.col1_name = col1_name
    res.col2_name = col2_name
    res.fallback_col1_name = fallback_col1_name
    res.timestamp = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    res.headers1 = list(headers1)
    res.headers2 = list(headers2)
    res.total_rows_1_unfiltered = len(rows1)
    res.total_rows_2_unfiltered = len(rows2)

    def _norm(v):
        return normalize_plaqueta(
            v,
            strip_leading_zeros=strip_leading_zeros,
            ignore_punctuation_spaces=ignore_punctuation_spaces,
            case_insensitive=case_insensitive,
        )

    # 1. Processa Planilha 2 primeiro para saber todas as chaves existentes em P2
    map2 = defaultdict(list)
    empty2 = []
    filtered_count_2 = 0

    localizado_col = find_column_ci(headers2, "Localizado")
    loc_idx2 = headers2.index(localizado_col) if localizado_col else None
    res.has_localizado = bool(localizado_col)
    res.localizado_col_name = localizado_col
    sim_count = 0
    nao_count = 0

    for r_idx, row in enumerate(rows2, start=2):
        if filter2_idx is not None and not _row_matches_filter(row, filter2_idx, matcher2):
            continue

        filtered_count_2 += 1
        if loc_idx2 is not None:
            loc_val = normalize_localizado(row[loc_idx2] if loc_idx2 < len(row) else "")
            if loc_val == "Sim":
                sim_count += 1
            elif loc_val == "Não":
                nao_count += 1

        raw_val = str(row[idx2]).strip() if idx2 < len(row) and row[idx2] is not None else ""
        norm_val = _norm(raw_val)
        if not norm_val:
            empty2.append((r_idx, raw_val, row))
        else:
            map2[norm_val].append((r_idx, raw_val, row))

    res.localizado_sim_count = sim_count
    res.localizado_nao_count = nao_count
    res.total_rows_2 = filtered_count_2
    res.filter2_summary = _format_filter_summary(filter2_values) if filter2_idx is not None else "Todas as unidades (sem filtro)"

    # 2. Processa Planilha 1 com fallback inteligente e rastreio de outras unidades
    map1 = defaultdict(list)  # norm_key -> list of (orig_row_num, raw_plaqueta, row_data, fb_note)
    empty1 = []
    filtered_count_1 = 0
    unfiltered_other_units = defaultdict(set)  # norm_key -> set of invunidade names outside filter1

    for r_idx, row in enumerate(rows1, start=2):
        raw_primary = str(row[idx1]).strip() if idx1 < len(row) and row[idx1] is not None else ""
        norm_primary = _norm(raw_primary)
        raw_fb = ""
        norm_fb = ""
        if fb_idx1 is not None and fb_idx1 < len(row) and row[fb_idx1] is not None:
            raw_fb = str(row[fb_idx1]).strip()
            norm_fb = _norm(raw_fb)

        if filter1_idx is not None and not _row_matches_filter(row, filter1_idx, matcher1):
            unit_label = str(row[filter1_idx]).strip() if filter1_idx < len(row) and row[filter1_idx] is not None else ""
            unit_label = unit_label or EMPTY_FILTER_LABEL
            if norm_primary and not _is_placeholder_plaqueta(raw_primary, norm_primary):
                unfiltered_other_units[norm_primary].add(unit_label)
            if norm_fb and not _is_placeholder_plaqueta(raw_fb, norm_fb):
                unfiltered_other_units[norm_fb].add(unit_label)
            continue

        filtered_count_1 += 1
        chosen_raw = raw_primary
        chosen_norm = norm_primary
        fb_note = ""

        if fb_idx1 is not None and norm_fb and not _is_placeholder_plaqueta(raw_fb, norm_fb):
            if _is_placeholder_plaqueta(raw_primary, norm_primary):
                chosen_raw = raw_fb
                chosen_norm = norm_fb
                if raw_primary:
                    fb_note = f"Match via {fallback_col1_name}"
            elif norm_primary not in map2 and norm_fb in map2:
                chosen_raw = raw_fb
                chosen_norm = norm_fb
                fb_note = f"Match via {fallback_col1_name}"

        if not chosen_norm:
            empty1.append((r_idx, chosen_raw, row))
        else:
            map1[chosen_norm].append((r_idx, chosen_raw, row, fb_note))

    res.total_rows_1 = filtered_count_1
    res.filter1_summary = _format_filter_summary(filter1_values) if filter1_idx is not None else "Todas as unidades (sem filtro)"

    keys1 = set(map1.keys())
    keys2 = set(map2.keys())

    keys_both = sorted(keys1 & keys2, key=lambda k: (len(k), k))
    keys_only_1 = sorted(keys1 - keys2, key=lambda k: (len(k), k))
    keys_only_2 = sorted(keys2 - keys1, key=lambda k: (len(k), k))

    res.empty_plaqueta_1 = len(empty1)
    res.empty_plaqueta_2 = len(empty2)
    res.unique_plaquetas_1 = len(keys1)
    res.unique_plaquetas_2 = len(keys2)
    res.unique_matched = len(keys_both)
    res.unique_only_1 = len(keys_only_1)
    res.unique_only_2 = len(keys_only_2)
    res.internal_dups_1 = sum(1 for v in map1.values() if len(v) > 1)
    res.internal_dups_2 = sum(1 for v in map2.values() if len(v) > 1)

    pattern_spec = TABLE2_PATTERNS.get(table2_pattern, TABLE2_PATTERNS[TABLE2_PATTERN_1])
    p1_pref = ["invunidade", "invdescricao", "descricaochecada", "obsapp", "marca", "dsestadoconservacao"]
    p2_pref = pattern_spec["summary_cols"]

    dsestado_col1 = find_column_ci(headers1, "dsestadoconservacao")
    dsestado_idx1 = headers1.index(dsestado_col1) if dsestado_col1 else None
    origem_col1 = find_column_ci(headers1, "origem")
    origem_idx1 = headers1.index(origem_col1) if origem_col1 else None

    base_header = [
        "Tabela de Origem",
        "Situação",
        "Número da Plaqueta",
        f"Plaqueta P1 ({col1_name})",
        f"Plaqueta P2 ({col2_name})",
        "Resumo Planilha 1",
        dsestado_col1 or "dsestadoconservacao",
    ]
    if res.has_localizado:
        base_header.extend(["Localizado", "Qtd Encontrado (Sim)", "Qtd Não Encontrado (Não)"])

    p1_pref_headers = [f"[P1] {h}" for h in headers1]
    p2_pref_headers = [f"[P2] {h}" for h in headers2]

    if include_extra_columns:
        extra_headers = [
            "Resumo Planilha 2",
            "Qtd P1",
            "Qtd P2",
            "Linha P1",
            "Linha P2",
        ] + p1_pref_headers + p2_pref_headers
        consolidated_header = base_header + extra_headers
        duplicates_header = list(consolidated_header)
        only1_header = base_header + ["Qtd na P1", "Linha P1"] + list(headers1)
        only2_header = base_header + ["Qtd na P2", "Linha P2"] + list(headers2)
        empty_header = base_header + ["Linha Original"] + p1_pref_headers + p2_pref_headers
    else:
        consolidated_header = list(base_header)
        duplicates_header = list(base_header)
        only1_header = list(base_header)
        only2_header = list(base_header)
        empty_header = list(base_header)

    consolidated_data = []
    duplicates_data = []
    only1_data = []
    only2_data = []
    empty_data = []

    blank_p1 = [""] * len(headers1)
    blank_p2 = [""] * len(headers2)

    def _get_row1_estado(row1_data) -> str:
        if dsestado_idx1 is None or row1_data is None:
            return ""
        if dsestado_idx1 < len(row1_data) and row1_data[dsestado_idx1] is not None:
            return str(row1_data[dsestado_idx1]).strip()
        return ""

    def _get_row2_localizado(row2_data) -> str:
        if loc_idx2 is None or row2_data is None:
            return ""
        return normalize_localizado(row2_data[loc_idx2] if loc_idx2 < len(row2_data) else "")

    def _is_row1_dataflex(row1_data) -> bool:
        if origem_idx1 is None or row1_data is None:
            return False
        raw_orig = row1_data[origem_idx1] if origem_idx1 < len(row1_data) else ""
        return normalize_unit_name(str(raw_orig or "")) == "dataflex"

    def _make_base_row(origin, sit, disp_plaq, raw1, raw2, sum1, estado1="", loc_val=""):
        row_out = [origin, sit, disp_plaq, raw1, raw2, sum1, estado1]
        if res.has_localizado:
            row_out.extend([loc_val, sim_count, nao_count])
        return row_out

    # 1. Duplicados entre as duas tabelas
    for key in keys_both:
        list1 = map1[key]
        list2 = map2[key]
        count1 = len(list1)
        count2 = len(list2)
        total_pairs = max(count1, count2)

        for i in range(total_pairs):
            r_num1, raw1, row1, fb_note = list1[min(i, count1 - 1)]
            r_num2, raw2, row2 = list2[min(i, count2 - 1)]
            sum1 = _build_summary_text(row1, headers1, p1_pref)
            sum2 = _build_summary_text(row2, headers2, p2_pref)
            display_plaq = raw1 or raw2 or key
            estado1 = _get_row1_estado(row1)
            loc_val = _get_row2_localizado(row2)
            is_dataflex = _is_row1_dataflex(row1)

            sit_text = STATUS_BOTH
            if count1 > 1 or count2 > 1:
                sit_text = f"{STATUS_BOTH} [Múltiplo: {count1}x P1 / {count2}x P2]"
            if fb_note:
                sit_text = f"{sit_text} [{fb_note}]"

            full_row = _make_base_row(ORIGIN_BOTH, sit_text, display_plaq, raw1, raw2, sum1, estado1, loc_val)
            if include_extra_columns:
                full_row += [sum2, count1, count2, r_num1, r_num2] + list(row1) + list(row2)

            duplicates_data.append(full_row)
            consolidated_data.append(full_row)
            if loc_val == "Não":
                res.duplicates_red_rows.add(len(duplicates_data))
                res.consolidated_red_rows.add(len(consolidated_data))
            if is_dataflex:
                res.duplicates_yellow_rows.add(len(duplicates_data))
                res.consolidated_yellow_rows.add(len(consolidated_data))

    # 2. Exclusivos da Planilha 1 (não estão na Planilha 2)
    for key in keys_only_1:
        list1 = map1[key]
        count1 = len(list1)
        for r_num1, raw1, row1, _ in list1:
            sum1 = _build_summary_text(row1, headers1, p1_pref)
            sit_text = STATUS_ONLY_1 if count1 == 1 else f"{STATUS_ONLY_1} [Repetido {count1}x na P1]"
            display_plaq = raw1 or key
            estado1 = _get_row1_estado(row1)
            is_dataflex = _is_row1_dataflex(row1)

            base_r = _make_base_row(ORIGIN_1, sit_text, display_plaq, raw1, "", sum1, estado1, "")
            if include_extra_columns:
                c_row = base_r + ["", count1, 0, r_num1, ""] + list(row1) + blank_p2
                o1_row = base_r + [count1, r_num1] + list(row1)
            else:
                c_row = list(base_r)
                o1_row = list(base_r)

            consolidated_data.append(c_row)
            only1_data.append(o1_row)
            if is_dataflex:
                res.consolidated_yellow_rows.add(len(consolidated_data))
                res.only_1_yellow_rows.add(len(only1_data))

    # 3. Exclusivos da Planilha 2 (não estão na Planilha 1)
    for key in keys_only_2:
        list2 = map2[key]
        count2 = len(list2)
        other_units = sorted(unfiltered_other_units.get(key, ()), key=lambda s: s.lower())
        other_hint = ""
        if other_units:
            shown = ", ".join(other_units[:2])
            if len(other_units) > 2:
                shown += f" (+{len(other_units) - 2})"
            other_hint = f" [Existe na P1 em outra invunidade: {shown}]"

        for r_num2, raw2, row2 in list2:
            sum2 = _build_summary_text(row2, headers2, p2_pref)
            sit_text = STATUS_ONLY_2 if count2 == 1 else f"{STATUS_ONLY_2} [Repetido {count2}x na P2]"
            if other_hint:
                sit_text = f"{sit_text}{other_hint}"
            display_plaq = raw2 or key
            loc_val = _get_row2_localizado(row2)

            base_r = _make_base_row(ORIGIN_2, sit_text, display_plaq, "", raw2, "", "", loc_val)
            if include_extra_columns:
                c_row = base_r + [sum2, 0, count2, "", r_num2] + blank_p1 + list(row2)
                o2_row = base_r + [count2, r_num2] + list(row2)
            else:
                c_row = list(base_r)
                o2_row = list(base_r)

            consolidated_data.append(c_row)
            only2_data.append(o2_row)
            if loc_val == "Não":
                res.consolidated_red_rows.add(len(consolidated_data))
                res.only_2_red_rows.add(len(only2_data))

    # 4. Linhas sem plaqueta
    for r_num1, raw1, row1 in empty1:
        sum1 = _build_summary_text(row1, headers1, p1_pref)
        estado1 = _get_row1_estado(row1)
        is_dataflex = _is_row1_dataflex(row1)
        base_r = _make_base_row(ORIGIN_1, STATUS_EMPTY_1, "", "", "", sum1, estado1, "")
        if include_extra_columns:
            e_row = base_r + [r_num1] + list(row1) + blank_p2
            c_row = base_r + ["", 0, 0, r_num1, ""] + list(row1) + blank_p2
        else:
            e_row = list(base_r)
            c_row = list(base_r)
        empty_data.append(e_row)
        if is_dataflex:
            res.empty_yellow_rows.add(len(empty_data))
        if include_empty_in_consolidated:
            consolidated_data.append(c_row)
            if is_dataflex:
                res.consolidated_yellow_rows.add(len(consolidated_data))

    for r_num2, raw2, row2 in empty2:
        sum2 = _build_summary_text(row2, headers2, p2_pref)
        loc_val = _get_row2_localizado(row2)
        base_r = _make_base_row(ORIGIN_2, STATUS_EMPTY_2, "", "", "", "", "", loc_val)
        if include_extra_columns:
            e_row = base_r + [r_num2] + blank_p1 + list(row2)
            c_row = base_r + [sum2, 0, 0, "", r_num2] + blank_p1 + list(row2)
        else:
            e_row = list(base_r)
            c_row = list(base_r)
        empty_data.append(e_row)
        if loc_val == "Não":
            res.empty_red_rows.add(len(empty_data))
        if include_empty_in_consolidated:
            consolidated_data.append(c_row)
            if loc_val == "Não":
                res.consolidated_red_rows.add(len(consolidated_data))

    res.consolidated_rows = [consolidated_header] + consolidated_data
    res.duplicates_rows = [duplicates_header] + duplicates_data
    res.only_1_rows = [only1_header] + only1_data
    res.only_2_rows = [only2_header] + only2_data
    res.empty_rows = [empty_header] + empty_data

    res.count_consolidated_rows = len(consolidated_data)
    res.count_duplicates_rows = len(duplicates_data)
    res.count_only_1_rows = len(only1_data)
    res.count_only_2_rows = len(only2_data)
    res.count_empty_rows = len(empty_data)

    # 5. Resumo Executivo
    res.summary_rows = [
        ["Indicador / Descrição", "Valor", "Observações"],
        ["Data / Hora da Comparação", res.timestamp, ""],
        ["Planilha 1 (Arquivo)", file1_name, f"Aba: {sheet1_name or '-'} | Coluna Chave: {col1_name}"],
        ["Filtro da Planilha 1 (invunidade)", res.filter1_summary, f"Linhas consideradas: {res.total_rows_1} de {res.total_rows_1_unfiltered}"],
        ["Planilha 2 (Arquivo)", file2_name, f"Aba: {sheet2_name or '-'} | Coluna Chave: {col2_name}"],
        ["Padrão da Planilha 2", pattern_spec["label"], ""],
        ["Filtro da Planilha 2 (Local)", res.filter2_summary, f"Linhas com match no Local: {res.total_rows_2}"],
        ["Total de Linhas na Planilha 1", res.total_rows_1, f"Plaquetas únicas: {res.unique_plaquetas_1}"],
        ["Total de Linhas na Planilha 2", res.total_rows_2, f"Plaquetas únicas: {res.unique_plaquetas_2}"],
        ["Duplicados entre as duas tabelas (Plaquetas em Ambas)", res.unique_matched, f"Total de registros na aba Duplicados: {res.count_duplicates_rows}"],
        ["Exclusivos da Planilha 1 (Não constam na Planilha 2)", res.unique_only_1, f"Total de linhas na aba Apenas P1: {res.count_only_1_rows}"],
        ["Exclusivos da Planilha 2 (Não constam na Planilha 1)", res.unique_only_2, f"Total de linhas na aba Apenas P2: {res.count_only_2_rows}"],
        ["Linhas sem Plaqueta na Planilha 1", res.empty_plaqueta_1, "Itens com coluna chave vazia na Planilha 1"],
        ["Linhas sem Plaqueta na Planilha 2", res.empty_plaqueta_2, "Itens com coluna chave vazia na Planilha 2"],
        ["Plaquetas repetidas internamente na Planilha 1", res.internal_dups_1, "Mesma plaqueta aparece mais de 1x dentro da P1"],
        ["Plaquetas repetidas internamente na Planilha 2", res.internal_dups_2, "Mesma plaqueta aparece mais de 1x dentro da P2"],
    ]
    if res.has_localizado:
        res.summary_rows.extend([
            ["Localizado = Sim (Encontrados na P2)", res.localizado_sim_count, f"Coluna detectada na Planilha 2: {localizado_col}"],
            ["Localizado = Não (Não encontrados na P2)", res.localizado_nao_count, "Linhas destacadas em vermelho nas abas de resultado"],
        ])

    return res


def _style_status_cell(row_idx_0: int, col_idx_0: int, value) -> int:
    if row_idx_0 == 0:
        return MiniXLSX.STYLE_HEADER
    if col_idx_0 in (0, 1):
        txt = str(value or "")
        if "Duplicado" in txt or "Ambas" in txt:
            return MiniXLSX.STYLE_STATUS_BOTH
        if "Planilha 2 (Apenas P1)" in txt or txt == ORIGIN_1:
            return MiniXLSX.STYLE_STATUS_P1
        if "Planilha 1 (Apenas P2)" in txt or txt == ORIGIN_2:
            return MiniXLSX.STYLE_STATUS_P2
        if "Sem Plaqueta" in txt:
            return MiniXLSX.STYLE_STATUS_EMPTY
    return MiniXLSX.STYLE_NORMAL


def make_status_style_fn(red_rows: set | None = None, yellow_rows: set | None = None):
    """Cria função de estilo aplicando linha vermelha (não encontrado) e amarela (origem=dataflex)."""
    red_set = set(red_rows) if red_rows else set()
    yellow_set = set(yellow_rows) if yellow_rows else set()

    def _style_fn(row_idx_0: int, col_idx_0: int, value) -> int:
        if row_idx_0 == 0:
            return MiniXLSX.STYLE_HEADER
        if row_idx_0 in red_set:
            return MiniXLSX.STYLE_NOT_FOUND_RED
        if row_idx_0 in yellow_set:
            return MiniXLSX.STYLE_DATAFLEX_YELLOW
        return _style_status_cell(row_idx_0, col_idx_0, value)

    return _style_fn


def _style_summary_cell(row_idx_0: int, col_idx_0: int, value) -> int:
    if row_idx_0 == 0:
        return MiniXLSX.STYLE_HEADER
    if col_idx_0 == 0:
        return MiniXLSX.STYLE_BOLD
    return MiniXLSX.STYLE_NORMAL


def build_single_workbook_specs(res: ComparisonResult) -> list:
    specs = [
        {
            "name": "Terceira Tabela (Geral)",
            "rows": res.consolidated_rows,
            "style_fn": make_status_style_fn(res.consolidated_red_rows, res.consolidated_yellow_rows),
        },
        {
            "name": "Duplicados (Em Ambas)",
            "rows": res.duplicates_rows,
            "style_fn": make_status_style_fn(res.duplicates_red_rows, res.duplicates_yellow_rows),
        },
        {
            "name": "Apenas Planilha 1",
            "rows": res.only_1_rows,
            "style_fn": make_status_style_fn(res.only_1_red_rows, res.only_1_yellow_rows),
        },
        {
            "name": "Apenas Planilha 2",
            "rows": res.only_2_rows,
            "style_fn": make_status_style_fn(res.only_2_red_rows, res.only_2_yellow_rows),
        },
        {
            "name": "Resumo",
            "rows": res.summary_rows,
            "style_fn": _style_summary_cell,
            "autofilter": False,
        },
    ]
    if res.count_empty_rows > 0:
        specs.append({
            "name": "Sem Plaqueta",
            "rows": res.empty_rows,
            "style_fn": make_status_style_fn(res.empty_red_rows, res.empty_yellow_rows),
        })
    return specs

