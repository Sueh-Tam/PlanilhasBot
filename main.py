import ctypes
import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import unicodedata

from comparator import (
    ComparisonResult,
    ORIGIN_1,
    ORIGIN_2,
    ORIGIN_BOTH,
    TABLE2_PATTERN_1,
    TABLE2_PATTERN_2,
    TABLE2_PATTERNS,
    build_single_workbook_specs,
    compare_tables,
    count_filtered_rows,
    detect_best_column,
    detect_table2_pattern,
    find_column_ci,
    get_unique_column_values,
    make_status_style_fn,
    validate_table2_pattern,
    _style_status_cell,
    _style_summary_cell,
)
from excel_engine import SpreadsheetIO


def enable_high_dpi():
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


DEFAULT_SHEET2_NAME = "planilha_comparação_oxy"


def sanitize_filename(name: str, default: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]', "-", (name or "").strip())
    # Remove extensão caso o usuário tenha digitado .xlsx ou .csv no campo base
    cleaned = re.sub(r"\.(xlsx|csv)$", "", cleaned, flags=re.IGNORECASE).strip()
    cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" .")
    return cleaned if cleaned else default


def build_base_filename(code: str, selected_invunidades: set | None) -> str:
    """Gera o nome base do arquivo seguindo o padrão '{código} - {invunidade}'."""
    if selected_invunidades is None:
        unit_part = "Todas as unidades"
    elif len(selected_invunidades) == 1:
        unit_part = next(iter(selected_invunidades))
    else:
        ordered = sorted(selected_invunidades, key=lambda s: s.lower())
        joined = ", ".join(ordered)
        unit_part = joined if (len(ordered) <= 2 and len(joined) <= 60) else f"{len(ordered)} unidades"

    code_clean = (code or "").strip()
    raw = f"{code_clean} - {unit_part}" if code_clean else unit_part
    return sanitize_filename(raw, "Comparacao_Patrimonios")


def _normalize_search_text(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text or "")
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch)).lower().strip()


class SearchableDropdown(tk.Frame):
    """Dropdown pesquisável com suporte a seleção múltipla e filtro em tempo real."""

    EMPTY_LABEL = "(Nenhuma unidade encontrada)"
    ALL_LABEL = "(Todas as unidades)"

    def __init__(self, parent, textvariable: tk.StringVar, on_select=None, width: int = 24, multi_select: bool = False):
        super().__init__(parent, bg="#CBD5E1", padx=1, pady=1)
        self.var = textvariable
        self.on_select = on_select
        self.multi_select = multi_select
        self._all_values: list[str] = []
        self._selected_values: set[str] | None = None
        self._displayed_raw_items: list[str] = []
        self._toggled_in_popup = False
        self._state = "disabled"
        self._last_valid_value = ""
        self._popup: tk.Toplevel | None = None
        self._listbox: tk.Listbox | None = None
        self._scrollbar: ttk.Scrollbar | None = None
        self._popup_count_var = tk.StringVar(value="")
        self._bound_top = False
        self._is_showing_popup = False

        inner = tk.Frame(self, bg="#FFFFFF")
        inner.pack(fill="both", expand=True)

        self.entry = tk.Entry(
            inner,
            textvariable=self.var,
            relief="flat",
            bd=0,
            bg="#FFFFFF",
            fg="#1F2937",
            disabledbackground="#F3F4F6",
            disabledforeground="#6B7280",
            font=("Segoe UI", 9),
            width=width,
        )
        self.entry.pack(side="left", fill="both", expand=True, padx=(6, 2), pady=2)

        self.btn_arrow = tk.Button(
            inner,
            text="▼",
            relief="flat",
            bd=0,
            bg="#E5E7EB",
            activebackground="#D1D5DB",
            fg="#374151",
            disabledforeground="#9CA3AF",
            font=("Segoe UI", 7),
            width=3,
            cursor="hand2",
            command=self._on_arrow_click,
        )
        self.btn_arrow.pack(side="right", fill="y")

        self.entry.bind("<FocusIn>", self._on_focus_in)
        self.entry.bind("<Button-1>", self._on_entry_click)
        self.entry.bind("<KeyRelease>", self._on_key_release)
        self.entry.bind("<Down>", self._on_key_down)
        self.entry.bind("<Up>", self._on_key_up)
        self.entry.bind("<Return>", self._on_return)
        self.entry.bind("<KP_Enter>", self._on_return)
        self.entry.bind("<Escape>", lambda e: self._cancel_edit())
        self.entry.bind("<FocusOut>", self._on_focus_out)

        self.set_state("disabled")

    def configure(self, cnf=None, **kw):
        values = kw.pop("values", None)
        state = kw.pop("state", None)
        if values is not None:
            self.set_values(values)
        if state is not None:
            self.set_state(state)
        if cnf or kw:
            super().configure(cnf or {}, **kw)

    config = configure

    def set_values(self, values: list[str]):
        self._all_values = list(values)
        valid_real = set(self._real_values())
        if self._selected_values is not None:
            filtered = {v for v in self._selected_values if v in valid_real}
            self._selected_values = filtered if filtered and len(filtered) < len(valid_real) else None

    def _real_values(self) -> list[str]:
        return [v for v in self._all_values if v != self.ALL_LABEL]

    def _format_selection_text(self) -> str:
        if self._selected_values is None:
            return self.ALL_LABEL if self.ALL_LABEL in self._all_values else self._last_valid_value
        if len(self._selected_values) == 1:
            return next(iter(self._selected_values))
        return f"({len(self._selected_values)} unidades selecionadas)"

    def _format_listbox_item(self, raw_val: str) -> str:
        if not self.multi_select or raw_val == self.EMPTY_LABEL:
            return raw_val
        if raw_val == self.ALL_LABEL:
            checked = self._selected_values is None
        else:
            checked = self._selected_values is not None and raw_val in self._selected_values
        return f"[{'✓' if checked else ' '}] {raw_val}"

    def set_selected_values(self, selected: set[str] | None):
        real_set = set(self._real_values())
        if selected is None:
            self._selected_values = None
        else:
            valid = {v for v in selected if v in real_set} if real_set else set(selected)
            if not valid or (real_set and len(valid) >= len(real_set)):
                self._selected_values = None
            else:
                self._selected_values = valid
        summary = self._format_selection_text()
        self.set_display_text(summary)
        self._refresh_popup_items()

    def get_selected_values(self) -> set[str] | None:
        return None if self._selected_values is None else set(self._selected_values)

    def _update_popup_count_label(self):
        if self._selected_values is None:
            self._popup_count_var.set("Todas selecionadas")
        elif len(self._selected_values) == 1:
            self._popup_count_var.set("1 unidade selecionada")
        else:
            self._popup_count_var.set(f"{len(self._selected_values)} unidades selecionadas")

    def _refresh_popup_items(self):
        if self._listbox is None or not self._listbox.winfo_exists():
            return
        yview = self._listbox.yview()
        cur = self._listbox.curselection()
        raw_items = list(self._displayed_raw_items)
        self._listbox.delete(0, "end")
        for raw_val in raw_items:
            self._listbox.insert("end", self._format_listbox_item(raw_val))
        if cur and 0 <= cur[0] < self._listbox.size():
            self._listbox.selection_set(cur[0])
            self._listbox.activate(cur[0])
        if yview:
            self._listbox.yview_moveto(yview[0])
        self._update_popup_count_label()

    def _toggle_raw_value(self, raw_val: str):
        self._toggled_in_popup = True
        if raw_val == self.ALL_LABEL:
            self._selected_values = None
        else:
            real_all = set(self._real_values())
            if self._selected_values is None:
                nxt = {raw_val}
            elif raw_val in self._selected_values:
                nxt = set(self._selected_values) - {raw_val}
            else:
                nxt = set(self._selected_values) | {raw_val}

            if not nxt or (real_all and nxt >= real_all):
                self._selected_values = None
            else:
                self._selected_values = nxt

        summary = self._format_selection_text()
        self._last_valid_value = summary
        self._refresh_popup_items()
        if self.on_select:
            self.on_select(summary)

    def _clear_multi_selection(self):
        self._toggled_in_popup = True
        self._selected_values = None
        summary = self._format_selection_text()
        self._last_valid_value = summary
        self._refresh_popup_items()
        if self.on_select:
            self.on_select(summary)

    def _finish_multi_popup(self, fire_callback: bool = False):
        self._hide_popup()
        if self.multi_select:
            summary = self._format_selection_text()
            self._last_valid_value = summary
            self.var.set(summary)
            if fire_callback and self.on_select:
                self.on_select(summary)

    def set_state(self, state: str):
        mapped = "disabled" if state == "disabled" else "normal"
        self._state = mapped
        self.entry.configure(state=mapped)
        self.btn_arrow.configure(state=mapped)
        if mapped == "disabled":
            self._hide_popup()

    def set_display_text(self, text: str):
        if self.multi_select:
            if text == self.ALL_LABEL:
                self._selected_values = None
            elif text in self._all_values:
                self._selected_values = {text}
        self._last_valid_value = text
        self.var.set(text)

    def filter_options(self, query: str) -> list[str]:
        q = _normalize_search_text(query)
        if not q:
            return list(self._all_values)
        return [v for v in self._all_values if q in _normalize_search_text(v)]

    def _on_focus_in(self, _event):
        if self._state == "disabled":
            return
        self.after_idle(self._select_all_text)

    def _on_entry_click(self, _event):
        if self._state == "disabled":
            return
        txt = self.var.get()
        if txt == "(Todas as unidades)" or (txt.startswith("(") and txt.endswith("selecionadas)")):
            self.after_idle(self._select_all_text)

    def _select_all_text(self):
        try:
            self.entry.select_range(0, "end")
            self.entry.icursor("end")
        except tk.TclError:
            pass

    def _on_arrow_click(self):
        if self._state == "disabled" or not self._all_values:
            return
        if self._popup is not None and self._popup.winfo_exists():
            self._hide_popup()
            return
        self.entry.focus_set()
        self._show_popup(list(self._all_values), highlight_value=self.var.get())

    def _on_key_release(self, event):
        if self._state == "disabled":
            return
        if event.keysym in (
            "Up", "Down", "Left", "Right", "Home", "End",
            "Return", "KP_Enter", "Escape", "Tab",
            "Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R",
        ):
            return
        matches = self.filter_options(self.var.get())
        self._show_popup(matches, highlight_first=True)

    def _on_key_down(self, _event):
        if self._state == "disabled" or not self._all_values:
            return "break"
        if self._popup is None or not self._popup.winfo_exists():
            matches = self.filter_options(self.var.get())
            self._show_popup(matches, highlight_first=True)
            return "break"
        if self._listbox and self._listbox.size() > 0:
            cur = self._listbox.curselection()
            nxt = 0 if not cur else min(cur[0] + 1, self._listbox.size() - 1)
            self._listbox.selection_clear(0, "end")
            self._listbox.selection_set(nxt)
            self._listbox.activate(nxt)
            self._listbox.see(nxt)
        return "break"

    def _on_key_up(self, _event):
        if self._state == "disabled" or self._popup is None or not self._popup.winfo_exists():
            return "break"
        if self._listbox and self._listbox.size() > 0:
            cur = self._listbox.curselection()
            prv = 0 if not cur else max(cur[0] - 1, 0)
            self._listbox.selection_clear(0, "end")
            self._listbox.selection_set(prv)
            self._listbox.activate(prv)
            self._listbox.see(prv)
        return "break"

    def _on_return(self, _event):
        if self._state == "disabled":
            return "break"
        popup_open = self._popup is not None and self._popup.winfo_exists() and self._listbox is not None
        if self.multi_select and popup_open and self._toggled_in_popup:
            self._finish_multi_popup()
            return "break"

        if popup_open:
            sel = self._listbox.curselection()
            if sel and sel[0] < len(self._displayed_raw_items):
                val = self._displayed_raw_items[sel[0]]
                if val != self.EMPTY_LABEL:
                    self._commit_value(val)
                    return "break"

        typed = self.var.get().strip()
        if not typed and self._all_values:
            self._commit_value(self._all_values[0])
            return "break"

        q_norm = _normalize_search_text(typed)
        for v in self._all_values:
            if _normalize_search_text(v) == q_norm:
                self._commit_value(v)
                return "break"

        if self.multi_select and typed == self._format_selection_text():
            self._hide_popup()
            return "break"

        matches = self.filter_options(typed)
        if matches:
            self._commit_value(matches[0])
        else:
            self._cancel_edit()
        return "break"

    def _cancel_edit(self):
        self._hide_popup()
        self.var.set(self._format_selection_text() if self.multi_select else self._last_valid_value)

    def _on_focus_out(self, _event):
        self.after(120, self._check_focus_and_close)

    def _is_descendant_of_popup(self, widget) -> bool:
        if widget is None or self._popup is None:
            return False
        cur = widget
        while cur is not None:
            if cur == self._popup:
                return True
            cur = getattr(cur, "master", None)
        return False

    def _check_focus_and_close(self):
        try:
            top = self.winfo_toplevel()
            focused = top.focus_get()
        except Exception:
            focused = None

        if focused in (self.entry, self.btn_arrow) or self._is_descendant_of_popup(focused):
            return

        self.commit_pending()

    def commit_pending(self):
        popup_was_open = self._popup is not None and self._popup.winfo_exists()
        if self.multi_select and popup_was_open and self._toggled_in_popup:
            self._finish_multi_popup()
            return

        self._hide_popup()
        if self._state == "disabled":
            return

        typed = self.var.get().strip()
        if typed == self._last_valid_value:
            return
        if not typed and self._all_values:
            self._commit_value(self._all_values[0])
            return

        q_norm = _normalize_search_text(typed)
        for v in self._all_values:
            if _normalize_search_text(v) == q_norm:
                if v != self._last_valid_value:
                    self._commit_value(v)
                else:
                    self.var.set(v)
                return

        # Se deixou texto parcial sem selecionar, restaura o último valor válido
        self.var.set(self._format_selection_text() if self.multi_select else self._last_valid_value)

    def _commit_value(self, value: str):
        self._hide_popup()
        if self.multi_select:
            if value == self.ALL_LABEL:
                self._selected_values = None
            else:
                self._selected_values = {value}
            display = self._format_selection_text()
        else:
            display = value
        self._last_valid_value = display
        self.var.set(display)
        try:
            self.entry.selection_clear()
            self.entry.icursor("end")
        except tk.TclError:
            pass
        if self.on_select:
            self.on_select(display)

    def _on_top_configure(self, event):
        if getattr(self, "_is_showing_popup", False):
            return
        top = self.winfo_toplevel()
        if event.widget == top and self._popup is not None and self._popup.winfo_exists():
            self._hide_popup()

    def _show_popup(self, items: list[str], highlight_first: bool = False, highlight_value: str = ""):
        self._is_showing_popup = True
        try:
            display_raw = items if items else [self.EMPTY_LABEL]
            self._displayed_raw_items = list(display_raw)

            if self._popup is None or not self._popup.winfo_exists():
                self._toggled_in_popup = False
                self._popup = tk.Toplevel(self)
                self._popup.wm_overrideredirect(True)
                self._popup.configure(bg="#94A3B8", padx=1, pady=1)

                outer = tk.Frame(self._popup, bg="#FFFFFF")
                outer.pack(fill="both", expand=True)

                list_frame = tk.Frame(outer, bg="#FFFFFF")
                list_frame.pack(fill="both", expand=True)

                self._listbox = tk.Listbox(
                    list_frame,
                    bg="#FFFFFF",
                    fg="#1F2937",
                    selectbackground="#1E3A5F",
                    selectforeground="#FFFFFF",
                    activestyle="none",
                    relief="flat",
                    bd=0,
                    highlightthickness=0,
                    font=("Segoe UI", 9),
                    exportselection=False,
                )
                self._scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self._listbox.yview)
                self._listbox.configure(yscrollcommand=self._scrollbar.set)

                self._listbox.pack(side="left", fill="both", expand=True)
                self._scrollbar.pack(side="right", fill="y")

                self._listbox.bind("<Button-1>", self._on_listbox_click)
                self._listbox.bind("<Motion>", self._on_listbox_hover)

                if self.multi_select:
                    footer = tk.Frame(outer, bg="#F8FAFC", padx=6, pady=4)
                    footer.pack(fill="x", side="bottom")
                    tk.Frame(outer, bg="#E2E8F0", height=1).pack(fill="x", side="bottom")

                    self._update_popup_count_label()
                    tk.Label(
                        footer,
                        textvariable=self._popup_count_var,
                        bg="#F8FAFC",
                        fg="#475569",
                        font=("Segoe UI", 8),
                    ).pack(side="left")

                    ttk.Button(
                        footer,
                        text="Concluir",
                        style="Success.TButton",
                        command=lambda: self._finish_multi_popup(),
                    ).pack(side="right", padx=(4, 0))
                    ttk.Button(
                        footer,
                        text="Limpar",
                        style="Secondary.TButton",
                        command=self._clear_multi_selection,
                    ).pack(side="right")

                if not self._bound_top:
                    top = self.winfo_toplevel()
                    top.bind("<Button-1>", self._on_top_click, add="+")
                    top.bind("<Configure>", self._on_top_configure, add="+")
                    self._bound_top = True

            self._listbox.delete(0, "end")
            for item in display_raw:
                self._listbox.insert("end", self._format_listbox_item(item))

            if self.multi_select:
                self._update_popup_count_label()

            row_count = min(10, max(1, len(display_raw)))
            self._listbox.configure(height=row_count)

            self.update_idletasks()
            x = self.winfo_rootx()
            y = self.winfo_rooty() + self.winfo_height()
            w = max(self.winfo_width(), 300 if self.multi_select else 260)
            extra_h = 38 if self.multi_select else 6
            h = row_count * 20 + extra_h
            if self._popup is not None and self._popup.winfo_exists():
                self._popup.geometry(f"{w}x{h}+{x}+{y}")
                self._popup.deiconify()
                self._popup.lift()

            if highlight_value and highlight_value in display_raw:
                idx = display_raw.index(highlight_value)
                self._listbox.selection_set(idx)
                self._listbox.activate(idx)
                self._listbox.see(idx)
            elif highlight_first and items:
                self._listbox.selection_set(0)
                self._listbox.activate(0)
                self._listbox.see(0)
        finally:
            self._is_showing_popup = False

    def _on_listbox_hover(self, event):
        if not self._listbox:
            return
        idx = self._listbox.nearest(event.y)
        if 0 <= idx < len(self._displayed_raw_items):
            val = self._displayed_raw_items[idx]
            if val != self.EMPTY_LABEL:
                self._listbox.selection_clear(0, "end")
                self._listbox.selection_set(idx)

    def _on_listbox_click(self, event):
        if not self._listbox:
            return "break"
        idx = self._listbox.nearest(event.y)
        bbox = self._listbox.bbox(idx)
        if not bbox or idx >= len(self._displayed_raw_items):
            return "break"
        val = self._displayed_raw_items[idx]
        if val != self.EMPTY_LABEL:
            if self.multi_select:
                self._toggle_raw_value(val)
                try:
                    self.entry.focus_set()
                except Exception:
                    pass
            else:
                self._commit_value(val)
        return "break"

    def _on_top_click(self, event):
        if self._popup is None or not self._popup.winfo_exists():
            return
        xr, yr = event.x_root, event.y_root
        if self._point_inside(self, xr, yr) or self._point_inside(self._popup, xr, yr):
            return
        if self.multi_select:
            self._finish_multi_popup()
        else:
            self._hide_popup()

    @staticmethod
    def _point_inside(widget, x_root: int, y_root: int) -> bool:
        try:
            wx = widget.winfo_rootx()
            wy = widget.winfo_rooty()
            ww = widget.winfo_width()
            wh = widget.winfo_height()
            return wx <= x_root <= wx + ww and wy <= y_root <= wy + wh
        except Exception:
            return False

    def _hide_popup(self):
        if self._popup is not None:
            try:
                self._popup.destroy()
            except Exception:
                pass
            self._popup = None
            self._listbox = None
            self._scrollbar = None
            self._displayed_raw_items = []
            self._toggled_in_popup = False


class PlanilhasBotApp:
    MAX_PREVIEW_ROWS = 2000
    MAX_VIEWER_ROWS = 2000

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Comparador de Planilhas de Patrimônio")
        self.root.geometry("1220x860")
        self.root.minsize(1020, 720)
        self.root.configure(bg="#F3F6FA")

        # Estado dos dados carregados
        self.file1_path = tk.StringVar()
        self.file2_path = tk.StringVar()
        self.sheet1_var = tk.StringVar()
        self.sheet2_var = tk.StringVar()
        self.col1_var = tk.StringVar()
        self.col2_var = tk.StringVar()
        self.use_fallback1_var = tk.BooleanVar(value=False)
        self.fallback_col1_var = tk.StringVar()
        self.invunidade_filter_var = tk.StringVar(value="(Todas as unidades)")
        self.invunidade_col_name = ""
        self.local2_col_name = ""
        self.table2_pattern_var = tk.StringVar(value=TABLE2_PATTERN_1)
        self.invunidade_counts = []
        self.selected_invunidades = None  # None = todas

        self.headers1 = []
        self.rows1 = []
        self.headers2 = []
        self.rows2 = []

        # Opções de comparação
        self.strip_zeros_var = tk.BooleanVar(value=True)
        self.ignore_punct_var = tk.BooleanVar(value=True)
        self.case_insensitive_var = tk.BooleanVar(value=True)
        self.include_empty_var = tk.BooleanVar(value=True)
        self.include_extra_cols_var = tk.BooleanVar(value=False)

        # Opções de exportação
        self.output_dir_var = tk.StringVar(value=os.getcwd())
        self.output_format_var = tk.StringVar(value="Excel (.xlsx)")
        self.gen_single_xlsx_var = tk.BooleanVar(value=True)
        self.gen_separate_files_var = tk.BooleanVar(value=False)

        self.file_code_var = tk.StringVar()
        self.single_filename_var = tk.StringVar(value="Todas as unidades")
        self.generated_name_preview_var = tk.StringVar(value="Todas as unidades.xlsx")
        self.sep_consolidated_name_var = tk.StringVar(value="Todas as unidades - Terceira Tabela")
        self.sep_duplicates_name_var = tk.StringVar(value="Todas as unidades - Duplicados")
        self.sep_only1_name_var = tk.StringVar(value="Todas as unidades - Apenas Planilha 1")
        self.sep_only2_name_var = tk.StringVar(value="Todas as unidades - Apenas Planilha 2")

        # Estado da interface / resultados
        self.info1_var = tk.StringVar(value="Nenhuma planilha selecionada.")
        self.info2_var = tk.StringVar(value="Nenhuma planilha selecionada.")
        self.status_bar_var = tk.StringVar(value="Pronto. Selecione a Planilha 1 e a Planilha 2 para começar.")

        self.kpi_p1_var = tk.StringVar(value="-")
        self.kpi_p2_var = tk.StringVar(value="-")
        self.kpi_both_var = tk.StringVar(value="-")
        self.kpi_only1_var = tk.StringVar(value="-")
        self.kpi_only2_var = tk.StringVar(value="-")

        self.preview_filter_var = tk.StringVar(value="consolidated")
        self.search_var = tk.StringVar()
        self.preview_count_var = tk.StringVar(value="Nenhum resultado para exibir.")

        self.last_result: ComparisonResult | None = None
        self.last_generated_files: list[str] = []
        self.is_busy = False
        self._sort_col = None
        self._sort_reverse = False

        # Estado da página de Visualização de Resultado
        self.viewer_file_path = tk.StringVar()
        self.viewer_info_var = tk.StringVar(value="Nenhum arquivo de resultado carregado.")
        self.viewer_sheet_var = tk.StringVar()
        self.viewer_filter_var = tk.StringVar(value="all")
        self.viewer_search_var = tk.StringVar()
        self.viewer_count_var = tk.StringVar(value="Nenhum registro para exibir.")

        self.viewer_kpi_p1_var = tk.StringVar(value="-")
        self.viewer_kpi_p2_var = tk.StringVar(value="-")
        self.viewer_kpi_both_var = tk.StringVar(value="-")
        self.viewer_kpi_only1_var = tk.StringVar(value="-")
        self.viewer_kpi_only2_var = tk.StringVar(value="-")
        self.viewer_badges_text_var = tk.StringVar(value="")

        self.viewer_loaded_data: dict | None = None
        self.viewer_sort_col = None
        self.viewer_sort_reverse = False

        self._setup_styles()
        self._build_ui()

    def _setup_styles(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(".", font=("Segoe UI", 9), background="#F3F6FA", foreground="#1F2937")
        style.configure("Card.TFrame", background="#FFFFFF", relief="flat")
        style.configure("CardTitle.TLabel", background="#FFFFFF", foreground="#1E3A5F", font=("Segoe UI", 10, "bold"))
        style.configure("CardText.TLabel", background="#FFFFFF", foreground="#374151", font=("Segoe UI", 9))
        style.configure("CardMuted.TLabel", background="#FFFFFF", foreground="#6B7280", font=("Segoe UI", 8))
        style.configure("TCheckbutton", background="#FFFFFF", foreground="#1F2937", font=("Segoe UI", 9))
        style.configure("TRadiobutton", background="#FFFFFF", foreground="#1F2937", font=("Segoe UI", 9))

        style.configure(
            "Primary.TButton",
            font=("Segoe UI", 9, "bold"),
            background="#1E3A5F",
            foreground="#FFFFFF",
            padding=(12, 6),
            borderwidth=0,
        )
        style.map("Primary.TButton", background=[("active", "#2A5282"), ("disabled", "#9CA3AF")])

        style.configure(
            "Success.TButton",
            font=("Segoe UI", 10, "bold"),
            background="#0F766E",
            foreground="#FFFFFF",
            padding=(16, 8),
            borderwidth=0,
        )
        style.map("Success.TButton", background=[("active", "#115E59"), ("disabled", "#9CA3AF")])

        style.configure(
            "Secondary.TButton",
            font=("Segoe UI", 9),
            background="#E5E7EB",
            foreground="#1F2937",
            padding=(10, 5),
            borderwidth=0,
        )
        style.map("Secondary.TButton", background=[("active", "#D1D5DB"), ("disabled", "#F3F4F6")])

        style.configure(
            "Treeview",
            background="#FFFFFF",
            foreground="#1F2937",
            fieldbackground="#FFFFFF",
            rowheight=24,
            font=("Segoe UI", 9),
        )
        style.configure(
            "Treeview.Heading",
            background="#1E3A5F",
            foreground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            padding=(6, 5),
        )
        style.map("Treeview.Heading", background=[("active", "#2A5282")])

        style.configure("TNotebook", background="#F3F6FA", borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            font=("Segoe UI", 9, "bold"),
            padding=(16, 7),
            background="#D8E0EB",
            foreground="#334155",
            borderwidth=0,
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", "#1E3A5F"), ("active", "#CBD5E1")],
            foreground=[("selected", "#FFFFFF"), ("active", "#1E3A5F")],
        )

    def _make_card(self, parent, title: str):
        outer = tk.Frame(parent, bg="#D8E0EB", padx=1, pady=1)
        inner = tk.Frame(outer, bg="#FFFFFF", padx=12, pady=10)
        inner.pack(fill="both", expand=True)
        if title:
            lbl = tk.Label(inner, text=title, bg="#FFFFFF", fg="#1E3A5F", font=("Segoe UI", 10, "bold"), anchor="w")
            lbl.pack(fill="x", pady=(0, 6))
        return outer, inner

    def _build_ui(self):
        # Header
        header = tk.Frame(self.root, bg="#1E3A5F", padx=18, pady=12)
        header.pack(fill="x")
        tk.Label(
            header,
            text="Comparador de Planilhas de Patrimônio",
            bg="#1E3A5F",
            fg="#FFFFFF",
            font=("Segoe UI", 14, "bold"),
        ).pack(anchor="w")
        tk.Label(
            header,
            text="Encontre itens duplicados entre duas planilhas, identifique os exclusivos de cada tabela e gere a terceira tabela consolidada.",
            bg="#1E3A5F",
            fg="#CBD5E1",
            font=("Segoe UI", 9),
        ).pack(anchor="w", pady=(2, 0))

        # Status Bar geral (fixo no rodapé de toda a aplicação)
        status_bar = tk.Frame(self.root, bg="#E2E8F0", padx=12, pady=4)
        status_bar.pack(fill="x", side="bottom")
        tk.Label(status_bar, textvariable=self.status_bar_var, bg="#E2E8F0", fg="#1F2937", font=("Segoe UI", 8), anchor="w").pack(fill="x")

        # Páginas principais (Abas / Notebook)
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=12, pady=(6, 6))

        self.tab_compare = tk.Frame(self.notebook, bg="#F3F6FA")
        self.tab_viewer = tk.Frame(self.notebook, bg="#F3F6FA")

        self.notebook.add(self.tab_compare, text="  📊 Comparar Planilhas  ")
        self.notebook.add(self.tab_viewer, text="  👁️ Visualizar Resultado  ")

        self._build_compare_tab(self.tab_compare)
        self._build_viewer_tab(self.tab_viewer)

    def _build_compare_tab(self, main):
        # Row 1: Seleção das duas planilhas
        top_row = tk.Frame(main, bg="#F3F6FA")
        top_row.pack(fill="x", pady=(0, 8))
        top_row.columnconfigure(0, weight=1, uniform="cards")
        top_row.columnconfigure(1, weight=1, uniform="cards")

        # Card Planilha 1
        card1_out, card1 = self._make_card(top_row, "1. Primeira Planilha (Ex: Patrimônios GIIG / Foz)")
        card1_out.grid(row=0, column=0, sticky="nsew", padx=(0, 6))

        f1_line = tk.Frame(card1, bg="#FFFFFF")
        f1_line.pack(fill="x", pady=(0, 6))
        self.entry_file1 = ttk.Entry(f1_line, textvariable=self.file1_path, state="readonly")
        self.entry_file1.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(f1_line, text="Selecionar Planilha 1...", style="Primary.TButton", command=lambda: self._browse_input(1)).pack(side="right")

        opts1_line = tk.Frame(card1, bg="#FFFFFF")
        opts1_line.pack(fill="x", pady=(0, 4))
        tk.Label(opts1_line, text="Aba:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 9)).pack(side="left")
        self.combo_sheet1 = ttk.Combobox(opts1_line, textvariable=self.sheet1_var, state="readonly", width=16)
        self.combo_sheet1.pack(side="left", padx=(4, 12))
        self.combo_sheet1.bind("<<ComboboxSelected>>", lambda e: self._reload_sheet(1))

        tk.Label(opts1_line, text="Coluna da Plaqueta:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 9, "bold")).pack(side="left")
        self.combo_col1 = ttk.Combobox(opts1_line, textvariable=self.col1_var, state="readonly", width=22)
        self.combo_col1.pack(side="left", padx=(4, 0), fill="x", expand=True)
        self.combo_col1.bind("<<ComboboxSelected>>", lambda e: self._update_info1_label())

        fb1_line = tk.Frame(card1, bg="#FFFFFF")
        fb1_line.pack(fill="x", pady=(2, 4))
        ttk.Checkbutton(
            fb1_line,
            text="Se vazia/sem match, usar coluna alternativa:",
            variable=self.use_fallback1_var,
            command=self._toggle_fallback1,
        ).pack(side="left")
        self.combo_fb1 = ttk.Combobox(fb1_line, textvariable=self.fallback_col1_var, state="disabled", width=18)
        self.combo_fb1.pack(side="left", padx=(6, 0), fill="x", expand=True)

        inv_line = tk.Frame(card1, bg="#FFFFFF")
        inv_line.pack(fill="x", pady=(2, 4))
        tk.Label(inv_line, text="Filtrar invunidade:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 9, "bold")).pack(side="left")
        self.combo_invunidade = SearchableDropdown(
            inv_line,
            textvariable=self.invunidade_filter_var,
            on_select=lambda _val: self._on_invunidade_combo_selected(),
            width=24,
            multi_select=True,
        )
        self.combo_invunidade.pack(side="left", padx=(6, 4), fill="x", expand=True)
        self.btn_multi_inv = ttk.Button(
            inv_line,
            text="Selecionar...",
            style="Secondary.TButton",
            state="disabled",
            command=self._open_invunidade_selector,
        )
        self.btn_multi_inv.pack(side="right")

        tk.Label(card1, textvariable=self.info1_var, bg="#FFFFFF", fg="#0F766E", font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x")

        # Card Planilha 2
        card2_out, card2 = self._make_card(top_row, "2. Segunda Planilha")
        card2_out.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

        f2_line = tk.Frame(card2, bg="#FFFFFF")
        f2_line.pack(fill="x", pady=(0, 6))
        self.entry_file2 = ttk.Entry(f2_line, textvariable=self.file2_path, state="readonly")
        self.entry_file2.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(f2_line, text="Selecionar Planilha 2...", style="Primary.TButton", command=lambda: self._browse_input(2)).pack(side="right")

        opts2_line = tk.Frame(card2, bg="#FFFFFF")
        opts2_line.pack(fill="x", pady=(0, 4))
        tk.Label(opts2_line, text="Aba:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 9)).pack(side="left")
        self.combo_sheet2 = ttk.Combobox(opts2_line, textvariable=self.sheet2_var, state="readonly", width=16)
        self.combo_sheet2.pack(side="left", padx=(4, 12))
        self.combo_sheet2.bind("<<ComboboxSelected>>", lambda e: self._reload_sheet(2))

        tk.Label(opts2_line, text="Coluna da Plaqueta:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 9, "bold")).pack(side="left")
        self.combo_col2 = ttk.Combobox(opts2_line, textvariable=self.col2_var, state="readonly", width=22)
        self.combo_col2.pack(side="left", padx=(4, 0), fill="x", expand=True)
        self.combo_col2.bind("<<ComboboxSelected>>", lambda e: self._update_info2_label())

        pat_frame = tk.Frame(card2, bg="#FFFFFF")
        pat_frame.pack(fill="x", pady=(2, 3))
        tk.Label(pat_frame, text="Padrão da segunda tabela:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 8, "bold")).pack(anchor="w")
        for p_key in (TABLE2_PATTERN_1, TABLE2_PATTERN_2):
            ttk.Radiobutton(
                pat_frame,
                text=TABLE2_PATTERNS[p_key]["label"],
                value=p_key,
                variable=self.table2_pattern_var,
                command=self._on_table2_pattern_changed,
            ).pack(anchor="w", padx=(6, 0))

        tk.Label(card2, textvariable=self.info2_var, bg="#FFFFFF", fg="#0F766E", font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x")

        # Row 2: Regras & Configuração de Saída
        mid_row = tk.Frame(main, bg="#F3F6FA")
        mid_row.pack(fill="x", pady=(0, 8))
        mid_row.columnconfigure(0, weight=4)
        mid_row.columnconfigure(1, weight=7)

        # Card Regras
        rules_out, rules = self._make_card(mid_row, "3. Opções de Comparação")
        rules_out.grid(row=0, column=0, sticky="nsew", padx=(0, 6))

        ttk.Checkbutton(rules, text="Ignorar zeros à esquerda (ex: 0128012 = 128012)", variable=self.strip_zeros_var).pack(anchor="w", pady=1)
        ttk.Checkbutton(rules, text="Ignorar espaços, pontos e hífens na plaqueta", variable=self.ignore_punct_var).pack(anchor="w", pady=1)
        ttk.Checkbutton(rules, text="Ignorar maiúsculas e minúsculas", variable=self.case_insensitive_var).pack(anchor="w", pady=1)
        ttk.Checkbutton(rules, text="Incluir linhas sem plaqueta na terceira tabela", variable=self.include_empty_var).pack(anchor="w", pady=1)
        ttk.Checkbutton(rules, text="Incluir colunas extras originais na saída", variable=self.include_extra_cols_var).pack(anchor="w", pady=1)

        # Card Exportação / Nomes dos arquivos
        export_out, export = self._make_card(mid_row, "4. Destino e Nomes dos Arquivos Gerados")
        export_out.grid(row=0, column=1, sticky="nsew", padx=(6, 0))

        dir_line = tk.Frame(export, bg="#FFFFFF")
        dir_line.pack(fill="x", pady=(0, 5))
        tk.Label(dir_line, text="Pasta de destino:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 9)).pack(side="left")
        ttk.Entry(dir_line, textvariable=self.output_dir_var).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(dir_line, text="Escolher Pasta...", style="Secondary.TButton", command=self._browse_output_dir).pack(side="left", padx=(0, 8))
        tk.Label(dir_line, text="Formato:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 9)).pack(side="left")
        self.combo_format = ttk.Combobox(
            dir_line,
            textvariable=self.output_format_var,
            state="readonly",
            width=18,
            values=["Excel (.xlsx)", "CSV (.csv)", "Ambos (.xlsx e .csv)"],
        )
        self.combo_format.pack(side="left", padx=(4, 0))
        self.combo_format.bind("<<ComboboxSelected>>", lambda e: self._on_format_change())

        code_line = tk.Frame(export, bg="#FFFFFF")
        code_line.pack(fill="x", pady=(0, 4))
        tk.Label(code_line, text="Código do arquivo:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 9, "bold")).pack(side="left")
        self.ent_file_code = ttk.Entry(code_line, textvariable=self.file_code_var, width=16)
        self.ent_file_code.pack(side="left", padx=(6, 10))
        tk.Label(code_line, text="Arquivo gerado:", bg="#FFFFFF", fg="#6B7280", font=("Segoe UI", 8)).pack(side="left")
        tk.Label(
            code_line,
            textvariable=self.generated_name_preview_var,
            bg="#FFFFFF",
            fg="#0F766E",
            font=("Segoe UI", 9, "bold"),
            anchor="w",
        ).pack(side="left", padx=(4, 0), fill="x", expand=True)

        self.file_code_var.trace_add("write", lambda *_: self._sync_output_filenames())

        single_line = tk.Frame(export, bg="#FFFFFF")
        single_line.pack(fill="x", pady=(0, 4))
        self.chk_single = ttk.Checkbutton(
            single_line,
            text="Gerar arquivo Excel único com todas as abas (nome automático: {código} - {invunidade})",
            variable=self.gen_single_xlsx_var,
        )
        self.chk_single.pack(side="left")

        sep_head = tk.Frame(export, bg="#FFFFFF")
        sep_head.pack(fill="x")
        ttk.Checkbutton(
            sep_head,
            text="Gerar arquivos separados para cada tabela (nomes automáticos ou editáveis):",
            variable=self.gen_separate_files_var,
            command=self._toggle_separate_inputs,
        ).pack(side="left")

        sep_grid = tk.Frame(export, bg="#FFFFFF")
        sep_grid.pack(fill="x", pady=(3, 0))
        sep_grid.columnconfigure(1, weight=1)
        sep_grid.columnconfigure(3, weight=1)

        tk.Label(sep_grid, text="Terceira Tabela:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 8)).grid(row=0, column=0, sticky="w", padx=(18, 4), pady=2)
        self.ent_sep_cons = ttk.Entry(sep_grid, textvariable=self.sep_consolidated_name_var)
        self.ent_sep_cons.grid(row=0, column=1, sticky="ew", padx=(0, 12), pady=2)

        tk.Label(sep_grid, text="Duplicados (Ambas):", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 8)).grid(row=0, column=2, sticky="w", padx=(0, 4), pady=2)
        self.ent_sep_dups = ttk.Entry(sep_grid, textvariable=self.sep_duplicates_name_var)
        self.ent_sep_dups.grid(row=0, column=3, sticky="ew", pady=2)

        tk.Label(sep_grid, text="Apenas Planilha 1:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 8)).grid(row=1, column=0, sticky="w", padx=(18, 4), pady=2)
        self.ent_sep_o1 = ttk.Entry(sep_grid, textvariable=self.sep_only1_name_var)
        self.ent_sep_o1.grid(row=1, column=1, sticky="ew", padx=(0, 12), pady=2)

        tk.Label(sep_grid, text="Apenas Planilha 2:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 8)).grid(row=1, column=2, sticky="w", padx=(0, 4), pady=2)
        self.ent_sep_o2 = ttk.Entry(sep_grid, textvariable=self.sep_only2_name_var)
        self.ent_sep_o2.grid(row=1, column=3, sticky="ew", pady=2)

        self._toggle_separate_inputs()

        # Row 3: Botões de Ação e KPIs
        action_bar = tk.Frame(main, bg="#F3F6FA")
        action_bar.pack(fill="x", pady=(0, 8))

        self.btn_run_save = ttk.Button(
            action_bar,
            text="Comparar e Gerar Planilhas",
            style="Success.TButton",
            command=lambda: self._run_comparison(save_files=True),
        )
        self.btn_run_save.pack(side="left", padx=(0, 8))

        self.btn_preview_only = ttk.Button(
            action_bar,
            text="Apenas Pré-visualizar na Tela",
            style="Primary.TButton",
            command=lambda: self._run_comparison(save_files=False),
        )
        self.btn_preview_only.pack(side="left", padx=(0, 12))

        self.btn_open_folder = ttk.Button(
            action_bar,
            text="Abrir Pasta de Destino",
            style="Secondary.TButton",
            state="disabled",
            command=self._open_output_folder,
        )
        self.btn_open_folder.pack(side="left", padx=(0, 6))

        self.btn_open_file = ttk.Button(
            action_bar,
            text="Abrir Arquivo Gerado",
            style="Secondary.TButton",
            state="disabled",
            command=self._open_first_generated_file,
        )
        self.btn_open_file.pack(side="left", padx=(0, 6))

        self.btn_view_in_tab = ttk.Button(
            action_bar,
            text="Ver Detalhes na Página de Resultado",
            style="Secondary.TButton",
            state="disabled",
            command=self._view_latest_in_tab,
        )
        self.btn_view_in_tab.pack(side="left")

        # KPI Cards
        kpi_row = tk.Frame(main, bg="#F3F6FA")
        kpi_row.pack(fill="x", pady=(0, 8))
        for i in range(5):
            kpi_row.columnconfigure(i, weight=1, uniform="kpi")

        self._create_kpi_card(kpi_row, 0, "Itens na Planilha 1", self.kpi_p1_var, "#FFFFFF", "#1E3A5F", "#6B7280")
        self._create_kpi_card(kpi_row, 1, "Itens na Planilha 2", self.kpi_p2_var, "#FFFFFF", "#1E3A5F", "#6B7280")
        self._create_kpi_card(kpi_row, 2, "Duplicados (Em Ambas)", self.kpi_both_var, "#ECFDF5", "#065F46", "#047857")
        self._create_kpi_card(kpi_row, 3, "Apenas Planilha 1 (Não em P2)", self.kpi_only1_var, "#EFF6FF", "#1E40AF", "#1D4ED8")
        self._create_kpi_card(kpi_row, 4, "Apenas Planilha 2 (Não em P1)", self.kpi_only2_var, "#FFFBEB", "#92400E", "#B45309")

        # Row 4: Pré-visualização dos Resultados
        prev_out, prev = self._make_card(main, "")
        prev_out.pack(fill="both", expand=True)

        prev_top = tk.Frame(prev, bg="#FFFFFF")
        prev_top.pack(fill="x", pady=(0, 6))

        tk.Label(prev_top, text="Visualização da Terceira Tabela:", bg="#FFFFFF", fg="#1E3A5F", font=("Segoe UI", 10, "bold")).pack(side="left", padx=(0, 10))

        filters = [
            ("Todos (Terceira Tabela)", "consolidated"),
            ("Duplicados (Em Ambas)", "duplicates"),
            ("Apenas Planilha 1", "only1"),
            ("Apenas Planilha 2", "only2"),
            ("Sem Plaqueta", "empty"),
        ]
        for text, val in filters:
            ttk.Radiobutton(
                prev_top,
                text=text,
                value=val,
                variable=self.preview_filter_var,
                command=self._on_filter_change,
            ).pack(side="left", padx=(0, 8))

        search_frame = tk.Frame(prev_top, bg="#FFFFFF")
        search_frame.pack(side="right")
        tk.Label(search_frame, text="Buscar:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 9)).pack(side="left")
        ent_search = ttk.Entry(search_frame, textvariable=self.search_var, width=24)
        ent_search.pack(side="left", padx=(4, 4))
        ent_search.bind("<KeyRelease>", lambda e: self._refresh_preview_table())
        ttk.Button(search_frame, text="Limpar", style="Secondary.TButton", command=self._clear_search).pack(side="left")

        # Treeview + Scrollbars
        tree_frame = tk.Frame(prev, bg="#FFFFFF")
        tree_frame.pack(fill="both", expand=True)

        self.tree = ttk.Treeview(tree_frame, show="headings")
        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=lambda *a: (self._hide_cell_selector(self.tree), self.tree.yview(*a)))
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=lambda *a: (self._hide_cell_selector(self.tree), self.tree.xview(*a)))
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)

        # Tags de cor no Treeview
        self.tree.tag_configure("both", background="#ECFDF5", foreground="#065F46")
        self.tree.tag_configure("only1", background="#EFF6FF", foreground="#1E3A5F")
        self.tree.tag_configure("only2", background="#FFFBEB", foreground="#92400E")
        self.tree.tag_configure("empty", background="#F3F4F6", foreground="#4B5563")
        self.tree.tag_configure("not_found_red", background="#FFC7CE", foreground="#9C0006")
        self.tree.tag_configure("dataflex_yellow", background="#FFEB9C", foreground="#9C6500")

        self._setup_tree_copy_features(self.tree)

        prev_bottom = tk.Frame(prev, bg="#FFFFFF")
        prev_bottom.pack(fill="x", pady=(4, 0))

        tk.Label(
            prev_bottom,
            textvariable=self.preview_count_var,
            bg="#FFFFFF",
            fg="#6B7280",
            font=("Segoe UI", 8),
            anchor="w",
        ).pack(side="left", fill="x", expand=True)

        self.btn_copy_cell = ttk.Button(
            prev_bottom,
            text="📋 Copiar Célula",
            style="Secondary.TButton",
            command=lambda: self._copy_tree_cell(self.tree),
        )
        self.btn_copy_cell.pack(side="right", padx=(4, 0))

        self.btn_copy_row = ttk.Button(
            prev_bottom,
            text="📋 Copiar Linha",
            style="Secondary.TButton",
            command=lambda: self._copy_tree_row(self.tree),
        )
        self.btn_copy_row.pack(side="right")

    def _build_viewer_tab(self, tab):
        container = tk.Frame(tab, bg="#F3F6FA", padx=12, pady=8)
        container.pack(fill="both", expand=True)

        # 1. Card Seleção do Arquivo Resultado
        top_out, top_card = self._make_card(container, "1. Carregar Arquivo Resultado (Planilha Gerada)")
        top_out.pack(fill="x", pady=(0, 8))

        f_line = tk.Frame(top_card, bg="#FFFFFF")
        f_line.pack(fill="x", pady=(0, 6))

        self.entry_viewer_file = ttk.Entry(f_line, textvariable=self.viewer_file_path, state="readonly")
        self.entry_viewer_file.pack(side="left", fill="x", expand=True, padx=(0, 8))

        ttk.Button(
            f_line,
            text="Selecionar Arquivo Resultado...",
            style="Primary.TButton",
            command=self._browse_viewer_file,
        ).pack(side="left", padx=(0, 6))

        ttk.Button(
            f_line,
            text="Recarregar",
            style="Secondary.TButton",
            command=self._reload_viewer_file,
        ).pack(side="left", padx=(0, 6))

        ttk.Button(
            f_line,
            text="Abrir no Excel",
            style="Secondary.TButton",
            command=self._open_viewer_file_external,
        ).pack(side="left")

        tk.Label(
            top_card,
            textvariable=self.viewer_info_var,
            bg="#FFFFFF",
            fg="#0F766E",
            font=("Segoe UI", 9, "bold"),
            anchor="w",
        ).pack(fill="x")

        # 2. KPI Cards do Resultado Carregado
        kpi_row = tk.Frame(container, bg="#F3F6FA")
        kpi_row.pack(fill="x", pady=(0, 6))
        for i in range(5):
            kpi_row.columnconfigure(i, weight=1, uniform="vkpi")

        self._create_kpi_card(kpi_row, 0, "Itens na Planilha 1", self.viewer_kpi_p1_var, "#FFFFFF", "#1E3A5F", "#6B7280")
        self._create_kpi_card(kpi_row, 1, "Itens na Planilha 2", self.viewer_kpi_p2_var, "#FFFFFF", "#1E3A5F", "#6B7280")
        self._create_kpi_card(kpi_row, 2, "Duplicados (Em Ambas)", self.viewer_kpi_both_var, "#ECFDF5", "#065F46", "#047857")
        self._create_kpi_card(kpi_row, 3, "Apenas Planilha 1 (Não em P2)", self.viewer_kpi_only1_var, "#EFF6FF", "#1E40AF", "#1D4ED8")
        self._create_kpi_card(kpi_row, 4, "Apenas Planilha 2 (Não em P1)", self.viewer_kpi_only2_var, "#FFFBEB", "#92400E", "#B45309")

        # Faixa com badges extras (Localizado / Dataflex / Resumo)
        self.viewer_badge_frame = tk.Frame(container, bg="#F3F6FA")
        self.viewer_badge_frame.pack(fill="x", pady=(0, 8))
        self.viewer_badge_label = tk.Label(
            self.viewer_badge_frame,
            textvariable=self.viewer_badges_text_var,
            bg="#F3F6FA",
            fg="#1E3A5F",
            font=("Segoe UI", 9, "bold"),
            anchor="w",
        )
        self.viewer_badge_label.pack(side="left", fill="x", expand=True)

        # 3. Card Tabela Detalhada com Abas, Filtros, Busca e Treeview
        tbl_out, tbl_card = self._make_card(container, "")
        tbl_out.pack(fill="both", expand=True)

        ctrl_top = tk.Frame(tbl_card, bg="#FFFFFF")
        ctrl_top.pack(fill="x", pady=(0, 6))

        tk.Label(ctrl_top, text="Aba / Tabela:", bg="#FFFFFF", fg="#1E3A5F", font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 4))
        self.combo_viewer_sheets = ttk.Combobox(ctrl_top, textvariable=self.viewer_sheet_var, state="readonly", width=26)
        self.combo_viewer_sheets.pack(side="left", padx=(0, 10))
        self.combo_viewer_sheets.bind("<<ComboboxSelected>>", lambda e: self._on_viewer_sheet_change())

        tk.Label(ctrl_top, text="Situação:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 9, "bold")).pack(side="left", padx=(4, 4))
        viewer_filters = [
            ("Todos", "all"),
            ("Duplicados", "duplicates"),
            ("Apenas P1", "only1"),
            ("Apenas P2", "only2"),
            ("Sem Plaqueta", "empty"),
            ("Não Encontrado (Vermelho)", "red_only"),
            ("Dataflex (Amarelo)", "yellow_only"),
        ]
        for f_text, f_val in viewer_filters:
            ttk.Radiobutton(
                ctrl_top,
                text=f_text,
                value=f_val,
                variable=self.viewer_filter_var,
                command=self._on_viewer_filter_change,
            ).pack(side="left", padx=(0, 6))

        search_box = tk.Frame(ctrl_top, bg="#FFFFFF")
        search_box.pack(side="right")
        tk.Label(search_box, text="Buscar:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 9)).pack(side="left")
        ent_v_search = ttk.Entry(search_box, textvariable=self.viewer_search_var, width=22)
        ent_v_search.pack(side="left", padx=(4, 4))
        ent_v_search.bind("<KeyRelease>", lambda e: self._refresh_viewer_table())
        ttk.Button(search_box, text="Limpar", style="Secondary.TButton", command=self._clear_viewer_search).pack(side="left")

        # Treeview + Scrollbars
        vtree_frame = tk.Frame(tbl_card, bg="#FFFFFF")
        vtree_frame.pack(fill="both", expand=True)

        self.viewer_tree = ttk.Treeview(vtree_frame, show="headings")
        v_vsb = ttk.Scrollbar(vtree_frame, orient="vertical", command=lambda *a: (self._hide_cell_selector(self.viewer_tree), self.viewer_tree.yview(*a)))
        v_hsb = ttk.Scrollbar(vtree_frame, orient="horizontal", command=lambda *a: (self._hide_cell_selector(self.viewer_tree), self.viewer_tree.xview(*a)))
        self.viewer_tree.configure(yscrollcommand=v_vsb.set, xscrollcommand=v_hsb.set)

        self.viewer_tree.grid(row=0, column=0, sticky="nsew")
        v_vsb.grid(row=0, column=1, sticky="ns")
        v_hsb.grid(row=1, column=0, sticky="ew")
        vtree_frame.rowconfigure(0, weight=1)
        vtree_frame.columnconfigure(0, weight=1)

        # Tags de cor no Treeview do Viewer (iguais à pré-visualização)
        self.viewer_tree.tag_configure("both", background="#ECFDF5", foreground="#065F46")
        self.viewer_tree.tag_configure("only1", background="#EFF6FF", foreground="#1E3A5F")
        self.viewer_tree.tag_configure("only2", background="#FFFBEB", foreground="#92400E")
        self.viewer_tree.tag_configure("empty", background="#F3F4F6", foreground="#4B5563")
        self.viewer_tree.tag_configure("not_found_red", background="#FFC7CE", foreground="#9C0006")
        self.viewer_tree.tag_configure("dataflex_yellow", background="#FFEB9C", foreground="#9C6500")

        self._setup_tree_copy_features(self.viewer_tree)

        v_bottom = tk.Frame(tbl_card, bg="#FFFFFF")
        v_bottom.pack(fill="x", pady=(4, 0))

        tk.Label(
            v_bottom,
            textvariable=self.viewer_count_var,
            bg="#FFFFFF",
            fg="#6B7280",
            font=("Segoe UI", 8),
            anchor="w",
        ).pack(side="left", fill="x", expand=True)

        self.btn_v_copy_cell = ttk.Button(
            v_bottom,
            text="📋 Copiar Célula",
            style="Secondary.TButton",
            command=lambda: self._copy_tree_cell(self.viewer_tree),
        )
        self.btn_v_copy_cell.pack(side="right", padx=(4, 0))

        self.btn_v_copy_row = ttk.Button(
            v_bottom,
            text="📋 Copiar Linha",
            style="Secondary.TButton",
            command=lambda: self._copy_tree_row(self.viewer_tree),
        )
        self.btn_v_copy_row.pack(side="right")

    def _create_kpi_card(self, parent, col_idx: int, title: str, var: tk.StringVar, bg: str, num_fg: str, title_fg: str):
        border = tk.Frame(parent, bg="#D8E0EB", padx=1, pady=1)
        padx = (0, 6) if col_idx < 4 else (0, 0)
        border.grid(row=0, column=col_idx, sticky="nsew", padx=padx)
        box = tk.Frame(border, bg=bg, padx=10, pady=7)
        box.pack(fill="both", expand=True)
        tk.Label(box, text=title, bg=bg, fg=title_fg, font=("Segoe UI", 8, "bold"), anchor="w").pack(fill="x")
        tk.Label(box, textvariable=var, bg=bg, fg=num_fg, font=("Segoe UI", 14, "bold"), anchor="w").pack(fill="x", pady=(2, 0))

    def _toggle_fallback1(self):
        if self.use_fallback1_var.get() and self.headers1:
            self.combo_fb1.configure(state="readonly")
        else:
            self.combo_fb1.configure(state="disabled")

    def _toggle_separate_inputs(self):
        fmt = self.output_format_var.get()
        force_separate = "CSV" in fmt
        enabled = self.gen_separate_files_var.get() or force_separate
        state = "normal" if enabled else "disabled"
        for ent in (self.ent_sep_cons, self.ent_sep_dups, self.ent_sep_o1, self.ent_sep_o2):
            ent.configure(state=state)

    def _on_format_change(self):
        fmt = self.output_format_var.get()
        if fmt == "CSV (.csv)":
            self.gen_separate_files_var.set(True)
            self.chk_single.configure(state="disabled")
        else:
            self.chk_single.configure(state="normal")
        self._toggle_separate_inputs()
        self._sync_output_filenames()

    def _sync_output_filenames(self):
        code = self.file_code_var.get()
        fmt = self.output_format_var.get()

        if self.selected_invunidades and len(self.selected_invunidades) > 1:
            ordered = sorted(self.selected_invunidades, key=lambda s: s.lower())
            sample_bases = [build_base_filename(code, {u}) for u in ordered[:2]]
            suffix = ".csv" if fmt == "CSV (.csv)" else ".xlsx"
            sample_str = ", ".join(f"{b}{suffix}" for b in sample_bases)
            extra = " ..." if len(ordered) > 2 else ""
            self.single_filename_var.set(f"{sample_bases[0]} (+{len(ordered) - 1} relatórios separados)")
            self.generated_name_preview_var.set(
                f"{len(ordered)} relatórios separados: {sample_str}{extra}"
            )
            pattern_base = build_base_filename(code, {ordered[0]})
            self.sep_consolidated_name_var.set(f"{pattern_base} - Terceira Tabela")
            self.sep_duplicates_name_var.set(f"{pattern_base} - Duplicados")
            self.sep_only1_name_var.set(f"{pattern_base} - Apenas Planilha 1")
            self.sep_only2_name_var.set(f"{pattern_base} - Apenas Planilha 2")
            return

        base = build_base_filename(code, self.selected_invunidades)
        self.single_filename_var.set(base)
        if fmt == "CSV (.csv)":
            self.generated_name_preview_var.set(f"{base} - Terceira Tabela.csv (+4 arquivos)")
        elif fmt == "Ambos (.xlsx e .csv)":
            self.generated_name_preview_var.set(f"{base}.xlsx (+ arquivos .csv)")
        else:
            self.generated_name_preview_var.set(f"{base}.xlsx")

        self.sep_consolidated_name_var.set(f"{base} - Terceira Tabela")
        self.sep_duplicates_name_var.set(f"{base} - Duplicados")
        self.sep_only1_name_var.set(f"{base} - Apenas Planilha 1")
        self.sep_only2_name_var.set(f"{base} - Apenas Planilha 2")

    def _browse_input(self, table_num: int):
        path = filedialog.askopenfilename(
            title=f"Selecionar Planilha {table_num}",
            filetypes=[
                ("Planilhas Excel e CSV", "*.xlsx *.csv *.xls *.txt"),
                ("Arquivos Excel (.xlsx)", "*.xlsx"),
                ("Arquivos CSV (.csv)", "*.csv"),
                ("Excel Legado (.xls)", "*.xls"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if not path:
            return

        if table_num == 1:
            self.file1_path.set(path)
            # Atualiza pasta de destino automaticamente na primeira seleção
            self.output_dir_var.set(os.path.dirname(path))
        else:
            self.file2_path.set(path)
            if not self.file1_path.get():
                self.output_dir_var.set(os.path.dirname(path))

        self._load_spreadsheet_async(table_num, path, sheet_name=None)

    def _reload_sheet(self, table_num: int):
        path = self.file1_path.get() if table_num == 1 else self.file2_path.get()
        sheet = self.sheet1_var.get() if table_num == 1 else self.sheet2_var.get()
        if path and sheet:
            self._load_spreadsheet_async(table_num, path, sheet_name=sheet)

    @staticmethod
    def choose_default_sheet(table_num: int, sheets: list, requested_sheet: str | None) -> str:
        if requested_sheet and requested_sheet in sheets:
            return requested_sheet
        if table_num == 2:
            target_norm = _normalize_search_text(DEFAULT_SHEET2_NAME)
            for s in sheets:
                if _normalize_search_text(s) == target_norm:
                    return s
        return sheets[0]

    def _load_spreadsheet_async(self, table_num: int, path: str, sheet_name: str | None):
        self._set_busy(True, f"Carregando Planilha {table_num}...")

        def worker():
            try:
                sheets = SpreadsheetIO.get_sheets(path)
                chosen_sheet = self.choose_default_sheet(table_num, sheets, sheet_name)
                headers, rows, active_sheet = SpreadsheetIO.read_table(path, chosen_sheet)
                self.root.after(0, lambda: self._on_loaded(table_num, sheets, active_sheet, headers, rows))
            except Exception as exc:
                self.root.after(0, lambda err=str(exc): self._on_load_error(table_num, err))

        threading.Thread(target=worker, daemon=True).start()

    def _on_loaded(self, table_num: int, sheets: list, active_sheet: str, headers: list, rows: list):
        if table_num == 1:
            self._set_busy(False, f"Planilha 1 carregada com sucesso ({len(rows)} linhas).")
            self.headers1 = headers
            self.rows1 = rows
            self.combo_sheet1.configure(values=sheets)
            self.sheet1_var.set(active_sheet)
            self.combo_col1.configure(values=headers)
            best1 = detect_best_column(headers, ["plaquetasgiig", "plaqueta", "patrimonio", "tombamento"])
            self.col1_var.set(best1)

            self.combo_fb1.configure(values=headers)
            other_headers = [h for h in headers if h != best1]
            alt_candidates = ["plaqueta", "plaquetasgiig", "patrimonio", "tombamento"]
            auto_fb = detect_best_column(other_headers, alt_candidates, fallback_to_first=False) if other_headers else ""
            if auto_fb:
                self.fallback_col1_var.set(auto_fb)
                self.use_fallback1_var.set(True)
            else:
                fb1 = detect_best_column(other_headers or headers, ["plaqueta", "idbem", "plaquetasgiig"])
                self.fallback_col1_var.set(fb1)
                self.use_fallback1_var.set(False)
            self._toggle_fallback1()

            inv_col = find_column_ci(headers, "invunidade")
            self.invunidade_col_name = inv_col
            self.selected_invunidades = None
            if inv_col:
                self.invunidade_counts = get_unique_column_values(headers, rows, inv_col)
                combo_vals = ["(Todas as unidades)"] + [val for val, _ in self.invunidade_counts]
                self.combo_invunidade.configure(values=combo_vals, state="normal")
                self.combo_invunidade.set_selected_values(None)
                self.btn_multi_inv.configure(state="normal")
            else:
                self.invunidade_counts = []
                self.combo_invunidade.configure(values=[], state="disabled")
                self.combo_invunidade.set_selected_values(None)
                self.combo_invunidade.set_display_text("(Coluna 'invunidade' não encontrada)")
                self.btn_multi_inv.configure(state="disabled")

            self._update_info1_label()
            self._update_info2_label()
            self._sync_output_filenames()
        else:
            self._set_busy(False, "Planilha 2 carregada com sucesso.")
            self.headers2 = headers
            self.rows2 = rows
            self.combo_sheet2.configure(values=sheets)
            self.sheet2_var.set(active_sheet)
            self.combo_col2.configure(values=headers)
            detected = detect_table2_pattern(headers)
            if detected:
                self.table2_pattern_var.set(detected)
            self._on_table2_pattern_changed()

    def _on_table2_pattern_changed(self):
        if not self.headers2:
            return
        pattern = self.table2_pattern_var.get()
        spec = TABLE2_PATTERNS.get(pattern, TABLE2_PATTERNS[TABLE2_PATTERN_1])
        best2 = detect_best_column(self.headers2, spec["plaqueta_candidates"])
        self.col2_var.set(best2)
        self.local2_col_name = find_column_ci(self.headers2, "Local")
        self._update_info2_label()

    def _on_load_error(self, table_num: int, error_msg: str):
        self._set_busy(False, f"Erro ao ler Planilha {table_num}.")
        if table_num == 1:
            self.info1_var.set("Erro ao carregar arquivo.")
        else:
            self.info2_var.set("Erro ao carregar arquivo.")
        messagebox.showerror("Erro ao ler planilha", f"Não foi possível carregar a Planilha {table_num}:\n\n{error_msg}")

    def _update_info1_label(self):
        if not self.rows1:
            return
        total = len(self.rows1)
        cols = len(self.headers1)
        key = self.col1_var.get()
        if self.invunidade_col_name and self.selected_invunidades is not None:
            filtered = count_filtered_rows(
                self.headers1, self.rows1, self.invunidade_col_name, self.selected_invunidades
            )
            self.info1_var.set(
                f"Carregado: {total} linhas | Filtrado (invunidade): {filtered} linhas | Chave: '{key}'"
            )
        else:
            self.info1_var.set(f"Carregado: {total} linhas | {cols} colunas | Chave sugerida: '{key}'")

    def _get_p2_local_filter_values(self) -> set[str] | None:
        """Retorna os valores de Local a filtrar na Planilha 2 com base nas invunidades ativas."""
        if not self.local2_col_name:
            return None
        if self.invunidade_col_name and self.selected_invunidades is not None:
            return set(self.selected_invunidades)
        if self.invunidade_col_name and self.invunidade_counts:
            return {u for u, _ in self.invunidade_counts}
        return None

    def _update_info2_label(self):
        if not self.rows2:
            return
        key = self.col2_var.get()
        sheet = self.sheet2_var.get()
        pattern = self.table2_pattern_var.get()
        ok, missing = validate_table2_pattern(self.headers2, pattern)
        warn_hint = f" | Aviso faltam: {', '.join(missing)}" if not ok else ""
        loc_col = find_column_ci(self.headers2, "Localizado")
        loc_hint = " | Coluna 'Localizado' detectada" if loc_col else ""

        target_locals = self._get_p2_local_filter_values()
        if self.local2_col_name and target_locals is not None:
            matched = count_filtered_rows(
                self.headers2, self.rows2, self.local2_col_name, target_locals
            )
            self.info2_var.set(
                f"Itens com match ({self.local2_col_name}): {matched} linhas | Aba: '{sheet}' | Chave: '{key}'{loc_hint}{warn_hint}"
            )
        elif self.local2_col_name:
            self.info2_var.set(
                f"Aba: '{sheet}' | Chave: '{key}' | Aguardando Planilha 1 para match de '{self.local2_col_name}'{loc_hint}{warn_hint}"
            )
        else:
            self.info2_var.set(
                f"Coluna 'Local' não encontrada (sem filtro P2) | Aba: '{sheet}' | Chave: '{key}'{loc_hint}{warn_hint}"
            )

    def _on_invunidade_combo_selected(self):
        if not self.invunidade_col_name:
            self.selected_invunidades = None
        else:
            sel = self.combo_invunidade.get_selected_values()
            if self.combo_invunidade._popup is None or not self.combo_invunidade._popup.winfo_exists():
                val = self.invunidade_filter_var.get().strip()
                if val == "(Todas as unidades)" or not val:
                    sel = None
                    self.combo_invunidade.set_selected_values(None)
                elif sel is None and not (val.startswith("(") and val.endswith("selecionadas)")):
                    if val in self.combo_invunidade._real_values():
                        sel = {val}
                        self.combo_invunidade.set_selected_values(sel)
            self.selected_invunidades = sel
        self._update_info1_label()
        self._update_info2_label()
        self._sync_output_filenames()

    def _open_invunidade_selector(self):
        if not self.invunidade_col_name or not self.invunidade_counts:
            return

        dlg = tk.Toplevel(self.root)
        dlg.title("Selecionar unidades (invunidade — Planilha 1)")
        dlg.geometry("460x520")
        dlg.minsize(380, 400)
        dlg.configure(bg="#F3F6FA")
        dlg.transient(self.root)
        dlg.grab_set()

        top = tk.Frame(dlg, bg="#FFFFFF", padx=12, pady=10)
        top.pack(fill="x")
        tk.Label(
            top,
            text="Marque uma ou mais unidades (invunidade) da Planilha 1:",
            bg="#FFFFFF",
            fg="#1E3A5F",
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w", pady=(0, 6))

        search_var = tk.StringVar()
        search_row = tk.Frame(top, bg="#FFFFFF")
        search_row.pack(fill="x")
        tk.Label(search_row, text="Buscar:", bg="#FFFFFF", fg="#374151", font=("Segoe UI", 9)).pack(side="left")
        ent_s = ttk.Entry(search_row, textvariable=search_var)
        ent_s.pack(side="left", fill="x", expand=True, padx=(6, 0))
        ent_s.focus_set()

        # Checkbutton states for all units
        all_names = [u for u, _ in self.invunidade_counts]
        initial_all = self.selected_invunidades is None
        check_vars = {
            u: tk.BooleanVar(value=(initial_all or (u in self.selected_invunidades)))
            for u in all_names
        }

        btn_row = tk.Frame(dlg, bg="#F3F6FA", padx=12, pady=6)
        btn_row.pack(fill="x")

        # Scrollable checklist area
        list_wrap = tk.Frame(dlg, bg="#D8E0EB", padx=1, pady=1)
        list_wrap.pack(fill="both", expand=True, padx=12, pady=(0, 8))
        canvas = tk.Canvas(list_wrap, bg="#FFFFFF", highlightthickness=0)
        vsb = ttk.Scrollbar(list_wrap, orient="vertical", command=canvas.yview)
        inner = tk.Frame(canvas, bg="#FFFFFF", padx=8, pady=6)

        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas_win = canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=vsb.set)
        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(canvas_win, width=e.width))

        canvas.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        canvas.bind("<Enter>", lambda e: canvas.bind_all("<MouseWheel>", _on_mousewheel))
        canvas.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))

        visible_units = []

        def render_checks(*_):
            for w in inner.winfo_children():
                w.destroy()
            q = _normalize_search_text(search_var.get())
            visible_units.clear()
            for unit_name, cnt in self.invunidade_counts:
                if q and q not in _normalize_search_text(unit_name):
                    continue
                visible_units.append(unit_name)
                ttk.Checkbutton(
                    inner,
                    text=f"{unit_name} ({cnt})",
                    variable=check_vars[unit_name],
                ).pack(anchor="w", pady=1, fill="x")

        def select_visible():
            for u in visible_units:
                check_vars[u].set(True)

        def deselect_all():
            for u in all_names:
                check_vars[u].set(False)

        ttk.Button(btn_row, text="Marcar Visíveis", style="Secondary.TButton", command=select_visible).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="Desmarcar Todas", style="Secondary.TButton", command=deselect_all).pack(side="left")

        search_var.trace_add("write", render_checks)
        render_checks()

        footer = tk.Frame(dlg, bg="#F3F6FA", padx=12, pady=10)
        footer.pack(fill="x")

        def apply_selection():
            chosen = {u for u, var in check_vars.items() if var.get()}
            if not chosen:
                messagebox.showwarning("Atenção", "Selecione pelo menos uma unidade (ou clique em Cancelar).", parent=dlg)
                return
            if len(chosen) == len(all_names):
                self.selected_invunidades = None
                self.combo_invunidade.set_selected_values(None)
            else:
                self.selected_invunidades = chosen
                self.combo_invunidade.set_selected_values(chosen)
            self._update_info1_label()
            self._update_info2_label()
            self._sync_output_filenames()
            dlg.unbind_all("<MouseWheel>")
            dlg.destroy()

        def close_dlg():
            dlg.unbind_all("<MouseWheel>")
            dlg.destroy()

        dlg.protocol("WM_DELETE_WINDOW", close_dlg)
        ttk.Button(footer, text="Aplicar Filtro", style="Success.TButton", command=apply_selection).pack(side="right", padx=(6, 0))
        ttk.Button(footer, text="Cancelar", style="Secondary.TButton", command=close_dlg).pack(side="right")

    def _browse_output_dir(self):
        chosen = filedialog.askdirectory(title="Selecionar pasta para salvar os arquivos gerados")
        if chosen:
            self.output_dir_var.set(chosen)

    def _set_busy(self, busy: bool, status_text: str):
        self.is_busy = busy
        self.status_bar_var.set(status_text)
        state = "disabled" if busy else "normal"
        self.btn_run_save.configure(state=state)
        self.btn_preview_only.configure(state=state)
        if hasattr(self, "btn_view_in_tab"):
            if busy:
                self.btn_view_in_tab.configure(state="disabled")
            else:
                self.btn_view_in_tab.configure(state="normal" if self.last_generated_files else "disabled")
        self.root.configure(cursor="watch" if busy else "")

    def _run_comparison(self, save_files: bool):
        self.combo_invunidade.commit_pending()
        if not self.headers1 or not self.rows1:
            messagebox.showwarning("Atenção", "Selecione e carregue a Primeira Planilha antes de comparar.")
            return
        if not self.headers2 or not self.rows2:
            messagebox.showwarning("Atenção", "Selecione e carregue a Segunda Planilha antes de comparar.")
            return

        col1 = self.col1_var.get()
        col2 = self.col2_var.get()
        if not col1 or col1 not in self.headers1:
            messagebox.showwarning("Atenção", "Selecione a coluna da plaqueta na Primeira Planilha.")
            return
        if not col2 or col2 not in self.headers2:
            messagebox.showwarning("Atenção", "Selecione a coluna da plaqueta na Segunda Planilha.")
            return

        out_dir = self.output_dir_var.get().strip()
        if save_files:
            if not out_dir:
                messagebox.showwarning("Atenção", "Escolha a pasta de destino para salvar os arquivos.")
                return
            if not os.path.isdir(out_dir):
                try:
                    os.makedirs(out_dir, exist_ok=True)
                except Exception as exc:
                    messagebox.showerror("Erro", f"Não foi possível criar a pasta de destino:\n{exc}")
                    return

            fmt = self.output_format_var.get()
            want_xlsx = fmt in ("Excel (.xlsx)", "Ambos (.xlsx e .csv)")
            want_csv = fmt in ("CSV (.csv)", "Ambos (.xlsx e .csv)")
            if want_xlsx and not self.gen_single_xlsx_var.get() and not self.gen_separate_files_var.get() and not want_csv:
                messagebox.showwarning("Atenção", "Marque pelo menos uma opção de arquivo de saída (único ou separados).")
                return

        fb_col1 = self.fallback_col1_var.get() if self.use_fallback1_var.get() else ""
        file1_name = os.path.basename(self.file1_path.get())
        file2_name = os.path.basename(self.file2_path.get())
        active_filter_values = set(self.selected_invunidades) if self.selected_invunidades is not None else None
        p2_locals = self._get_p2_local_filter_values()
        filter2_col = self.local2_col_name if (p2_locals is not None and self.local2_col_name) else ""
        filter2_values = set(p2_locals) if filter2_col else None
        base_filename = build_base_filename(self.file_code_var.get(), self.selected_invunidades)

        opts = {
            "col1": col1,
            "col2": col2,
            "fb_col1": fb_col1,
            "file1_name": file1_name,
            "file2_name": file2_name,
            "sheet1_name": self.sheet1_var.get(),
            "sheet2_name": self.sheet2_var.get(),
            "file_code": self.file_code_var.get(),
            "strip_leading_zeros": self.strip_zeros_var.get(),
            "ignore_punctuation_spaces": self.ignore_punct_var.get(),
            "case_insensitive": self.case_insensitive_var.get(),
            "include_empty_in_consolidated": self.include_empty_var.get(),
            "include_extra_columns": self.include_extra_cols_var.get(),
            "filter1_col": self.invunidade_col_name,
            "filter1_values": active_filter_values,
            "filter2_col": filter2_col,
            "filter2_values": filter2_values,
            "local2_col_name": self.local2_col_name,
            "table2_pattern": self.table2_pattern_var.get(),
            "fmt": self.output_format_var.get(),
            "gen_single": self.gen_single_xlsx_var.get(),
            "gen_sep": self.gen_separate_files_var.get(),
            "single_name": base_filename,
            "sep_cons": sanitize_filename(self.sep_consolidated_name_var.get(), f"{base_filename} - Terceira Tabela"),
            "sep_dups": sanitize_filename(self.sep_duplicates_name_var.get(), f"{base_filename} - Duplicados"),
            "sep_o1": sanitize_filename(self.sep_only1_name_var.get(), f"{base_filename} - Apenas Planilha 1"),
            "sep_o2": sanitize_filename(self.sep_only2_name_var.get(), f"{base_filename} - Apenas Planilha 2"),
            "out_dir": out_dir,
        }

        self._set_busy(True, "Comparando planilhas e gerando resultados...")

        def worker():
            try:
                display_res, generated_paths, report_count = self._execute_comparison_plan(opts, save_files)
                self.root.after(0, lambda: self._on_compare_success(display_res, generated_paths, save_files, report_count))
            except Exception as exc:
                self.root.after(0, lambda err=str(exc): self._on_compare_error(err))

        threading.Thread(target=worker, daemon=True).start()

    @staticmethod
    def _build_combined_result(results: list[ComparisonResult]) -> ComparisonResult:
        """Agrega múltiplos resultados por invunidade para pré-visualização e KPIs na tela."""
        first = results[0]
        combined = ComparisonResult()
        combined.file1_name = first.file1_name
        combined.file2_name = first.file2_name
        combined.sheet1_name = first.sheet1_name
        combined.sheet2_name = first.sheet2_name
        combined.col1_name = first.col1_name
        combined.col2_name = first.col2_name
        combined.fallback_col1_name = first.fallback_col1_name
        combined.timestamp = first.timestamp
        combined.headers1 = list(first.headers1)
        combined.headers2 = list(first.headers2)
        combined.total_rows_1 = sum(r.total_rows_1 for r in results)
        combined.total_rows_2 = sum(r.total_rows_2 for r in results)
        combined.total_rows_1_unfiltered = first.total_rows_1_unfiltered
        combined.total_rows_2_unfiltered = first.total_rows_2_unfiltered
        combined.filter1_summary = ", ".join(r.filter1_summary for r in results)
        combined.filter2_summary = ", ".join(r.filter2_summary for r in results)
        combined.empty_plaqueta_1 = sum(r.empty_plaqueta_1 for r in results)
        combined.empty_plaqueta_2 = sum(r.empty_plaqueta_2 for r in results)
        combined.unique_plaquetas_1 = sum(r.unique_plaquetas_1 for r in results)
        combined.unique_plaquetas_2 = sum(r.unique_plaquetas_2 for r in results)
        combined.unique_matched = sum(r.unique_matched for r in results)
        combined.unique_only_1 = sum(r.unique_only_1 for r in results)
        combined.unique_only_2 = sum(r.unique_only_2 for r in results)
        combined.internal_dups_1 = sum(r.internal_dups_1 for r in results)
        combined.internal_dups_2 = sum(r.internal_dups_2 for r in results)
        combined.count_duplicates_rows = sum(r.count_duplicates_rows for r in results)
        combined.count_only_1_rows = sum(r.count_only_1_rows for r in results)
        combined.count_only_2_rows = sum(r.count_only_2_rows for r in results)
        combined.count_empty_rows = sum(r.count_empty_rows for r in results)
        combined.count_consolidated_rows = sum(r.count_consolidated_rows for r in results)
        combined.has_localizado = first.has_localizado
        combined.localizado_col_name = first.localizado_col_name
        combined.localizado_sim_count = sum(r.localizado_sim_count for r in results)
        combined.localizado_nao_count = sum(r.localizado_nao_count for r in results)

        def merge_tables(attr: str, red_attr: str, yellow_attr: str) -> tuple[list[list], set[int], set[int]]:
            first_rows = getattr(first, attr)
            if not first_rows:
                return [], set(), set()
            merged = [first_rows[0]]
            merged_red = set()
            merged_yellow = set()
            for r in results:
                rows = getattr(r, attr)
                if len(rows) > 1:
                    offset = len(merged) - 1
                    for red_idx in getattr(r, red_attr):
                        merged_red.add(red_idx + offset)
                    for yel_idx in getattr(r, yellow_attr):
                        merged_yellow.add(yel_idx + offset)
                    merged.extend(rows[1:])
            return merged, merged_red, merged_yellow

        combined.consolidated_rows, combined.consolidated_red_rows, combined.consolidated_yellow_rows = merge_tables(
            "consolidated_rows", "consolidated_red_rows", "consolidated_yellow_rows"
        )
        combined.duplicates_rows, combined.duplicates_red_rows, combined.duplicates_yellow_rows = merge_tables(
            "duplicates_rows", "duplicates_red_rows", "duplicates_yellow_rows"
        )
        combined.only_1_rows, combined.only_1_red_rows, combined.only_1_yellow_rows = merge_tables(
            "only_1_rows", "only_1_red_rows", "only_1_yellow_rows"
        )
        combined.only_2_rows, combined.only_2_red_rows, combined.only_2_yellow_rows = merge_tables(
            "only_2_rows", "only_2_red_rows", "only_2_yellow_rows"
        )
        combined.empty_rows, combined.empty_red_rows, combined.empty_yellow_rows = merge_tables(
            "empty_rows", "empty_red_rows", "empty_yellow_rows"
        )
        combined.summary_rows = first.summary_rows
        return combined

    def _execute_comparison_plan(self, opts: dict, save_files: bool) -> tuple[ComparisonResult, list[str], int]:
        selected = opts.get("filter1_values")
        multi_units = (
            sorted(selected, key=lambda s: s.lower())
            if (selected is not None and len(selected) > 1 and opts.get("filter1_col"))
            else None
        )

        def run_single(f1_vals, f2_col, f2_vals) -> ComparisonResult:
            return compare_tables(
                headers1=self.headers1,
                rows1=self.rows1,
                col1_name=opts["col1"],
                headers2=self.headers2,
                rows2=self.rows2,
                col2_name=opts["col2"],
                file1_name=opts["file1_name"],
                file2_name=opts["file2_name"],
                sheet1_name=opts["sheet1_name"],
                sheet2_name=opts["sheet2_name"],
                fallback_col1_name=opts["fb_col1"],
                strip_leading_zeros=opts["strip_leading_zeros"],
                ignore_punctuation_spaces=opts["ignore_punctuation_spaces"],
                case_insensitive=opts["case_insensitive"],
                include_empty_in_consolidated=opts["include_empty_in_consolidated"],
                include_extra_columns=opts["include_extra_columns"],
                filter1_col=opts["filter1_col"],
                filter1_values=f1_vals,
                filter2_col=f2_col,
                filter2_values=f2_vals,
                table2_pattern=opts["table2_pattern"],
            )

        generated_paths: list[str] = []
        if multi_units:
            per_unit_results: list[ComparisonResult] = []
            local2_col = opts.get("local2_col_name") or ""
            for unit in multi_units:
                f2_col = local2_col if local2_col else ""
                f2_vals = {unit} if f2_col else None
                u_res = run_single({unit}, f2_col, f2_vals)
                per_unit_results.append(u_res)
                if save_files:
                    u_base = build_base_filename(opts.get("file_code", ""), {unit})
                    u_opts = dict(opts)
                    u_opts["single_name"] = u_base
                    u_opts["sep_cons"] = f"{u_base} - Terceira Tabela"
                    u_opts["sep_dups"] = f"{u_base} - Duplicados"
                    u_opts["sep_o1"] = f"{u_base} - Apenas Planilha 1"
                    u_opts["sep_o2"] = f"{u_base} - Apenas Planilha 2"
                    generated_paths.extend(self._save_outputs(u_res, u_opts))
            return self._build_combined_result(per_unit_results), generated_paths, len(multi_units)

        result = run_single(opts["filter1_values"], opts["filter2_col"], opts["filter2_values"])
        if save_files:
            generated_paths = self._save_outputs(result, opts)
        return result, generated_paths, 1

    def _save_outputs(self, res: ComparisonResult, opts: dict) -> list:
        out_dir = opts["out_dir"]
        fmt = opts["fmt"]
        want_xlsx = fmt in ("Excel (.xlsx)", "Ambos (.xlsx e .csv)")
        want_csv = fmt in ("CSV (.csv)", "Ambos (.xlsx e .csv)")
        saved = []

        if want_xlsx and opts["gen_single"]:
            path = os.path.join(out_dir, f"{opts['single_name']}.xlsx")
            specs = build_single_workbook_specs(res)
            SpreadsheetIO.write_xlsx(path, specs)
            saved.append(path)

        if want_xlsx and opts["gen_sep"]:
            sep_items = [
                (opts["sep_cons"], "Terceira Tabela", res.consolidated_rows, make_status_style_fn(res.consolidated_red_rows, res.consolidated_yellow_rows)),
                (opts["sep_dups"], "Duplicados", res.duplicates_rows, make_status_style_fn(res.duplicates_red_rows, res.duplicates_yellow_rows)),
                (opts["sep_o1"], "Apenas Planilha 1", res.only_1_rows, make_status_style_fn(res.only_1_red_rows, res.only_1_yellow_rows)),
                (opts["sep_o2"], "Apenas Planilha 2", res.only_2_rows, make_status_style_fn(res.only_2_red_rows, res.only_2_yellow_rows)),
            ]
            for fname, sname, rows, sfn in sep_items:
                path = os.path.join(out_dir, f"{fname}.xlsx")
                SpreadsheetIO.write_xlsx(path, [{"name": sname, "rows": rows, "style_fn": sfn}])
                saved.append(path)

        if want_csv:
            csv_items = [
                (opts["sep_cons"], res.consolidated_rows),
                (opts["sep_dups"], res.duplicates_rows),
                (opts["sep_o1"], res.only_1_rows),
                (opts["sep_o2"], res.only_2_rows),
                (f"{opts['sep_cons']}_Resumo", res.summary_rows),
            ]
            for fname, rows in csv_items:
                path = os.path.join(out_dir, f"{fname}.csv")
                SpreadsheetIO.write_csv(path, rows)
                saved.append(path)

        return saved

    def _on_compare_success(self, res: ComparisonResult, generated_paths: list, saved: bool, report_count: int = 1):
        self.last_result = res
        self._sort_col = None
        self._sort_reverse = False
        self.kpi_p1_var.set(str(res.total_rows_1))
        self.kpi_p2_var.set(str(res.total_rows_2))
        self.kpi_both_var.set(str(res.unique_matched))
        self.kpi_only1_var.set(str(res.unique_only_1))
        self.kpi_only2_var.set(str(res.unique_only_2))

        self._refresh_preview_table()

        if saved and generated_paths:
            self.last_generated_files = generated_paths
            self.btn_open_folder.configure(state="normal")
            self.btn_open_file.configure(state="normal")
            if hasattr(self, "btn_view_in_tab"):
                self.btn_view_in_tab.configure(state="normal")
            if report_count > 1:
                status_msg = f"Comparação concluída! {report_count} relatórios separados ({len(generated_paths)} arquivo(s)) gerados."
                header_msg = f"Comparação concluída e {report_count} relatórios separados gerados (um por invunidade)!"
            else:
                status_msg = f"Comparação concluída! {len(generated_paths)} arquivo(s) gerado(s) com sucesso."
                header_msg = "Comparação concluída e planilhas geradas!"
            self._set_busy(False, status_msg)
            files_list = "\n".join(f"• {os.path.basename(p)}" for p in generated_paths)
            loc_info = (
                f"\n- Localizado = Sim: {res.localizado_sim_count} | Localizado = Não: {res.localizado_nao_count}"
                if res.has_localizado
                else ""
            )
            messagebox.showinfo(
                "Sucesso!",
                f"{header_msg}\n\n"
                f"Resumo:\n"
                f"- Duplicados entre as duas tabelas: {res.unique_matched} plaquetas ({res.count_duplicates_rows} linhas)\n"
                f"- Exclusivos da Planilha 1 (não constam na P2): {res.unique_only_1} plaquetas ({res.count_only_1_rows} linhas)\n"
                f"- Exclusivos da Planilha 2 (não constam na P1): {res.unique_only_2} plaquetas ({res.count_only_2_rows} linhas)"
                f"{loc_info}\n\n"
                f"Arquivos salvos em:\n{self.output_dir_var.get()}\n\n{files_list}",
            )
        else:
            self._set_busy(False, "Pré-visualização pronta. Clique em 'Comparar e Gerar Planilhas' para salvar em arquivo.")

    def _on_compare_error(self, err_msg: str):
        self._set_busy(False, "Erro durante a comparação.")
        messagebox.showerror("Erro", f"Ocorreu um erro ao processar os arquivos:\n\n{err_msg}")

    def _clear_search(self):
        self.search_var.set("")
        self._refresh_preview_table()

    def _on_filter_change(self):
        self._sort_col = None
        self._sort_reverse = False
        self._refresh_preview_table()

    def _sort_preview_by_col(self, col_idx: int | None):
        if col_idx is None:
            self._sort_col = None
            self._sort_reverse = False
        elif self._sort_col == col_idx:
            self._sort_reverse = not self._sort_reverse
        else:
            self._sort_col = col_idx
            self._sort_reverse = False
        self._refresh_preview_table()

    def _refresh_preview_table(self):
        self._hide_cell_selector(self.tree)
        self.tree.delete(*self.tree.get_children())
        if not self.last_result:
            self.preview_count_var.set("Nenhum resultado para exibir.")
            return

        mode = self.preview_filter_var.get()
        if mode == "consolidated":
            table = self.last_result.consolidated_rows
            red_rows = self.last_result.consolidated_red_rows
            yellow_rows = self.last_result.consolidated_yellow_rows
        elif mode == "duplicates":
            table = self.last_result.duplicates_rows
            red_rows = self.last_result.duplicates_red_rows
            yellow_rows = self.last_result.duplicates_yellow_rows
        elif mode == "only1":
            table = self.last_result.only_1_rows
            red_rows = self.last_result.only_1_red_rows
            yellow_rows = self.last_result.only_1_yellow_rows
        elif mode == "only2":
            table = self.last_result.only_2_rows
            red_rows = self.last_result.only_2_red_rows
            yellow_rows = self.last_result.only_2_yellow_rows
        else:
            table = self.last_result.empty_rows
            red_rows = self.last_result.empty_red_rows
            yellow_rows = self.last_result.empty_yellow_rows

        if not table:
            self.preview_count_var.set("Sem linhas.")
            return

        headers = table[0]
        indexed_data = list(enumerate(table[1:], start=1))

        query = self.search_var.get().strip().lower()
        if query:
            filtered = [(idx, r) for idx, r in indexed_data if any(query in str(c).lower() for c in r)]
        else:
            filtered = indexed_data

        if self._sort_col is not None and 0 <= self._sort_col < len(headers):
            def sort_key(item):
                r = item[1]
                val = str(r[self._sort_col] if self._sort_col < len(r) else "").strip()
                if val.isdigit():
                    return (0, int(val), val)
                return (1, 0, val.lower())

            filtered.sort(key=sort_key, reverse=self._sort_reverse)

        # Configurar colunas da Treeview: Coluna 'Nº' à esquerda + colunas de dados
        all_col_ids = ["c_row_num"] + [f"c_{i}" for i in range(len(headers))]
        self.tree["columns"] = all_col_ids
        total_filtered = len(filtered)
        display_rows = filtered[: self.MAX_PREVIEW_ROWS]

        self.tree.heading("c_row_num", text="Nº", anchor="center", command=lambda: self._sort_preview_by_col(None))
        self.tree.column("c_row_num", width=55, minwidth=45, stretch=False, anchor="center")

        sample_for_width = [r for _, r in display_rows[:30]]
        for i, h in enumerate(headers):
            cid = f"c_{i}"
            arrow = " ▲" if (self._sort_col == i and not self._sort_reverse) else (" ▼" if self._sort_col == i else "")
            self.tree.heading(cid, text=f"{h}{arrow}", anchor="w", command=lambda idx=i: self._sort_preview_by_col(idx))
            max_chars = len(str(h))
            for r in sample_for_width:
                if i < len(r):
                    max_chars = max(max_chars, len(str(r[i])))
            width = max(105, min(280, max_chars * 8 + 22))
            self.tree.column(cid, width=width, minwidth=80, stretch=False, anchor="w")

        loc_col_idx = headers.index("Localizado") if (self.last_result.has_localizado and "Localizado" in headers) else None
        for disp_idx, (orig_idx, row) in enumerate(display_rows, start=1):
            origin_val = str(row[0]) if row else ""
            sit_val = str(row[1]) if len(row) > 1 else ""
            loc_val = str(row[loc_col_idx]) if (loc_col_idx is not None and loc_col_idx < len(row)) else ""
            if loc_val == "Não" or orig_idx in red_rows:
                tag = "not_found_red"
            elif orig_idx in yellow_rows:
                tag = "dataflex_yellow"
            elif "Sem Plaqueta" in sit_val:
                tag = "empty"
            elif origin_val == ORIGIN_BOTH:
                tag = "both"
            elif origin_val == ORIGIN_1:
                tag = "only1"
            elif origin_val == ORIGIN_2:
                tag = "only2"
            else:
                tag = ""
            self.tree.insert("", "end", values=[disp_idx] + list(row), tags=(tag,) if tag else ())

        if total_filtered > self.MAX_PREVIEW_ROWS:
            self.preview_count_var.set(
                f"Exibindo {self.MAX_PREVIEW_ROWS} de {total_filtered} registros na tela (todos os {total_filtered} serão salvos no arquivo)."
            )
        else:
            self.preview_count_var.set(f"Exibindo {total_filtered} registro(s).")

    def _open_output_folder(self):
        out_dir = self.output_dir_var.get()
        if out_dir and os.path.isdir(out_dir):
            os.startfile(out_dir)

    def _open_first_generated_file(self):
        if self.last_generated_files and os.path.exists(self.last_generated_files[0]):
            os.startfile(self.last_generated_files[0])

    # -------------------------------------------------------------
    # Métodos de Cópia e Seleção (Célula e Linha) para Tabelas
    # -------------------------------------------------------------
    def _setup_tree_copy_features(self, tree: ttk.Treeview):
        tree.bind("<Button-1>", lambda e: self._on_tree_click(e, tree), add="+")
        tree.bind("<Double-Button-1>", lambda e: self._on_tree_double_click(e, tree))
        tree.bind("<Button-3>", lambda e: self._show_tree_context_menu(e, tree))
        tree.bind("<Button-2>", lambda e: self._show_tree_context_menu(e, tree))
        tree.bind("<Control-Button-1>", lambda e: self._show_tree_context_menu(e, tree))
        tree.bind("<Control-c>", lambda e: self._on_tree_ctrl_c(e, tree, with_shift=False))
        tree.bind("<Control-C>", lambda e: self._on_tree_ctrl_c(e, tree, with_shift=True))
        tree.bind("<Control-Shift-c>", lambda e: self._on_tree_ctrl_c(e, tree, with_shift=True))
        tree.bind("<Control-Shift-C>", lambda e: self._on_tree_ctrl_c(e, tree, with_shift=True))
        tree.bind("<MouseWheel>", lambda e: self._hide_cell_selector(tree), add="+")

    def _get_cell_selector(self, tree: ttk.Treeview) -> tk.Label:
        if not hasattr(tree, "_cell_selector_lbl"):
            tree._cell_selector_lbl = tk.Label(
                tree,
                bg="#E8F5E9",
                fg="#107C41",
                font=("Segoe UI", 9, "bold"),
                relief="solid",
                bd=2,
                anchor="w",
                padx=4,
            )
            tree._cell_selector_lbl.bind("<Button-1>", lambda e: self._on_cell_selector_click(tree))
            tree._cell_selector_lbl.bind("<Button-3>", lambda e: self._show_tree_context_menu(e, tree))
        return tree._cell_selector_lbl

    def _hide_cell_selector(self, tree: ttk.Treeview):
        if hasattr(tree, "_cell_selector_lbl"):
            try:
                tree._cell_selector_lbl.place_forget()
            except Exception:
                pass
        tree._selected_cell = None
        tree._copy_target = "row"

    def _show_cell_selector(self, tree: ttk.Treeview, item_id: str, col_id: str, cell_text: str):
        lbl = self._get_cell_selector(tree)
        bbox = tree.bbox(item_id, col_id)
        if bbox and len(bbox) == 4 and bbox[2] > 0 and bbox[3] > 0:
            x, y, w, h = bbox
            lbl.configure(text=str(cell_text))
            lbl.place(x=x, y=y, width=w, height=h)
            lbl.lift()
        else:
            lbl.place_forget()

    def _on_cell_selector_click(self, tree: ttk.Treeview):
        tree._copy_target = "cell"

    def _on_tree_click(self, event, tree: ttk.Treeview):
        # 1 clique: seleciona automaticamente a linha inteira para copiar
        self._hide_cell_selector(tree)
        item_id = tree.identify_row(event.y)
        col_id = tree.identify_column(event.x)
        if item_id:
            tree.selection_set(item_id)
            tree.focus(item_id)
            col_idx = 0
            if col_id and col_id.startswith("#"):
                try:
                    col_idx = int(col_id.replace("#", "")) - 1
                except ValueError:
                    col_idx = 0
            tree._last_cell = (item_id, max(0, col_idx))
            tree._copy_target = "row"

            vals = tree.item(item_id, "values")
            row_num = vals[0] if vals else ""
            num_str = f" {row_num}" if row_num else ""
            self.status_bar_var.set(f"Linha{num_str} selecionada para copiar (pressione Ctrl+C para copiar a linha).")

    def _on_tree_double_click(self, event, tree: ttk.Treeview):
        # 2 cliques: seleciona somente a célula que o usuário está clicando
        item_id = tree.identify_row(event.y)
        col_id = tree.identify_column(event.x)
        if not item_id or not col_id:
            return "break"

        col_idx = 0
        if col_id.startswith("#"):
            try:
                col_idx = int(col_id.replace("#", "")) - 1
            except ValueError:
                col_idx = 0

        values = tree.item(item_id, "values")
        if not values:
            return "break"

        cell_val = str(values[col_idx]) if 0 <= col_idx < len(values) else ""

        col_name = ""
        try:
            col_name = tree.heading(col_id, "text").replace(" ▲", "").replace(" ▼", "").strip()
        except Exception:
            pass

        tree._selected_cell = (item_id, col_idx)
        tree._last_cell = (item_id, col_idx)
        tree._copy_target = "cell"

        # Destaque visual tipo Excel da célula ativa
        self._show_cell_selector(tree, item_id, col_id, cell_val)

        # Copia automaticamente para a área de transferência
        col_info = f" [{col_name}]" if col_name else ""
        preview = cell_val if len(cell_val) <= 30 else cell_val[:27] + "..."
        self._copy_to_clipboard(cell_val, f"Célula{col_info} selecionada e copiada: '{preview}'")
        return "break"

    def _on_tree_ctrl_c(self, event, tree: ttk.Treeview, with_shift: bool = False):
        if with_shift or getattr(tree, "_copy_target", "row") == "cell":
            self._copy_tree_cell(tree)
        else:
            self._copy_tree_row(tree)
        return "break"

    def _show_tree_context_menu(self, event, tree: ttk.Treeview):
        item_id = tree.identify_row(event.y)
        col_id = tree.identify_column(event.x)
        if not item_id:
            return

        tree.selection_set(item_id)
        tree.focus(item_id)

        col_idx = 0
        if col_id and col_id.startswith("#"):
            try:
                col_idx = int(col_id.replace("#", "")) - 1
            except ValueError:
                col_idx = 0
        tree._last_cell = (item_id, max(0, col_idx))

        values = tree.item(item_id, "values")
        if not values:
            return

        cell_val = str(values[col_idx]) if 0 <= col_idx < len(values) else ""
        col_name = ""
        try:
            col_name = tree.heading(col_id, "text").replace(" ▲", "").replace(" ▼", "").strip()
        except Exception:
            pass

        menu = tk.Menu(self.root, tearoff=0)

        preview = cell_val if len(cell_val) <= 25 else cell_val[:22] + "..."
        if col_name:
            cell_lbl = f"Copiar Célula [{col_name}]: \"{preview}\"" if preview else f"Copiar Célula [{col_name}]"
        else:
            cell_lbl = f"Copiar Célula: \"{preview}\"" if preview else "Copiar Célula"

        menu.add_command(
            label=f"📋 {cell_lbl}",
            command=lambda: self._copy_tree_cell(tree, item_id, col_idx),
        )
        menu.add_command(
            label="📋 Copiar Linha Inteira (Tabulado)",
            command=lambda: self._copy_tree_row(tree, item_id, with_headers=False),
        )
        menu.add_command(
            label="📋 Copiar Linha com Cabeçalhos",
            command=lambda: self._copy_tree_row(tree, item_id, with_headers=True),
        )
        menu.add_separator()
        menu.add_command(
            label="📋 Copiar Todas as Linhas Visíveis",
            command=lambda: self._copy_all_tree_rows(tree),
        )

        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _copy_to_clipboard(self, text: str, msg: str = ""):
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(text)
            self.root.update()
            if msg:
                self.status_bar_var.set(msg)
        except Exception as exc:
            self.status_bar_var.set(f"Erro ao copiar para a área de transferência: {exc}")

    def _copy_tree_cell(self, tree: ttk.Treeview, item_id: str = None, col_idx: int = None):
        if not item_id:
            sel_cell = getattr(tree, "_selected_cell", None)
            if sel_cell:
                item_id, col_idx = sel_cell
            else:
                sel = tree.selection()
                if not sel:
                    messagebox.showinfo("Aviso", "Selecione uma linha ou célula na tabela primeiro.")
                    return
                item_id = sel[0]

        values = tree.item(item_id, "values")
        if not values:
            return

        if col_idx is None:
            last = getattr(tree, "_last_cell", None)
            if last and last[0] == item_id:
                col_idx = last[1]
            else:
                col_idx = 1 if len(values) > 1 else 0

        val = str(values[col_idx]) if (col_idx is not None and 0 <= col_idx < len(values)) else ""

        col_name = ""
        col_ids = tree["columns"]
        if col_idx is not None and 0 <= col_idx < len(col_ids):
            try:
                col_name = tree.heading(col_ids[col_idx], "text").replace(" ▲", "").replace(" ▼", "").strip()
            except Exception:
                pass

        header_info = f" [{col_name}]" if col_name else ""
        preview = val if len(val) <= 30 else val[:27] + "..."
        self._copy_to_clipboard(val, f"Célula{header_info} copiada: '{preview}'")

    def _copy_tree_row(self, tree: ttk.Treeview, item_id: str = None, with_headers: bool = False):
        if not item_id:
            sel = tree.selection()
            if not sel:
                messagebox.showinfo("Aviso", "Selecione uma linha na tabela primeiro.")
                return
            item_id = sel[0]

        values = tree.item(item_id, "values")
        if not values:
            return

        col_ids = tree["columns"]
        has_row_num = bool(col_ids and ("row_num" in col_ids[0] or col_ids[0] in ("c_row_num", "vc_row_num")))

        # Ignora a coluna de índice ao copiar a linha de dados para o clipboard
        data_values = values[1:] if (has_row_num and len(values) > 1) else values
        row_text = "\t".join(str(c) if c is not None else "" for c in data_values)

        if with_headers:
            headers = []
            target_col_ids = col_ids[1:] if has_row_num else col_ids
            for cid in target_col_ids:
                try:
                    h_text = tree.heading(cid, "text").replace(" ▲", "").replace(" ▼", "").strip()
                except Exception:
                    h_text = str(cid)
                headers.append(h_text)
            full_text = "\t".join(headers) + "\n" + row_text
            self._copy_to_clipboard(full_text, "Linha copiada com cabeçalhos para a área de transferência!")
        else:
            row_num = values[0] if has_row_num else ""
            num_str = f" {row_num}" if row_num else ""
            self._copy_to_clipboard(row_text, f"Linha{num_str} copiada para a área de transferência!")

    def _copy_all_tree_rows(self, tree: ttk.Treeview):
        children = tree.get_children()
        if not children:
            messagebox.showinfo("Aviso", "A tabela não possui linhas visíveis para copiar.")
            return

        col_ids = tree["columns"]
        has_row_num = bool(col_ids and ("row_num" in col_ids[0] or col_ids[0] in ("c_row_num", "vc_row_num")))
        target_col_ids = col_ids[1:] if has_row_num else col_ids

        headers = []
        for cid in target_col_ids:
            try:
                h_text = tree.heading(cid, "text").replace(" ▲", "").replace(" ▼", "").strip()
            except Exception:
                h_text = str(cid)
            headers.append(h_text)

        lines = ["\t".join(headers)]
        for item_id in children:
            vals = tree.item(item_id, "values")
            data_vals = vals[1:] if (has_row_num and len(vals) > 1) else vals
            lines.append("\t".join(str(c) if c is not None else "" for c in data_vals))

        full_text = "\n".join(lines)
        self._copy_to_clipboard(full_text, f"{len(children)} linhas visíveis copiadas para a área de transferência!")

    # -------------------------------------------------------------
    # Métodos da Página "Visualizar Resultado"
    # -------------------------------------------------------------
    def _browse_viewer_file(self):
        path = filedialog.askopenfilename(
            title="Selecionar Arquivo Resultado",
            filetypes=[
                ("Planilhas Excel e CSV", "*.xlsx *.csv *.xls *.txt"),
                ("Arquivos Excel (.xlsx)", "*.xlsx"),
                ("Arquivos CSV (.csv)", "*.csv"),
                ("Excel Legado (.xls)", "*.xls"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if not path:
            return
        self.viewer_file_path.set(path)
        self._load_viewer_file_async(path)

    def _reload_viewer_file(self):
        path = self.viewer_file_path.get().strip()
        if not path:
            messagebox.showinfo("Informação", "Selecione um arquivo de resultado primeiro.")
            return
        if not os.path.exists(path):
            messagebox.showerror("Erro", f"Arquivo não encontrado:\n{path}")
            return
        active_sheet = self.viewer_sheet_var.get().strip() or None
        self._load_viewer_file_async(path, active_sheet=active_sheet)

    def _open_viewer_file_external(self):
        path = self.viewer_file_path.get().strip()
        if path and os.path.exists(path):
            os.startfile(path)
        else:
            messagebox.showwarning("Aviso", "Nenhum arquivo válido selecionado para abrir.")

    def _view_latest_in_tab(self):
        if not self.last_generated_files:
            messagebox.showinfo("Informação", "Nenhum arquivo foi gerado ainda. Execute uma comparação primeiro.")
            return
        target_path = self.last_generated_files[0]
        if not os.path.exists(target_path):
            messagebox.showerror("Erro", f"O arquivo gerado não foi encontrado:\n{target_path}")
            return
        self.viewer_file_path.set(target_path)
        self.notebook.select(self.tab_viewer)
        self._load_viewer_file_async(target_path)

    def _load_viewer_file_async(self, file_path: str, active_sheet: str = None):
        fname = os.path.basename(file_path)
        self.status_bar_var.set(f"Carregando arquivo de resultado '{fname}'...")
        self.viewer_info_var.set(f"Carregando '{fname}'...")
        self.root.configure(cursor="watch")

        def worker():
            try:
                data = SpreadsheetIO.read_result_file(file_path, active_sheet_name=active_sheet)
                self.root.after(0, lambda: self._on_viewer_file_loaded(data))
            except Exception as exc:
                self.root.after(0, lambda err=str(exc): self._on_viewer_load_error(err))

        threading.Thread(target=worker, daemon=True).start()

    def _on_viewer_load_error(self, err_msg: str):
        self.root.configure(cursor="")
        self.status_bar_var.set("Erro ao carregar o arquivo de resultado.")
        self.viewer_info_var.set("Erro ao carregar arquivo.")
        messagebox.showerror("Erro ao Abrir Resultado", f"Não foi possível ler o arquivo selecionado:\n\n{err_msg}")

    def _on_viewer_file_loaded(self, data: dict):
        self.root.configure(cursor="")
        self.viewer_loaded_data = data
        self.viewer_file_path.set(data["file_path"])

        num_sheets = len(data["sheets"])
        num_rows = len(data["rows"])
        active_sheet = data["active_sheet"]
        self.viewer_info_var.set(
            f"{data['file_name']}  •  {num_sheets} aba(s)  •  Aba atual: '{active_sheet}' ({num_rows} registros)"
        )
        self.combo_viewer_sheets.configure(values=data["sheets"])
        self.viewer_sheet_var.set(active_sheet)

        # Atualiza KPIs
        kpis = data.get("kpis", {})
        self.viewer_kpi_p1_var.set(str(kpis.get("total_p1", "-")))
        self.viewer_kpi_p2_var.set(str(kpis.get("total_p2", "-")))
        self.viewer_kpi_both_var.set(str(kpis.get("both", "-")))
        self.viewer_kpi_only1_var.set(str(kpis.get("only1", "-")))
        self.viewer_kpi_only2_var.set(str(kpis.get("only2", "-")))

        # Atualiza Faixa com Badges extras
        badges = []
        loc_s = kpis.get("loc_sim")
        loc_n = kpis.get("loc_nao")
        if loc_s is not None and loc_n is not None:
            badges.append(f"🟢 Localizado = Sim: {loc_s}  |  🔴 Localizado = Não: {loc_n}")
        if data.get("yellow_rows"):
            badges.append(f"🟡 Origem Dataflex: {len(data['yellow_rows'])}")
        ts = kpis.get("timestamp")
        if ts:
            badges.append(f"🕒 Gerado em: {ts}")
        f1_sum = kpis.get("filter1_summary")
        if f1_sum:
            badges.append(f"🏢 Filtro: {f1_sum}")

        self.viewer_badges_text_var.set("    ".join(badges))

        self.viewer_sort_col = None
        self.viewer_sort_reverse = False
        self._refresh_viewer_table()
        self.status_bar_var.set(f"Arquivo '{data['file_name']}' carregado com sucesso.")

    def _on_viewer_sheet_change(self):
        new_sheet = self.viewer_sheet_var.get().strip()
        path = self.viewer_file_path.get().strip()
        if path and new_sheet and self.viewer_loaded_data:
            if new_sheet != self.viewer_loaded_data.get("active_sheet"):
                self._load_viewer_file_async(path, active_sheet=new_sheet)

    def _on_viewer_filter_change(self):
        self.viewer_sort_col = None
        self.viewer_sort_reverse = False
        self._refresh_viewer_table()

    def _clear_viewer_search(self):
        self.viewer_search_var.set("")
        self._refresh_viewer_table()

    def _sort_viewer_by_col(self, col_idx: int | None):
        if col_idx is None:
            self.viewer_sort_col = None
            self.viewer_sort_reverse = False
        elif self.viewer_sort_col == col_idx:
            self.viewer_sort_reverse = not self.viewer_sort_reverse
        else:
            self.viewer_sort_col = col_idx
            self.viewer_sort_reverse = False
        self._refresh_viewer_table()

    def _refresh_viewer_table(self):
        self._hide_cell_selector(self.viewer_tree)
        self.viewer_tree.delete(*self.viewer_tree.get_children())
        if not self.viewer_loaded_data or not self.viewer_loaded_data.get("headers"):
            self.viewer_count_var.set("Nenhum registro para exibir.")
            return

        headers = self.viewer_loaded_data["headers"]
        data_rows = self.viewer_loaded_data["rows"]
        red_rows = self.viewer_loaded_data.get("red_rows", set())
        yellow_rows = self.viewer_loaded_data.get("yellow_rows", set())

        headers_lower = [str(h).strip().lower() for h in headers]
        loc_col_idx = headers_lower.index("localizado") if "localizado" in headers_lower else None

        orig_col_idx = None
        for cand in ("origem", "[p1] origem"):
            if cand in headers_lower:
                orig_col_idx = headers_lower.index(cand)
                break

        origin_table_col_idx = None
        for cand in ("tabela de origem", "origem da tabela"):
            if cand in headers_lower:
                origin_table_col_idx = headers_lower.index(cand)
                break

        sit_col_idx = None
        for cand in ("situação", "situacao"):
            if cand in headers_lower:
                sit_col_idx = headers_lower.index(cand)
                break

        indexed_data = list(enumerate(data_rows, start=1))

        mode = self.viewer_filter_var.get()
        if mode == "duplicates":
            filtered_by_mode = [
                (idx, r) for idx, r in indexed_data
                if (sit_col_idx is not None and sit_col_idx < len(r) and ("duplicad" in str(r[sit_col_idx]).lower() or "ambas" in str(r[sit_col_idx]).lower()))
                or (origin_table_col_idx is not None and origin_table_col_idx < len(r) and "ambas" in str(r[origin_table_col_idx]).lower())
            ]
        elif mode == "only1":
            filtered_by_mode = [
                (idx, r) for idx, r in indexed_data
                if (sit_col_idx is not None and sit_col_idx < len(r) and ("apenas planilha 1" in str(r[sit_col_idx]).lower() or "apenas p1" in str(r[sit_col_idx]).lower()))
                or (origin_table_col_idx is not None and origin_table_col_idx < len(r) and "planilha 1" in str(r[origin_table_col_idx]).lower() and "ambas" not in str(r[origin_table_col_idx]).lower())
            ]
        elif mode == "only2":
            filtered_by_mode = [
                (idx, r) for idx, r in indexed_data
                if (sit_col_idx is not None and sit_col_idx < len(r) and ("apenas planilha 2" in str(r[sit_col_idx]).lower() or "apenas p2" in str(r[sit_col_idx]).lower()))
                or (origin_table_col_idx is not None and origin_table_col_idx < len(r) and "planilha 2" in str(r[origin_table_col_idx]).lower() and "ambas" not in str(r[origin_table_col_idx]).lower())
            ]
        elif mode == "empty":
            filtered_by_mode = [
                (idx, r) for idx, r in indexed_data
                if (sit_col_idx is not None and sit_col_idx < len(r) and "sem plaqueta" in str(r[sit_col_idx]).lower())
            ]
        elif mode == "red_only":
            filtered_by_mode = [
                (idx, r) for idx, r in indexed_data
                if idx in red_rows
                or (loc_col_idx is not None and loc_col_idx < len(r) and str(r[loc_col_idx]).strip().lower() in ("não", "nao"))
            ]
        elif mode == "yellow_only":
            filtered_by_mode = [
                (idx, r) for idx, r in indexed_data
                if idx in yellow_rows
                or (orig_col_idx is not None and orig_col_idx < len(r) and str(r[orig_col_idx]).strip().lower() == "dataflex")
            ]
        else:
            filtered_by_mode = indexed_data

        query = self.viewer_search_var.get().strip().lower()
        if query:
            filtered = [(idx, r) for idx, r in filtered_by_mode if any(query in str(c).lower() for c in r)]
        else:
            filtered = filtered_by_mode

        if self.viewer_sort_col is not None and 0 <= self.viewer_sort_col < len(headers):
            def sort_key(item):
                r = item[1]
                val = str(r[self.viewer_sort_col] if self.viewer_sort_col < len(r) else "").strip()
                if val.isdigit():
                    return (0, int(val), val)
                return (1, 0, val.lower())

            filtered.sort(key=sort_key, reverse=self.viewer_sort_reverse)

        # Configurar colunas da Treeview: Coluna 'Nº' à esquerda + colunas de dados
        all_col_ids = ["vc_row_num"] + [f"vc_{i}" for i in range(len(headers))]
        self.viewer_tree["columns"] = all_col_ids
        total_filtered = len(filtered)
        max_rows = getattr(self, "MAX_VIEWER_ROWS", 2000)
        display_rows = filtered[:max_rows]

        self.viewer_tree.heading("vc_row_num", text="Nº", anchor="center", command=lambda: self._sort_viewer_by_col(None))
        self.viewer_tree.column("vc_row_num", width=55, minwidth=45, stretch=False, anchor="center")

        sample_for_width = [r for _, r in display_rows[:35]]
        for i, h in enumerate(headers):
            cid = f"vc_{i}"
            arrow = " ▲" if (self.viewer_sort_col == i and not self.viewer_sort_reverse) else (" ▼" if self.viewer_sort_col == i else "")
            self.viewer_tree.heading(cid, text=f"{h}{arrow}", anchor="w", command=lambda idx=i: self._sort_viewer_by_col(idx))
            max_chars = len(str(h))
            for r in sample_for_width:
                if i < len(r):
                    max_chars = max(max_chars, len(str(r[i])))
            width = max(105, min(300, max_chars * 8 + 22))
            self.viewer_tree.column(cid, width=width, minwidth=80, stretch=False, anchor="w")

        for disp_idx, (orig_idx, row) in enumerate(display_rows, start=1):
            loc_val = str(row[loc_col_idx]).strip().lower() if (loc_col_idx is not None and loc_col_idx < len(row)) else ""
            orig_val = str(row[orig_col_idx]).strip().lower() if (orig_col_idx is not None and orig_col_idx < len(row)) else ""
            sit_val = str(row[sit_col_idx]).strip() if (sit_col_idx is not None and sit_col_idx < len(row)) else ""
            table_orig_val = str(row[origin_table_col_idx]).strip() if (origin_table_col_idx is not None and origin_table_col_idx < len(row)) else ""

            if loc_val in ("não", "nao") or orig_idx in red_rows:
                tag = "not_found_red"
            elif orig_val == "dataflex" or orig_idx in yellow_rows:
                tag = "dataflex_yellow"
            elif "Sem Plaqueta" in sit_val:
                tag = "empty"
            elif table_orig_val == ORIGIN_BOTH or "Duplicado" in sit_val or "Ambas" in table_orig_val:
                tag = "both"
            elif table_orig_val == ORIGIN_1 or "Apenas Planilha 1" in sit_val or "Planilha 1" in table_orig_val:
                tag = "only1"
            elif table_orig_val == ORIGIN_2 or "Apenas Planilha 2" in sit_val or "Planilha 2" in table_orig_val:
                tag = "only2"
            else:
                tag = ""

            self.viewer_tree.insert("", "end", values=[disp_idx] + list(row), tags=(tag,) if tag else ())

        if total_filtered > max_rows:
            self.viewer_count_var.set(
                f"Exibindo {max_rows} de {total_filtered} registros filtrados (total na aba: {len(data_rows)}). Todos os registros constam no arquivo."
            )
        else:
            self.viewer_count_var.set(
                f"Exibindo {total_filtered} registro(s) (total na aba: {len(data_rows)})."
            )


def main():
    enable_high_dpi()
    root = tk.Tk()
    try:
        app = PlanilhasBotApp(root)
        root.mainloop()
    except Exception as exc:
        messagebox.showerror("Erro Crítico", f"Erro ao iniciar o aplicativo:\n\n{exc}")
        raise


if __name__ == "__main__":
    main()
