# -*- coding: utf-8 -*-
"""Выбор совмещаемых должностей для программ «В» (tk-диалог).

Логика — ``v_prof_combinations_core`` (общий с Qt).
"""

from __future__ import annotations

import tkinter as tk
from tkinter import messagebox, ttk

from ui_theme import Colors, SPACING, SPACING_LG, apply_theme_to_window, configure_canvas
from v_prof_combinations_core import (
    VProfCombinationConfig,
    needs_combinations_dialog,
    professions_by_fio,
    professions_ordered_from_records,
    selection_signature,
    validate_combination_choice,
)
from v_program_registry_match import norm_profession_key

__all__ = [
    "VProfCombinationConfig",
    "VProfCombinationsDialog",
    "needs_combinations_dialog",
    "professions_by_fio",
    "professions_ordered_from_records",
    "selection_signature",
]


class VProfCombinationsDialog(tk.Toplevel):
    """
    По каждому сотруднику (ФИО): галочки — учёт в «В», радиокнопка — основная должность в протоколе.
    """

    def __init__(
        self,
        master: tk.Misc,
        groups: list[tuple[str, str, list[str]]],
        *,
        initial_main_by_fio: dict[str, str] | None = None,
        initial_enabled_by_fio: dict[str, frozenset[str]] | None = None,
    ) -> None:
        super().__init__(master)
        apply_theme_to_window(self)
        self.title("Совмещения — программы «В»")
        self.transient(master)
        self.resizable(True, True)
        self.minsize(520, 320)
        self._result: VProfCombinationConfig | None = None
        self._groups = groups
        self._main_vars: dict[str, tk.StringVar] = {}
        self._check_vars: dict[tuple[str, str], tk.BooleanVar] = {}
        init_main = initial_main_by_fio or {}
        init_enabled = initial_enabled_by_fio or {}

        outer = ttk.Frame(self, padding=SPACING_LG)
        outer.pack(fill=tk.BOTH, expand=True)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(1, weight=1)

        ttk.Label(
            outer,
            text=(
                "Для каждого сотрудника отметьте должности для программ «В» (шапка и таблица) "
                "и выберите основную — она будет в графе «Должность» протокола для этого человека."
            ),
            wraplength=480,
            style="Hint.TLabel",
        ).grid(row=0, column=0, sticky=tk.W, pady=(0, SPACING))

        body = ttk.Frame(outer)
        body.grid(row=1, column=0, sticky=tk.NSEW)
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)
        canvas = tk.Canvas(body, highlightthickness=0)
        configure_canvas(canvas)
        sb = ttk.Scrollbar(body, orient=tk.VERTICAL, command=canvas.yview)
        inner = tk.Frame(canvas, bg=Colors.window_bg)
        canvas_window = canvas.create_window((0, 0), window=inner, anchor=tk.NW)

        def _sync_scroll_region(_event: object | None = None) -> None:
            canvas.configure(scrollregion=canvas.bbox("all"))

        def _sync_canvas_width(event: tk.Event) -> None:
            canvas.itemconfigure(canvas_window, width=event.width)

        inner.bind("<Configure>", _sync_scroll_region)
        canvas.bind("<Configure>", _sync_canvas_width)
        canvas.configure(yscrollcommand=sb.set)
        canvas.grid(row=0, column=0, sticky=tk.NSEW)
        sb.grid(row=0, column=1, sticky=tk.NS)

        for fio_key, fio, profs in groups:
            lf = ttk.Labelframe(
                inner,
                text=fio,
                padding=SPACING,
                style="Card.TLabelframe",
            )
            lf.pack(fill=tk.X, pady=(0, SPACING))
            enabled_set = init_enabled.get(fio_key)
            main_init = (init_main.get(fio_key) or "").strip()
            if not main_init and profs:
                main_init = profs[0]
            main_var = tk.StringVar(value=main_init)
            self._main_vars[fio_key] = main_var
            for pr in profs:
                pk = norm_profession_key(pr)
                enabled = True
                if enabled_set is not None:
                    enabled = pk in enabled_set
                chk_var = tk.BooleanVar(value=enabled)
                self._check_vars[(fio_key, pk)] = chk_var
                row = ttk.Frame(lf)
                row.pack(fill=tk.X, anchor=tk.W)
                ttk.Checkbutton(row, text=pr, variable=chk_var).pack(side=tk.LEFT)
                ttk.Radiobutton(
                    row,
                    text="основная",
                    value=pr,
                    variable=main_var,
                ).pack(side=tk.LEFT, padx=(12, 0))

        btns = ttk.Frame(outer)
        btns.grid(row=2, column=0, sticky=tk.EW, pady=(SPACING_LG, 0))
        ttk.Button(btns, text="OK", command=self._on_ok, width=10, style="Accent.TButton").pack(
            side=tk.RIGHT
        )
        ttk.Button(btns, text="Отмена", command=self._on_cancel, width=10).pack(
            side=tk.RIGHT, padx=(0, SPACING)
        )
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)
        self.bind("<Escape>", lambda _e: self._on_cancel())
        self.grab_set()
        self.update_idletasks()
        _sync_scroll_region()
        self.geometry(f"560x360+{master.winfo_rootx() + 40}+{master.winfo_rooty() + 40}")

    def _on_ok(self) -> None:
        main_by_fio: dict[str, str] = {}
        enabled_by_fio: dict[str, frozenset[str]] = {}
        for fio_key, main_var in self._main_vars.items():
            enabled_keys: set[str] = set()
            for (fk, pk), var in self._check_vars.items():
                if fk != fio_key or not var.get():
                    continue
                enabled_keys.add(pk)
            main_by_fio[fio_key] = main_var.get().strip()
            enabled_by_fio[fio_key] = frozenset(enabled_keys)
        err = validate_combination_choice(
            main_by_fio=main_by_fio,
            enabled_by_fio=enabled_by_fio,
            groups=self._groups,
        )
        if err:
            messagebox.showwarning("Совмещения", err, parent=self)
            return
        self._result = VProfCombinationConfig(
            main_by_fio=main_by_fio,
            enabled_by_fio=enabled_by_fio,
        )
        self.grab_release()
        self.destroy()

    def _on_cancel(self) -> None:
        self._result = None
        self.grab_release()
        self.destroy()

    def run(self) -> VProfCombinationConfig | None:
        self.wait_window()
        return self._result
