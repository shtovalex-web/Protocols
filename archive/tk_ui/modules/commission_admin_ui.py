# -*- coding: utf-8 -*-
"""Tk-форма комиссии (лениво подключается из commission_admin)."""

from __future__ import annotations

import sqlite3
from collections.abc import Callable
from pathlib import Path

import tkinter as tk
from tkinter import messagebox
from tkinter import ttk

from clipboard_ui import bind_editable_clipboard, register_clipboard_window
from employees_io import employee_unique_key, listbox_label_for_employee
from ui_theme import (
    FIELD_COMBO_STYLE,
    FIELD_DATE_STYLE,
    FIELD_STYLE,
    configure_editable_text,
    configure_listbox,
    pad,
)

from commission_admin import (
    COMMISSION_KIND_OT,
    COMMISSION_KIND_TECH,
    COMMISSION_ORDER_APPROVER_PLACEHOLDER,
    COMMISSION_VENUE_PLACEHOLDER,
    CommissionState,
    delete_commission_profile,
    get_active_commission_profile_name,
    list_commission_profile_names,
    load_commission_profile,
    load_commission_protocol_context_from_db,
    load_commission_state_from_db,
    refresh_commission_pool_from_excel,
    save_commission_profile,
    save_commission_state_to_db,
    set_active_commission_profile_name,
)

class CommissionAdminPanel(ttk.Labelframe):
    """Форма: № и дата приказа, выбор председателя и членов из state.pool."""

    def __init__(
        self,
        master: tk.Misc,
        *,
        state: CommissionState,
        get_excel_path: Callable[[], Path],
        dialog_parent: tk.Misc,
        commission_kind: str = COMMISSION_KIND_OT,
        mirror_pool_state: CommissionState | None = None,
    ) -> None:
        lf_title = (
            "Приказ и комиссия (проверка технических знаний)"
            if commission_kind == COMMISSION_KIND_TECH
            else "Приказ и комиссия по проверке знаний работников"
        )
        super().__init__(master, text=lf_title, padding=8, style="Card.TLabelframe")
        self._state = state
        self._get_excel_path = get_excel_path
        self._dialog_parent = dialog_parent
        self._commission_kind = commission_kind
        self._mirror_pool_state = mirror_pool_state
        g = pad()
        self.columnconfigure(1, weight=1)
        R = 3

        ttk.Label(
            self,
            text="Сохранённая комиссия (название / подразделение):",
        ).grid(row=0, column=0, sticky=tk.W, **g)
        prof_fr = ttk.Frame(self)
        prof_fr.grid(row=0, column=1, sticky=tk.EW, **g)
        prof_fr.columnconfigure(0, weight=1)
        self.var_commission_profile = tk.StringVar(value="")
        self.cmb_commission_profile = ttk.Combobox(
            prof_fr,
            textvariable=self.var_commission_profile,
            width=46,
            style=FIELD_COMBO_STYLE,
        )
        self.cmb_commission_profile.grid(row=0, column=0, sticky=tk.EW, padx=(0, 6))
        self.cmb_commission_profile.bind("<<ComboboxSelected>>", self._on_profile_selected)
        prof_btns = ttk.Frame(self)
        prof_btns.grid(row=1, column=0, columnspan=2, sticky=tk.W, padx=g["padx"])
        ttk.Button(prof_btns, text="Загрузить", command=self._load_selected_profile).grid(
            row=0, column=0, padx=(0, 6)
        )
        ttk.Button(prof_btns, text="Удалить профиль", command=self._delete_profile).grid(
            row=0, column=1, padx=(0, 6)
        )
        ttk.Label(
            self,
            text=(
                "Пример названия: «НПС и ЦТТ». Сохранение ниже обновляет выбранный профиль "
                "и подставляет его в протокол."
            ),
            wraplength=480,
            style="Hint.TLabel",
        ).grid(row=2, column=0, columnspan=2, sticky=tk.W, padx=g["padx"], pady=(0, g["pady"]))

        ttk.Label(self, text="№ приказа о комиссии:").grid(row=R + 0, column=0, sticky=tk.W, **g)
        self.entry_commission_order_no = ttk.Entry(self, width=50, style=FIELD_STYLE)
        self.entry_commission_order_no.grid(row=R + 0, column=1, sticky=tk.EW, **g)

        ttk.Label(self, text="Дата приказа (ДД.ММ.ГГГГ):").grid(row=R + 1, column=0, sticky=tk.W, **g)
        self.entry_commission_order_date = ttk.Entry(self, width=50, style=FIELD_DATE_STYLE)
        self.entry_commission_order_date.grid(row=R + 1, column=1, sticky=tk.EW, **g)

        ttk.Label(
            self,
            text="Подразделение (место проверки знаний):",
        ).grid(row=R + 2, column=0, sticky=tk.NW, **g)
        self.txt_commission_venue = tk.Text(self, height=3, width=52, wrap=tk.WORD)
        configure_editable_text(self.txt_commission_venue)
        self.txt_commission_venue.grid(row=R + 2, column=1, sticky=tk.EW, **g)

        ttk.Label(
            self,
            text='В соответствии с приказом (кем утверждён, без этих слов):',
        ).grid(row=R + 3, column=0, sticky=tk.W, **g)
        self.entry_commission_order_approver = ttk.Entry(self, width=50, style=FIELD_STYLE)
        self.entry_commission_order_approver.grid(row=R + 3, column=1, sticky=tk.EW, **g)

        ttk.Label(
            self,
            text=(
                "Текст подставляется в шаблон Word по маркерам "
                f"{COMMISSION_VENUE_PLACEHOLDER} и {COMMISSION_ORDER_APPROVER_PLACEHOLDER} "
                "(не удаляйте их в .docx). Отдельно для вкладок «Охрана труда» и «Технич. вопросы»."
            ),
            wraplength=480,
            style="Hint.TLabel",
        ).grid(row=R + 4, column=0, columnspan=2, sticky=tk.W, padx=g["padx"], pady=(2, g["pady"]))

        ttk.Label(
            self,
            text=(
                "Кандидаты — лист «komission»: строка 2 — подписи «ФИО»/«Должность»; с 3-й строки — "
                "председатель в A и B, члены в D и E (несколько строк членов — только D/E). "
                "В списке — «ФИО — должность», без повторов."
            ),
            wraplength=480,
        ).grid(row=R + 5, column=0, columnspan=2, sticky=tk.W, padx=g["padx"], pady=(8, g["pady"]))

        pool_fr = ttk.Frame(self)
        pool_fr.grid(row=R + 6, column=0, columnspan=2, sticky=tk.NSEW, pady=(4, 0))
        pool_fr.columnconfigure(0, weight=1)
        sb_pool = ttk.Scrollbar(pool_fr)
        sb_pool.grid(row=0, column=1, sticky=tk.NS)
        self.list_commission_pool = tk.Listbox(
            pool_fr,
            height=5,
            exportselection=False,
            yscrollcommand=sb_pool.set,
        )
        configure_listbox(self.list_commission_pool)
        self.list_commission_pool.grid(row=0, column=0, sticky=tk.NSEW)
        sb_pool.configure(command=self.list_commission_pool.yview)

        pool_btns = ttk.Frame(self)
        pool_btns.grid(row=R + 7, column=0, columnspan=2, sticky=tk.W, pady=(6, 0))
        ttk.Button(
            pool_btns,
            text="Обновить из Excel",
            command=self._on_refresh_excel_clicked,
        ).grid(row=0, column=0, padx=(0, 6))
        ttk.Button(pool_btns, text="Назначить председателем", command=self._set_chair).grid(
            row=0, column=1, padx=(0, 6)
        )
        ttk.Button(pool_btns, text="Добавить в члены комиссии", command=self._add_member).grid(
            row=0, column=2, padx=(0, 6)
        )

        ttk.Label(self, text="Председатель комиссии:").grid(
            row=R + 8, column=0, sticky=tk.NW, padx=g["padx"], pady=(10, g["pady"])
        )
        ch_fr = ttk.Frame(self)
        ch_fr.grid(row=R + 8, column=1, sticky=tk.EW, padx=g["padx"], pady=(10, g["pady"]))
        self.lbl_commission_chair = ttk.Label(ch_fr, text="— не выбран —", wraplength=420)
        self.lbl_commission_chair.grid(row=0, column=0, sticky=tk.W)
        ttk.Button(ch_fr, text="Сбросить", command=self._clear_chair, width=10).grid(
            row=0, column=1, sticky=tk.E, padx=(8, 0)
        )

        ttk.Label(self, text="Члены комиссии:").grid(row=R + 9, column=0, sticky=tk.NW, **g)
        mem_fr = ttk.Frame(self)
        mem_fr.grid(row=R + 9, column=1, sticky=tk.EW)
        mem_fr.columnconfigure(0, weight=1)
        sb_mem = ttk.Scrollbar(mem_fr)
        sb_mem.grid(row=0, column=1, sticky=tk.NS)
        self.list_commission_members = tk.Listbox(
            mem_fr,
            height=4,
            exportselection=False,
            yscrollcommand=sb_mem.set,
        )
        configure_listbox(self.list_commission_members)
        self.list_commission_members.grid(row=0, column=0, sticky=tk.NSEW)
        sb_mem.configure(command=self.list_commission_members.yview)
        mem_btns = ttk.Frame(self)
        mem_btns.grid(row=R + 10, column=1, sticky=tk.W, pady=(4, 0))
        ttk.Button(mem_btns, text="Удалить выбранного из членов", command=self._remove_member).grid(
            row=0, column=0, padx=(0, 8)
        )
        ttk.Button(mem_btns, text="Очистить список членов", command=self._clear_members).grid(
            row=0, column=1
        )

        ttk.Button(
            self,
            text="Сохранить приказ и состав в базу данных",
            command=self._save_to_db,
        ).grid(row=R + 11, column=0, columnspan=2, sticky=tk.W, pady=(12, 0))

        for w in (
            self.entry_commission_order_no,
            self.entry_commission_order_date,
            self.entry_commission_order_approver,
            self.txt_commission_venue,
        ):
            bind_editable_clipboard(w)
        try:
            self.after_idle(
                lambda: register_clipboard_window(self.winfo_toplevel())
            )
        except tk.TclError:
            pass

        self._refresh_profile_combobox()
        active = get_active_commission_profile_name(self._commission_kind)
        if active and load_commission_profile(active, self._commission_kind):
            self.var_commission_profile.set(active)
            self._apply_profile_to_ui(active, show_message=False)
        else:
            self.load_from_db_into_ui()
        self.refresh_pool_display()

    def _refresh_profile_combobox(self) -> None:
        names = list_commission_profile_names(self._commission_kind)
        self.cmb_commission_profile["values"] = names

    def _apply_profile_to_ui(self, name: str, *, show_message: bool = True) -> None:
        prof = load_commission_profile(name, self._commission_kind)
        if prof is None:
            if show_message:
                messagebox.showinfo(
                    "Комиссия",
                    f"Профиль «{name}» не найден.",
                    parent=self._dialog_parent,
                )
            return
        self.entry_commission_order_no.delete(0, tk.END)
        self.entry_commission_order_no.insert(0, prof["order_no"])
        self.entry_commission_order_date.delete(0, tk.END)
        self.entry_commission_order_date.insert(0, prof["order_date"])
        self.txt_commission_venue.delete("1.0", tk.END)
        if prof["venue_subdivision"]:
            self.txt_commission_venue.insert("1.0", prof["venue_subdivision"])
        self.entry_commission_order_approver.delete(0, tk.END)
        self.entry_commission_order_approver.insert(0, prof["order_approver"])
        self._state.chair = prof["chair"]
        self._state.members = list(prof["members"])
        self._refresh_chair_label()
        self._refresh_members_listbox()
        try:
            save_commission_state_to_db(
                prof["order_no"],
                prof["order_date"],
                prof["chair"],
                prof["members"],
                kind=self._commission_kind,
                venue_subdivision=prof["venue_subdivision"],
                order_approver=prof["order_approver"],
            )
        except sqlite3.Error as e:
            if show_message:
                messagebox.showerror("База данных", str(e), parent=self._dialog_parent)
            return
        set_active_commission_profile_name(name, kind=self._commission_kind)
        self.var_commission_profile.set(name)

    def _on_profile_selected(self, _evt: object | None = None) -> None:
        name = self.var_commission_profile.get().strip()
        if name:
            self._apply_profile_to_ui(name, show_message=False)

    def _load_selected_profile(self) -> None:
        name = self.var_commission_profile.get().strip()
        if not name:
            messagebox.showinfo(
                "Комиссия",
                "Выберите или введите название сохранённой комиссии.",
                parent=self._dialog_parent,
            )
            return
        self._apply_profile_to_ui(name)

    def _delete_profile(self) -> None:
        name = self.var_commission_profile.get().strip()
        if not name:
            messagebox.showinfo(
                "Комиссия",
                "Выберите профиль для удаления.",
                parent=self._dialog_parent,
            )
            return
        if not messagebox.askyesno(
            "Комиссия",
            f"Удалить сохранённый профиль «{name}»?",
            parent=self._dialog_parent,
        ):
            return
        try:
            delete_commission_profile(name, self._commission_kind)
        except sqlite3.Error as e:
            messagebox.showerror("База данных", str(e), parent=self._dialog_parent)
            return
        self.var_commission_profile.set("")
        self._refresh_profile_combobox()

    def _on_refresh_excel_clicked(self) -> None:
        refresh_commission_pool_from_excel(
            self._state,
            self._get_excel_path(),
            show_errors=True,
            parent=self._dialog_parent,
        )
        if self._mirror_pool_state is not None:
            self._mirror_pool_state.pool = self._state.pool
        self.refresh_pool_display()

    def refresh_pool_display(self) -> None:
        self.list_commission_pool.delete(0, tk.END)
        for rec in self._state.pool:
            self.list_commission_pool.insert(tk.END, listbox_label_for_employee(rec))

    def load_from_db_into_ui(self) -> None:
        on, od, chair, members = load_commission_state_from_db(self._commission_kind)
        venue, approver = load_commission_protocol_context_from_db(self._commission_kind)
        self.entry_commission_order_no.delete(0, tk.END)
        self.entry_commission_order_no.insert(0, on)
        self.entry_commission_order_date.delete(0, tk.END)
        self.entry_commission_order_date.insert(0, od)
        self.txt_commission_venue.delete("1.0", tk.END)
        if venue:
            self.txt_commission_venue.insert("1.0", venue)
        self.entry_commission_order_approver.delete(0, tk.END)
        self.entry_commission_order_approver.insert(0, approver)
        self._state.chair = chair
        self._state.members = list(members)
        self._refresh_chair_label()
        self._refresh_members_listbox()

    def _refresh_chair_label(self) -> None:
        if self._state.chair is None:
            self.lbl_commission_chair.configure(text="— не выбран —")
        else:
            self.lbl_commission_chair.configure(text=listbox_label_for_employee(self._state.chair))

    def _refresh_members_listbox(self) -> None:
        self.list_commission_members.delete(0, tk.END)
        for m in self._state.members:
            self.list_commission_members.insert(tk.END, listbox_label_for_employee(m))

    def _strip_members_equal_chair(self) -> None:
        if self._state.chair is None:
            return
        k_ch = employee_unique_key(self._state.chair)
        self._state.members = [m for m in self._state.members if employee_unique_key(m) != k_ch]
        self._refresh_members_listbox()

    def _set_chair(self) -> None:
        sel = self.list_commission_pool.curselection()
        if not sel:
            messagebox.showinfo(
                "Комиссия",
                "Выберите строку в списке кандидатов.",
                parent=self._dialog_parent,
            )
            return
        idx = int(sel[0])
        if not (0 <= idx < len(self._state.pool)):
            return
        self._state.chair = self._state.pool[idx]
        self._refresh_chair_label()
        self._strip_members_equal_chair()

    def _add_member(self) -> None:
        sel = self.list_commission_pool.curselection()
        if not sel:
            messagebox.showinfo(
                "Комиссия",
                "Выберите строку в списке кандидатов.",
                parent=self._dialog_parent,
            )
            return
        idx = int(sel[0])
        cand = self._state.pool[idx]
        k = employee_unique_key(cand)
        if self._state.chair and employee_unique_key(self._state.chair) == k:
            messagebox.showinfo(
                "Комиссия",
                "Этот человек уже назначен председателем.",
                parent=self._dialog_parent,
            )
            return
        if any(employee_unique_key(m) == k for m in self._state.members):
            messagebox.showinfo(
                "Комиссия",
                "Этот человек уже в списке членов комиссии.",
                parent=self._dialog_parent,
            )
            return
        self._state.members.append(cand)
        self._refresh_members_listbox()

    def _remove_member(self) -> None:
        sel = self.list_commission_members.curselection()
        if not sel:
            messagebox.showinfo(
                "Комиссия",
                "Выберите члена комиссии в списке ниже.",
                parent=self._dialog_parent,
            )
            return
        idx = int(sel[0])
        if 0 <= idx < len(self._state.members):
            del self._state.members[idx]
        self._refresh_members_listbox()

    def _clear_chair(self) -> None:
        self._state.chair = None
        self._refresh_chair_label()

    def _clear_members(self) -> None:
        self._state.members = []
        self._refresh_members_listbox()

    def _save_to_db(self) -> None:
        on = self.entry_commission_order_no.get().strip()
        od = self.entry_commission_order_date.get().strip()
        venue = self.txt_commission_venue.get("1.0", tk.END).strip()
        approver = self.entry_commission_order_approver.get().strip()
        profile_name = self.var_commission_profile.get().strip()
        if not profile_name:
            profile_name = venue.splitlines()[0].strip() if venue else ""
        if not profile_name:
            messagebox.showinfo(
                "Комиссия",
                "Введите название профиля (подразделение) в поле вверху, "
                "например «НПС и ЦТТ».",
                parent=self._dialog_parent,
            )
            return
        try:
            save_commission_profile(
                profile_name,
                self._commission_kind,
                order_no=on,
                order_date=od,
                chair=self._state.chair,
                members=self._state.members,
                venue_subdivision=venue,
                order_approver=approver,
            )
            save_commission_state_to_db(
                on,
                od,
                self._state.chair,
                self._state.members,
                kind=self._commission_kind,
                venue_subdivision=venue,
                order_approver=approver,
            )
        except sqlite3.Error as e:
            messagebox.showerror("База данных", str(e), parent=self._dialog_parent)
            return
        except ValueError as e:
            messagebox.showwarning("Комиссия", str(e), parent=self._dialog_parent)
            return
        self._refresh_profile_combobox()
        self.var_commission_profile.set(profile_name)
        msg = (
            f"Профиль «{profile_name}» и активная комиссия для протокола сохранены."
            if self._commission_kind != COMMISSION_KIND_TECH
            else f"Профиль «{profile_name}» (тех. вопросы) сохранён."
        )
        messagebox.showinfo("Комиссия", msg, parent=self._dialog_parent)
