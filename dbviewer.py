#!/usr/bin/env python3
"""
DbViewer - Leitor de Arquivos Microsoft Access MDB
Interface similar ao Microsoft Access
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import os
import sys
import re

try:
    import pyodbc
    HAS_PYODBC = True
except ImportError:
    HAS_PYODBC = False

try:
    import win32com.client as _win32com
    HAS_WIN32COM = True
except ImportError:
    HAS_WIN32COM = False

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False


# ─────────────────────────────────────────────────────────────
#  ADO HELPERS  (win32com / Windows COM nativo)
# ─────────────────────────────────────────────────────────────

# Mapeamento de códigos OLE DB → nomes legíveis
_ADO_TYPES: dict[int, str] = {
    2: "SmallInt",    3: "Integer",     4: "Real",      5: "Double",
    6: "Currency",    7: "Date",        8: "Text",      11: "Boolean",
    12: "Variant",    14: "Decimal",    16: "TinyInt",  17: "Byte",
    18: "USmallInt",  19: "UInt",       20: "BigInt",   72: "GUID",
    128: "Binary",    129: "Char",      130: "Text",    131: "Numeric",
    133: "Date",      134: "Time",      135: "DateTime",
    200: "VarChar",   201: "Memo",      202: "Text",    203: "Memo",
    204: "VarBinary", 205: "LongBinary",
}

def _ado_type(code) -> str:
    try:
        return _ADO_TYPES.get(int(code), f"Type{code}")
    except Exception:
        return "?"

def _conv(val):
    """Converte valores COM para tipos Python nativos."""
    if val is None:
        return None
    # pywintypes.TimeType → datetime
    cls = type(val).__name__
    if cls in ("TimeType", "datetime"):
        try:
            import datetime
            return datetime.datetime(val.year, val.month, val.day,
                                     val.hour, val.minute, val.second)
        except Exception:
            return str(val)
    # Access Boolean: -1 = True, 0 = False
    if isinstance(val, bool):
        return val
    if isinstance(val, int) and cls == "int":
        return val
    return val


class _ADOCursor:
    """Wrapper de ADODB.Recordset com interface compatível com DB-API cursor."""

    def __init__(self, rs):
        self._rs = rs
        if rs is not None and rs.State == 1 and rs.Fields.Count > 0:
            self.description = [
                (rs.Fields[i].Name, None, None, None, None, None, None)
                for i in range(rs.Fields.Count)
            ]
            self._n = rs.Fields.Count
        else:
            self.description = []
            self._n = 0

    def fetchall(self) -> list:
        rows = []
        if not self._rs or self._rs.EOF:
            return rows
        while not self._rs.EOF:
            rows.append(tuple(_conv(self._rs.Fields[i].Value)
                               for i in range(self._n)))
            self._rs.MoveNext()
        return rows

    def fetchone(self):
        if not self._rs or self._rs.EOF:
            return None
        row = tuple(_conv(self._rs.Fields[i].Value) for i in range(self._n))
        self._rs.MoveNext()
        return row

    def fetchmany(self, n: int) -> list:
        rows = []
        while not self._rs.EOF and len(rows) < n:
            rows.append(tuple(_conv(self._rs.Fields[i].Value)
                               for i in range(self._n)))
            self._rs.MoveNext()
        return rows


class _EmptyCursor:
    description = [("Resultado", None, None, None, None, None, None)]
    def fetchall(self):  return [("Comando executado com sucesso.",)]
    def fetchone(self):  return ("Comando executado com sucesso.",)
    def fetchmany(self, n): return self.fetchall()


# ─────────────────────────────────────────────────────────────
#  CONEXÃO MDB  (ADO nativo → pyodbc como fallback)
# ─────────────────────────────────────────────────────────────

class MDBConnection:
    """
    Abre arquivos MDB/ACCDB usando:
      1. Windows COM / ADODB  (sem driver ODBC — usa Jet/ACE nativo do Windows)
      2. pyodbc               (fallback, precisa do driver ODBC do Access)
    """

    # OLE DB providers em ordem de preferência
    ADO_PROVIDERS = [
        "Microsoft.ACE.OLEDB.16.0",   # Office 2016+ / 64-bit
        "Microsoft.ACE.OLEDB.12.0",   # Office 2007+ / Access Engine
        "Microsoft.Jet.OLEDB.4.0",    # Jet 4.0 — incluso no Windows (MDAC)
    ]

    ODBC_DRIVERS = [
        "{Microsoft Access Driver (*.mdb, *.accdb)}",
        "{Microsoft Access Driver (*.mdb)}",
    ]

    def __init__(self, filepath: str):
        self.filepath  = filepath
        self._conn     = None
        self._backend  = None   # 'ado' ou 'odbc'
        self._provider = None
        self._connect()

    # ── conexão ──────────────────────────────────────────────

    def _connect(self):
        # 1. Tentar COM / ADODB (sem driver ODBC)
        if HAS_WIN32COM:
            for provider in self.ADO_PROVIDERS:
                try:
                    conn = _win32com.Dispatch("ADODB.Connection")
                    conn.Open(
                        f"Provider={provider};"
                        f"Data Source={self.filepath};"
                        "Mode=Read;"
                    )
                    self._conn     = conn
                    self._backend  = "ado"
                    self._provider = provider
                    return
                except Exception:
                    pass

        # 2. Fallback: pyodbc
        if HAS_PYODBC:
            for drv in self.ODBC_DRIVERS:
                try:
                    cs = f"DRIVER={drv};DBQ={self.filepath};ExtendedAnsiSQL=1;"
                    self._conn    = pyodbc.connect(cs, autocommit=True)
                    self._backend = "odbc"
                    return
                except Exception:
                    pass

        raise RuntimeError(
            "Não foi possível conectar ao arquivo MDB.\n\n"
            "Instale o pywin32 (recomendado, sem driver ODBC):\n"
            "  pip install pywin32\n\n"
            "Ou instale o Access Database Engine (driver ODBC):\n"
            "  https://www.microsoft.com/download/details.aspx?id=54920"
        )

    def backend_info(self) -> str:
        if self._backend == "ado":
            return f"ADO  /  {self._provider}"
        return "ODBC  /  pyodbc"

    # ── API pública ──────────────────────────────────────────

    def get_tables(self) -> list:
        return self._ado_tables() if self._backend == "ado" else self._odbc_tables()

    def get_columns(self, table: str) -> list:
        return self._ado_columns(table) if self._backend == "ado" else self._odbc_columns(table)

    def get_primary_keys(self, table: str) -> list:
        return self._ado_pks(table) if self._backend == "ado" else self._odbc_pks(table)

    def execute(self, sql: str):
        return self._ado_execute(sql) if self._backend == "ado" else self._odbc_execute(sql)

    def get_page(self, table: str, page: int, page_size: int):
        return self._ado_page(table, page, page_size) if self._backend == "ado" \
               else self._odbc_page(table, page, page_size)

    def count(self, table: str) -> int:
        try:
            cur = self.execute(f"SELECT COUNT(*) FROM [{table}]")
            row = cur.fetchone()
            return int(row[0]) if row else 0
        except Exception:
            return -1

    def close(self):
        if self._conn:
            try:
                self._conn.Close() if self._backend == "ado" else self._conn.close()
            except Exception:
                pass
            self._conn = None

    # ── backend ADO ──────────────────────────────────────────

    def _ado_tables(self) -> list:
        adSchemaTables = 20
        rs = self._conn.OpenSchema(adSchemaTables)
        tables = []
        while not rs.EOF:
            ttype = rs.Fields["TABLE_TYPE"].Value
            tname = rs.Fields["TABLE_NAME"].Value
            if ttype == "TABLE" and not tname.startswith("MSys"):
                tables.append(tname)
            rs.MoveNext()
        rs.Close()
        return sorted(tables)

    def _ado_columns(self, table: str) -> list:
        adSchemaColumns = 4
        rs = self._conn.OpenSchema(adSchemaColumns, [None, None, table])
        cols = []
        while not rs.EOF:
            nullable = rs.Fields["IS_NULLABLE"].Value
            if isinstance(nullable, str):
                nullable = nullable.upper() == "YES"
            size = rs.Fields["CHARACTER_MAXIMUM_LENGTH"].Value
            cols.append({
                "name":          rs.Fields["COLUMN_NAME"].Value,
                "type":          _ado_type(rs.Fields["DATA_TYPE"].Value),
                "size":          int(size) if size is not None else None,
                "nullable":      bool(nullable),
                "decimal_digits": rs.Fields["NUMERIC_SCALE"].Value,
            })
            rs.MoveNext()
        rs.Close()
        return cols

    def _ado_pks(self, table: str) -> list:
        try:
            rs = self._conn.OpenSchema(28, [None, None, table])  # adSchemaPrimaryKeys
            pks = []
            while not rs.EOF:
                pks.append(rs.Fields["COLUMN_NAME"].Value)
                rs.MoveNext()
            rs.Close()
            return pks
        except Exception:
            return []

    def _ado_execute(self, sql: str):
        try:
            rs, _ = self._conn.Execute(sql)
            # rs.State == 1 → adStateOpen (é um SELECT com resultado)
            # rs.Fields.Count > 0 → tem colunas (descarta comandos DML)
            if rs is not None and rs.State == 1 and rs.Fields.Count > 0:
                return _ADOCursor(rs)
            return _EmptyCursor()
        except Exception as exc:
            raise RuntimeError(str(exc)) from exc

    def _ado_page(self, table: str, page: int, page_size: int):
        total = self.count(table)

        rs, _ = self._conn.Execute(f"SELECT * FROM [{table}]")
        if rs is None or rs.State != 1 or rs.EOF:
            return [], [], 0

        cols = [rs.Fields[i].Name for i in range(rs.Fields.Count)]
        n    = len(cols)

        # Avançar até o offset da página
        offset  = page * page_size
        skipped = 0
        while skipped < offset and not rs.EOF:
            rs.MoveNext()
            skipped += 1

        # Coletar linhas da página
        rows = []
        while not rs.EOF and len(rows) < page_size:
            rows.append(tuple(_conv(rs.Fields[i].Value) for i in range(n)))
            rs.MoveNext()

        rs.Close()
        return cols, rows, total

    # ── backend ODBC ─────────────────────────────────────────

    def _odbc_tables(self) -> list:
        cur = self._conn.cursor()
        return sorted(
            r.table_name for r in cur.tables(tableType="TABLE")
            if not r.table_name.startswith("MSys")
        )

    def _odbc_columns(self, table: str) -> list:
        cur = self._conn.cursor()
        return [
            {"name": c.column_name, "type": c.type_name,
             "size": c.column_size, "nullable": bool(c.nullable),
             "decimal_digits": c.decimal_digits}
            for c in cur.columns(table=table)
        ]

    def _odbc_pks(self, table: str) -> list:
        cur = self._conn.cursor()
        try:
            return [pk.column_name for pk in cur.primaryKeys(table=table)]
        except Exception:
            return []

    def _odbc_execute(self, sql: str):
        cur = self._conn.cursor()
        cur.execute(sql)
        return cur

    def _odbc_page(self, table: str, page: int, page_size: int):
        total  = self.count(table)
        offset = page * page_size
        cur    = self._conn.cursor()
        cur.execute(f"SELECT * FROM [{table}]")
        cols = [d[0] for d in cur.description]
        for _ in range(offset):
            if not cur.fetchone():
                break
        rows = cur.fetchmany(page_size)
        return cols, rows, total


# ─────────────────────────────────────────────────────────────
#  PAINEL DE NAVEGAÇÃO
# ─────────────────────────────────────────────────────────────

class NavigationPane(ttk.Frame):
    def __init__(self, parent, callbacks=None, **kw):
        super().__init__(parent, **kw)
        self.callbacks = callbacks or {}
        self.db = None
        self._build()

    def _build(self):
        hdr = tk.Frame(self, bg="#2B579A", height=28)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(
            hdr, text="Todos os Objetos", bg="#2B579A", fg="white",
            font=("Segoe UI", 9, "bold"), anchor="w"
        ).pack(fill="x", padx=8, pady=4)

        srch = ttk.Frame(self)
        srch.pack(fill="x", padx=4, pady=4)
        self._sv = tk.StringVar()
        self._sv.trace_add("write", self._filter)
        ttk.Entry(srch, textvariable=self._sv).pack(fill="x")

        tf = ttk.Frame(self)
        tf.pack(fill="both", expand=True)

        self.tree = ttk.Treeview(tf, show="tree", selectmode="browse")
        vs = ttk.Scrollbar(tf, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vs.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vs.pack(side="right", fill="y")

        self.tree.tag_configure("section",
            font=("Segoe UI", 9, "bold"), foreground="#2B579A")
        self.tree.tag_configure("table")
        self.tree.tag_configure("newq", foreground="#666666")

        self.tree.bind("<Double-1>", self._dbl)
        self.tree.bind("<Button-3>", self._rclick)

        self._ctx = tk.Menu(self, tearoff=0)
        self._ctx.add_command(label="Abrir",
            command=lambda: self._open("datasheet"))
        self._ctx.add_command(label="Modo Design",
            command=lambda: self._open("design"))

        self._tables_node = None
        self._all_tables = []

    def load(self, db: MDBConnection):
        self.db = db
        self.tree.delete(*self.tree.get_children())
        self._all_tables = db.get_tables()

        self._tables_node = self.tree.insert(
            "", "end", text="  Tabelas", open=True, tags=["section"])
        for t in self._all_tables:
            self.tree.insert(self._tables_node, "end",
                text=f"  {t}", values=[t, "table"], tags=["table"])

        qnode = self.tree.insert(
            "", "end", text="  Consultas", open=True, tags=["section"])
        self.tree.insert(qnode, "end",
            text="  + Nova Consulta...",
            values=["__new__", "query"], tags=["newq"])

    def _filter(self, *_):
        term = self._sv.get().lower()
        if not self._tables_node:
            return
        for child in self.tree.get_children(self._tables_node):
            name = self.tree.item(child, "values")
            if name:
                txt = name[0].lower()
                if term in txt:
                    self.tree.reattach(child, self._tables_node, "end")
                else:
                    self.tree.detach(child)

    def _dbl(self, _event):
        sel = self.tree.selection()
        if not sel:
            return
        vals = self.tree.item(sel[0], "values")
        if not vals:
            return
        name, kind = vals[0], vals[1]
        if kind == "table" and "open_table" in self.callbacks:
            self.callbacks["open_table"](name, "datasheet")
        elif kind == "query" and name == "__new__":
            cb = self.callbacks.get("new_query")
            if cb:
                cb()

    def _rclick(self, event):
        row = self.tree.identify_row(event.y)
        if row:
            self.tree.selection_set(row)
            vals = self.tree.item(row, "values")
            if vals and vals[1] == "table":
                self._ctx.post(event.x_root, event.y_root)

    def _open(self, mode):
        sel = self.tree.selection()
        if not sel:
            return
        vals = self.tree.item(sel[0], "values")
        if vals and vals[1] == "table":
            cb = self.callbacks.get("open_table")
            if cb:
                cb(vals[0], mode)


# ─────────────────────────────────────────────────────────────
#  PLANILHA DE DADOS
# ─────────────────────────────────────────────────────────────

class DatasheetView(ttk.Frame):
    PAGE = 200

    def __init__(self, parent, db: MDBConnection, table: str, **kw):
        super().__init__(parent, **kw)
        self.db = db
        self.table = table
        self._page = 0
        self._total = 0
        self._build()
        self._load()

    def _build(self):
        # Navigation toolbar
        nav = ttk.Frame(self)
        nav.pack(fill="x", padx=4, pady=2)

        ttk.Button(nav, text="|◄", width=3, command=self._first).pack(side="left")
        ttk.Button(nav, text="◄",  width=3, command=self._prev ).pack(side="left")

        self._recvar = tk.StringVar(value="1")
        ttk.Label(nav, text=" Reg: ").pack(side="left")
        re = ttk.Entry(nav, textvariable=self._recvar, width=7)
        re.pack(side="left")
        re.bind("<Return>", self._goto)
        self._totvar = tk.StringVar(value="?")
        ttk.Label(nav, text=" de ").pack(side="left")
        ttk.Label(nav, textvariable=self._totvar).pack(side="left")

        ttk.Button(nav, text="►",  width=3, command=self._next ).pack(side="left", padx=(4,0))
        ttk.Button(nav, text="►|", width=3, command=self._last ).pack(side="left")

        self._statusvar = tk.StringVar()
        ttk.Label(nav, textvariable=self._statusvar, foreground="#555").pack(
            side="right", padx=8)

        # Grid
        gf = ttk.Frame(self)
        gf.pack(fill="both", expand=True)

        self.tree = ttk.Treeview(gf, show="headings")
        vs = ttk.Scrollbar(gf, orient="vertical",   command=self.tree.yview)
        hs = ttk.Scrollbar(gf, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        gf.rowconfigure(0, weight=1)
        gf.columnconfigure(0, weight=1)

        self.tree.tag_configure("odd",  background="#F5F8FF")
        self.tree.tag_configure("even", background="white")

    def _load(self):
        try:
            cols, rows, total = self.db.get_page(self.table, self._page, self.PAGE)
            self._total = total
            self._totvar.set(str(total))

            self.tree["columns"] = cols
            for c in cols:
                self.tree.heading(c, text=c, anchor="w",
                    command=lambda col=c: self._sort(col))
                width = max(len(c) * 9, 80)
                self.tree.column(c, width=min(width, 200), minwidth=40, anchor="w")

            self.tree.delete(*self.tree.get_children())
            for i, row in enumerate(rows):
                vals = ["" if v is None else str(v) for v in row]
                self.tree.insert("", "end", values=vals,
                    tags=("odd" if i % 2 else "even",))

            offset = self._page * self.PAGE
            self._recvar.set(str(offset + 1) if rows else "0")
            self._statusvar.set(
                f"Pág {self._page+1}  |  {len(rows)} de {total} registros")
        except Exception as exc:
            messagebox.showerror("Erro", str(exc))

    def _sort(self, col):
        data = [(self.tree.set(i, col), i) for i in self.tree.get_children("")]
        try:
            data.sort(key=lambda x: float(x[0]) if x[0] else 0)
        except ValueError:
            data.sort()
        for idx, (_, item) in enumerate(data):
            self.tree.move(item, "", idx)
            self.tree.item(item, tags=("odd" if idx % 2 else "even",))

    def _goto(self, _=None):
        try:
            rec = max(1, int(self._recvar.get()))
            self._page = (rec - 1) // self.PAGE
            self._load()
        except ValueError:
            pass

    def _first(self): self._page = 0; self._load()
    def _last(self):  self._page = max(0,(self._total-1)//self.PAGE); self._load()
    def _prev(self):
        if self._page > 0: self._page -= 1; self._load()
    def _next(self):
        if self._page < (self._total-1)//self.PAGE: self._page += 1; self._load()


# ─────────────────────────────────────────────────────────────
#  MODO DESIGN (ESTRUTURA)
# ─────────────────────────────────────────────────────────────

class DesignView(ttk.Frame):
    def __init__(self, parent, db: MDBConnection, table: str, **kw):
        super().__init__(parent, **kw)
        self.db = db
        self.table = table
        self._build()
        self._load()

    def _build(self):
        ttk.Label(self, text=f"Estrutura: {self.table}",
            font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=6, pady=4)

        top = ttk.Frame(self)
        top.pack(fill="both", expand=True, padx=6)

        cols = ("Nome do Campo", "Tipo de Dados", "Tamanho", "Nulo?", "Chave")
        self.tree = ttk.Treeview(top, columns=cols, show="headings", height=20)
        vs = ttk.Scrollbar(top, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vs.set)

        widths = [160, 130, 80, 70, 60]
        for c, w in zip(cols, widths):
            self.tree.heading(c, text=c, anchor="w")
            self.tree.column(c, width=w, minwidth=50, anchor="w")

        self.tree.tag_configure("pk", font=("Segoe UI", 9, "bold"),
            foreground="#2B579A")
        self.tree.pack(side="left", fill="both", expand=True)
        vs.pack(side="right", fill="y")

        bot = ttk.LabelFrame(self, text="Propriedades do Campo")
        bot.pack(fill="x", padx=6, pady=4)
        self._prop = tk.Text(bot, height=5, state="disabled",
            font=("Consolas", 9), background="#FAFAFA")
        self._prop.pack(fill="x", padx=4, pady=4)

        self.tree.bind("<<TreeviewSelect>>", self._on_sel)

    def _load(self):
        cols = self.db.get_columns(self.table)
        pks  = self.db.get_primary_keys(self.table)
        self.tree.delete(*self.tree.get_children())
        for c in cols:
            is_pk = c["name"] in pks
            self.tree.insert("", "end",
                values=(
                    c["name"], c["type"],
                    str(c["size"]) if c["size"] else "",
                    "Sim" if c["nullable"] else "Não",
                    "PK" if is_pk else "",
                ),
                tags=("pk",) if is_pk else ())

    def _on_sel(self, _):
        sel = self.tree.selection()
        if not sel:
            return
        v = self.tree.item(sel[0], "values")
        self._prop.configure(state="normal")
        self._prop.delete("1.0", "end")
        self._prop.insert("end",
            f"Nome:        {v[0]}\n"
            f"Tipo:        {v[1]}\n"
            f"Tamanho:     {v[2]}\n"
            f"Aceita Nulo: {v[3]}\n"
            f"Chave:       {v[4]}"
        )
        self._prop.configure(state="disabled")


# ─────────────────────────────────────────────────────────────
#  TABLE BOX (canvas QBE)
# ─────────────────────────────────────────────────────────────

class TableBox:
    ROW_H   = 22
    HDR_H   = 26
    WIDTH   = 160
    PADDING = 6

    def __init__(self, canvas: tk.Canvas, name: str, columns,
                 x: int, y: int, on_field_dbl=None, on_field_drag_start=None):
        self.canvas = canvas
        self.name   = name
        self.columns = columns
        self.x, self.y = x, y
        self.on_field_dbl        = on_field_dbl
        self.on_field_drag_start = on_field_drag_start
        self._ids: list[int] = []
        self._drag = {"x": 0, "y": 0}
        self._draw()

    # ── drawing ──────────────────────────────────────────────

    def _draw(self):
        h = self.HDR_H + len(self.columns) * self.ROW_H + self.PADDING
        x, y, w = self.x, self.y, self.WIDTH
        tag = f"tbox_{self.name}"

        # shadow
        s = self.canvas.create_rectangle(
            x+3, y+3, x+w+3, y+h+3,
            fill="#AAAAAA", outline="", tags=[tag, "shadow"])
        # body
        b = self.canvas.create_rectangle(
            x, y, x+w, y+h,
            fill="white", outline="#666666", width=1, tags=[tag])
        # header rect
        hr = self.canvas.create_rectangle(
            x, y, x+w, y+self.HDR_H,
            fill="#2B579A", outline="", tags=[tag, "hdr"])
        # header text
        ht = self.canvas.create_text(
            x+w//2, y+self.HDR_H//2,
            text=self.name, fill="white",
            font=("Segoe UI", 9, "bold"), tags=[tag, "hdr"])

        self._ids = [s, b, hr, ht]
        self.field_data = []   # (col_name, bg_id, txt_id, abs_y)

        for i, col in enumerate(self.columns):
            fy  = y + self.HDR_H + i * self.ROW_H + 2
            ftag = f"field_{self.name}_{col['name']}"
            bg_color = "white" if i % 2 == 0 else "#F0F4FF"

            bg = self.canvas.create_rectangle(
                x+1, fy, x+w-1, fy+self.ROW_H,
                fill=bg_color, outline="", tags=[tag, ftag])
            tx = self.canvas.create_text(
                x+8, fy+self.ROW_H//2,
                text=col["name"], fill="#111111",
                font=("Segoe UI", 9), anchor="w", tags=[tag, ftag])

            self.field_data.append((col["name"], bg, tx, fy, bg_color))
            self._ids += [bg, tx]

            cn = col["name"]
            self.canvas.tag_bind(ftag, "<Double-1>",
                lambda e, tn=self.name, fn=cn: self._dbl(tn, fn))
            self.canvas.tag_bind(ftag, "<Enter>",
                lambda e, bid=bg: self.canvas.itemconfig(bid, fill="#CCE4FF"))
            self.canvas.tag_bind(ftag, "<Leave>",
                lambda e, bid=bg, bc=bg_color: self.canvas.itemconfig(bid, fill=bc))
            self.canvas.tag_bind(ftag, "<ButtonPress-1>",
                lambda e, tn=self.name, fn=cn: self._drag_start_field(e, tn, fn))

        # drag on header — use per-table tag to avoid cross-table conflicts
        hdrtag = f"hdr_{self.name}"
        self.canvas.itemconfig(hr, tags=[tag, hdrtag])
        self.canvas.itemconfig(ht, tags=[tag, hdrtag])
        self.canvas.tag_bind(hdrtag, "<ButtonPress-1>", self._drag_start_box)
        self.canvas.tag_bind(tag,    "<B1-Motion>",     self._drag_move)
        self.canvas.tag_bind(tag,    "<ButtonRelease-1>", self._drag_end)

    def _dbl(self, tname, fname):
        if self.on_field_dbl:
            self.on_field_dbl(tname, fname)

    def _drag_start_box(self, event):
        self._drag["x"] = event.x
        self._drag["y"] = event.y
        self._drag["mode"] = "box"

    def _drag_start_field(self, event, tname, fname):
        self._drag["x"] = event.x
        self._drag["y"] = event.y
        self._drag["mode"] = "field"
        if self.on_field_drag_start:
            self.on_field_drag_start(event, tname, fname)

    def _drag_move(self, event):
        if self._drag.get("mode") != "box":
            return
        dx = event.x - self._drag["x"]
        dy = event.y - self._drag["y"]
        for i in self._ids:
            self.canvas.move(i, dx, dy)
        self.x += dx
        self.y += dy
        for idx, (cn, bg, tx, old_y, bc) in enumerate(self.field_data):
            new_y = old_y + dy
            self.field_data[idx] = (cn, bg, tx, new_y, bc)
        self._drag["x"] = event.x
        self._drag["y"] = event.y

    def _drag_end(self, _event):
        self._drag["mode"] = None

    # ── helpers ──────────────────────────────────────────────

    def field_center(self, fname):
        for cn, _, _, fy, _ in self.field_data:
            if cn == fname:
                return (self.x + self.WIDTH // 2,
                        fy + self.ROW_H // 2)
        return None

    def destroy(self):
        for i in self._ids:
            try:
                self.canvas.delete(i)
            except Exception:
                pass


# ─────────────────────────────────────────────────────────────
#  QBE GRID
# ─────────────────────────────────────────────────────────────

class QBEGrid(ttk.Frame):
    """
    Grade QBE (Query By Example).

    Layout do _inner:
      col 0          → rótulos de linha
      col 1          → separador fixo
      col 2, 4, 6…   → widgets de cada campo  (par)
      col 3, 5, 7…   → separadores entre campos (ímpar)

    Cada widget é colocado diretamente em _inner[row, col],
    garantindo alinhamento perfeito com os rótulos externos.
    """

    ROWS  = ["Campo", "Tabela", "Total", "Classif.", "Mostrar", "Critério", "Ou:"]
    SORTS = ["", "Crescente", "Decrescente"]
    AGGS  = ["", "Group By", "Sum", "Avg", "Count", "Min", "Max",
             "First", "Last", "StDev", "Var", "Where", "Expression"]

    ROW_FIELD  = 0
    ROW_TABLE  = 1
    ROW_TOTAL  = 2
    ROW_SORT   = 3
    ROW_SHOW   = 4
    ROW_CRIT   = 5
    ROW_OR     = 6

    def __init__(self, parent, **kw):
        super().__init__(parent, **kw)
        self._fields:   list = []
        self._col_idx:  int  = 0
        self._agg_mode: bool = False
        self._total_label     = None   # referência ao label "Total" externo
        self._sep             = None   # separador vertical
        self._build()

    # ── construção ───────────────────────────────────────────

    def _build(self):
        self._canvas = tk.Canvas(self, bg="#F8F8F8", height=200)
        sb = ttk.Scrollbar(self, orient="horizontal", command=self._canvas.xview)
        self._canvas.configure(xscrollcommand=sb.set)
        self._canvas.pack(fill="both", expand=True)
        sb.pack(fill="x")

        self._inner = ttk.Frame(self._canvas)
        self._canvas.create_window(0, 0, anchor="nw", window=self._inner)
        self._inner.bind("<Configure>",
            lambda e: self._canvas.configure(scrollregion=self._canvas.bbox("all")))

        # Coluna de rótulos
        ROW_COLORS = ["#E8EDF5", "#DDE4F0", "#FFF3CD",   # Total = amarelado
                      "#E8EDF5", "#DDE4F0", "#E8EDF5", "#DDE4F0"]
        for r, lbl in enumerate(self.ROWS):
            bg = ROW_COLORS[r]
            w = tk.Label(self._inner, text=lbl, width=9, anchor="e",
                bg=bg, font=("Segoe UI", 8, "bold"), relief="flat", padx=4)
            w.grid(row=r, column=0, sticky="nsew")
            if r == self.ROW_TOTAL:
                self._total_label = w
                w.grid_remove()   # oculto por padrão

        # Separador vertical
        self._sep = ttk.Separator(self._inner, orient="vertical")
        self._sep.grid(row=0, column=1, rowspan=len(self.ROWS), sticky="ns")

    # ── API pública ──────────────────────────────────────────

    def toggle_aggregation(self, enabled: bool):
        """Mostra ou oculta a linha 'Total' na grade."""
        self._agg_mode = enabled
        if enabled:
            self._total_label.grid(row=self.ROW_TOTAL, column=0, sticky="nsew")
        else:
            self._total_label.grid_remove()
        for fd in self._fields:
            agg_cb = fd["agg_cb"]
            if enabled:
                agg_cb.grid(row=self.ROW_TOTAL, column=fd["col"],
                            sticky="ew", padx=2, pady=1)
                if not fd["agg_v"].get():
                    fd["agg_v"].set("Group By")
            else:
                agg_cb.grid_remove()
        self._refresh_canvas()

    def add_field(self, table: str, field: str):
        """Adiciona um campo à grade QBE — cada widget direto em _inner[row, col]."""
        if any(f["table"] == table and f["field"] == field for f in self._fields):
            return

        self._col_idx += 1
        col = self._col_idx * 2   # colunas pares: 2, 4, 6…

        sort_v = tk.StringVar(value="")
        show_v = tk.BooleanVar(value=True)
        crit_v = tk.StringVar(value="")
        or_v   = tk.StringVar(value="")
        agg_v  = tk.StringVar(value="Group By" if self._agg_mode else "")

        # fd criado antes dos widgets para poder passar ao comando do botão
        fd = dict(table=table, field=field, col=col,
                  sort_v=sort_v, show_v=show_v,
                  crit_v=crit_v, or_v=or_v, agg_v=agg_v)

        # Separador vertical entre colunas
        w_sep = ttk.Separator(self._inner, orient="vertical")
        w_sep.grid(row=0, column=col - 1, rowspan=len(self.ROWS), sticky="ns")

        # ROW_FIELD (0) – cabeçalho com nome do campo + botão ✕
        w_hdr = tk.Frame(self._inner, bg="#D0DCF5")
        w_hdr.grid(row=self.ROW_FIELD, column=col, sticky="nsew", padx=1)
        tk.Label(w_hdr, text=field, bg="#D0DCF5",
            font=("Segoe UI", 8, "bold"), anchor="w", padx=4).pack(side="left")
        ttk.Button(w_hdr, text="✕", width=2,
            command=lambda f=fd: self._remove(f)).pack(side="right", padx=1, pady=1)

        # ROW_TABLE (1) – nome da tabela
        w_table = tk.Label(self._inner, text=table,
            font=("Segoe UI", 8), fg="#555", anchor="w", padx=4)
        w_table.grid(row=self.ROW_TABLE, column=col, sticky="nsew", padx=1, pady=1)

        # ROW_TOTAL (2) – combobox de agregação (oculto por padrão)
        agg_cb = ttk.Combobox(self._inner, textvariable=agg_v,
            values=self.AGGS, width=13, state="readonly")
        agg_cb.grid(row=self.ROW_TOTAL, column=col, sticky="ew", padx=2, pady=1)
        if not self._agg_mode:
            agg_cb.grid_remove()

        # ROW_SORT (3) – classificação
        w_sort = ttk.Combobox(self._inner, textvariable=sort_v,
            values=self.SORTS, width=13, state="readonly")
        w_sort.grid(row=self.ROW_SORT, column=col, sticky="ew", padx=2, pady=1)

        # ROW_SHOW (4) – mostrar
        w_show = ttk.Checkbutton(self._inner, variable=show_v)
        w_show.grid(row=self.ROW_SHOW, column=col, pady=2)

        # ROW_CRIT (5) – critério
        w_crit = ttk.Entry(self._inner, textvariable=crit_v, width=14)
        w_crit.grid(row=self.ROW_CRIT, column=col, sticky="ew", padx=2, pady=1)

        # ROW_OR (6) – ou
        w_or = ttk.Entry(self._inner, textvariable=or_v, width=14)
        w_or.grid(row=self.ROW_OR, column=col, sticky="ew", padx=2, pady=1)

        fd.update(w_sep=w_sep, w_hdr=w_hdr, w_table=w_table, agg_cb=agg_cb,
                  w_sort=w_sort, w_show=w_show, w_crit=w_crit, w_or=w_or)
        self._fields.append(fd)
        self._refresh_canvas()

    _FIELD_WIDGETS = ("w_sep", "w_hdr", "w_table", "agg_cb",
                      "w_sort", "w_show", "w_crit", "w_or")

    def _remove(self, fd):
        if fd in self._fields:
            self._fields.remove(fd)
        for key in self._FIELD_WIDGETS:
            if key in fd:
                fd[key].destroy()
        self._refresh_canvas()

    def clear(self):
        for fd in list(self._fields):
            for key in self._FIELD_WIDGETS:
                if key in fd:
                    fd[key].destroy()
        self._fields.clear()
        self._col_idx = 0
        self._refresh_canvas()

    def _refresh_canvas(self):
        self._inner.update_idletasks()
        self._canvas.configure(scrollregion=self._canvas.bbox("all"))

    # ── geração de SQL ───────────────────────────────────────

    def build_sql(self, tables: list, joins: list) -> str:
        if not self._fields and not tables:
            return ""
        if self._agg_mode:
            return self._build_agg_sql(tables, joins)
        return self._build_simple_sql(tables, joins)

    # ── SQL simples (sem agregação) ───────────────────────────

    def _build_simple_sql(self, tables: list, joins: list) -> str:
        shown = [f for f in self._fields if f["show_v"].get()]
        sel   = ", ".join(f'[{f["table"]}].[{f["field"]}]' for f in shown) or "*"

        used = list(dict.fromkeys([f["table"] for f in self._fields] + tables))
        if not used:
            return ""

        sql  = f"SELECT {sel}\nFROM [{used[0]}]"
        sql += self._join_clause(joins)
        sql += self._where_clause(self._fields)
        sql += self._order_clause(self._fields)
        return sql

    # ── SQL com agregação (GROUP BY) ──────────────────────────

    def _build_agg_sql(self, tables: list, joins: list) -> str:
        sel_parts   = []
        group_parts = []
        where_agg   = []   # campos com agg="Where" só vão pro WHERE

        for f in self._fields:
            fref = f'[{f["table"]}].[{f["field"]}]'
            agg  = f["agg_v"].get().strip()
            show = f["show_v"].get()

            if agg == "Where":
                where_agg.append(f)           # usado no WHERE, não no SELECT
                continue
            if agg == "Expression":
                crit = f["crit_v"].get().strip()
                if show and crit:
                    alias = f["field"].replace(" ", "_")
                    sel_parts.append(f'{crit} AS [{alias}]')
                continue

            fn = agg if agg not in ("", "Group By") else None
            if fn:
                alias = f'{fn}_{f["field"]}'.replace(" ", "_")
                expr  = f'{fn.upper()}({fref}) AS [{alias}]'
                if show:
                    sel_parts.append(expr)
            else:
                # Group By — vai para SELECT e GROUP BY
                if show:
                    sel_parts.append(fref)
                group_parts.append(fref)

        if not sel_parts:
            sel_parts = ["COUNT(*) AS [Total]"]

        used = list(dict.fromkeys([f["table"] for f in self._fields] + tables))
        if not used:
            return ""

        sql  = "SELECT " + ", ".join(sel_parts)
        sql += f"\nFROM [{used[0]}]"
        sql += self._join_clause(joins)

        # WHERE combina critérios normais + campos marcados como "Where"
        all_where_fields = [f for f in self._fields
                            if f["agg_v"].get() != "Where"] + where_agg
        sql += self._where_clause(all_where_fields)

        if group_parts:
            sql += "\nGROUP BY " + ", ".join(group_parts)

        # HAVING: critérios de campos com função de agregação
        having_parts = []
        for f in self._fields:
            agg  = f["agg_v"].get().strip()
            crit = f["crit_v"].get().strip()
            if agg and agg not in ("", "Group By", "Where", "Expression") and crit:
                fref = f'[{f["table"]}].[{f["field"]}]'
                having_parts.append(_crit_expr(f'{agg.upper()}({fref})', crit))
        if having_parts:
            sql += "\nHAVING " + " AND ".join(having_parts)

        sql += self._order_clause(self._fields)
        return sql

    # ── cláusulas auxiliares ─────────────────────────────────

    def _join_clause(self, joins: list) -> str:
        s = ""
        for j in joins:
            s += (f"\n{j.get('type','INNER')} JOIN [{j['t2']}]"
                  f" ON [{j['t1']}].[{j['f1']}] = [{j['t2']}].[{j['f2']}]")
        return s

    def _where_clause(self, fields: list) -> str:
        where_parts, or_parts = [], []
        for f in fields:
            fref = f'[{f["table"]}].[{f["field"]}]'
            agg  = f.get("agg_v", tk.StringVar()).get().strip() \
                   if "agg_v" in f else ""
            # Critério no WHERE apenas se campo não tem agregação (ou é "Where")
            if agg not in ("Sum","Avg","Count","Min","Max","First","Last","StDev","Var"):
                crit = f["crit_v"].get().strip()
                orv  = f["or_v"].get().strip()
                if crit:
                    where_parts.append(_crit_expr(fref, crit))
                if orv:
                    or_parts.append(_crit_expr(fref, orv))
        s = ""
        if where_parts:
            s = "\nWHERE " + " AND ".join(where_parts)
            if or_parts:
                s += "\n   OR " + " AND ".join(or_parts)
        return s

    def _order_clause(self, fields: list) -> str:
        parts = []
        for f in fields:
            s   = f["sort_v"].get()
            agg = f.get("agg_v", tk.StringVar()).get().strip() \
                  if "agg_v" in f else ""
            if s in ("Crescente", "Decrescente"):
                fref = f'[{f["table"]}].[{f["field"]}]'
                if agg and agg not in ("", "Group By", "Where", "Expression"):
                    fref = f'{agg.upper()}({fref})'
                parts.append(fref + (" ASC" if s == "Crescente" else " DESC"))
        return ("\nORDER BY " + ", ".join(parts)) if parts else ""


def _crit_expr(fref: str, val: str) -> str:
    """Convert criteria string to SQL expression."""
    ops = ("=", "<>", "!=", "<", ">", "<=", ">=", "LIKE", "IS", "IN", "BETWEEN", "NOT")
    upper = val.upper().strip()
    if any(upper.startswith(op) for op in ops):
        return f"{fref} {val}"
    # bare value
    try:
        float(val)
        return f"{fref} = {val}"
    except ValueError:
        escaped = val.replace("'", "''")
        return f"{fref} = '{escaped}'"


# ─────────────────────────────────────────────────────────────
#  QUERY BUILDER (QBE visual)
# ─────────────────────────────────────────────────────────────

class QueryBuilderFrame(ttk.Frame):
    def __init__(self, parent, db: MDBConnection, on_run=None, **kw):
        super().__init__(parent, **kw)
        self.db     = db
        self.on_run = on_run
        self._boxes: dict[str, TableBox] = {}
        self._joins: list[dict] = []
        self._join_line_ids: list[int] = []
        self._join_pending = None   # (table, field, start_xy)
        self._temp_line    = None
        self._build()

    def _build(self):
        # Toolbar
        tb = ttk.Frame(self)
        tb.pack(fill="x", padx=4, pady=2)
        ttk.Button(tb, text="+ Tabela",    command=self._add_table_dlg).pack(side="left", padx=2)
        ttk.Button(tb, text="▶ Executar",  command=self._run           ).pack(side="left", padx=2)
        ttk.Button(tb, text="{ } Ver SQL", command=self._show_sql      ).pack(side="left", padx=2)
        ttk.Button(tb, text="✕ Limpar",    command=self._clear         ).pack(side="left", padx=2)

        ttk.Separator(tb, orient="vertical").pack(side="left", fill="y", padx=6, pady=2)
        self._agg_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            tb, text="∑ Totais",
            variable=self._agg_var,
            command=self._toggle_totals,
        ).pack(side="left", padx=2)

        # PanedWindow vertical
        paned = ttk.PanedWindow(self, orient="vertical")
        paned.pack(fill="both", expand=True)

        # Canvas area
        cf = ttk.LabelFrame(paned, text="Tabelas")
        paned.add(cf, weight=3)

        self._canvas = tk.Canvas(cf, bg="#EAEEF6",
                                  scrollregion=(0, 0, 3000, 2000))
        hs = ttk.Scrollbar(cf, orient="horizontal", command=self._canvas.xview)
        vs = ttk.Scrollbar(cf, orient="vertical",   command=self._canvas.yview)
        self._canvas.configure(xscrollcommand=hs.set, yscrollcommand=vs.set)
        self._canvas.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        cf.rowconfigure(0, weight=1); cf.columnconfigure(0, weight=1)

        self._canvas.bind("<Motion>",          self._canvas_motion)
        self._canvas.bind("<ButtonRelease-1>", self._canvas_release)

        # QBE grid
        qf = ttk.LabelFrame(paned, text="Grade de Consulta (QBE)")
        paned.add(qf, weight=2)
        self._qbe = QBEGrid(qf)
        self._qbe.pack(fill="both", expand=True)

    # ── table management ─────────────────────────────────────

    def _add_table_dlg(self):
        if not self.db:
            return
        avail = [t for t in self.db.get_tables() if t not in self._boxes]
        if not avail:
            messagebox.showinfo("Info", "Todas as tabelas já foram adicionadas.")
            return

        dlg = tk.Toplevel(self)
        dlg.title("Mostrar Tabela")
        dlg.geometry("240x320")
        dlg.transient(self); dlg.grab_set()

        ttk.Label(dlg, text="Tabelas disponíveis:").pack(padx=8, pady=6)
        lb = tk.Listbox(dlg, selectmode="multiple", font=("Segoe UI", 9))
        lb.pack(fill="both", expand=True, padx=8)
        for t in avail:
            lb.insert("end", t)

        def do_add():
            sel = [avail[i] for i in lb.curselection()]
            dlg.destroy()
            for i, t in enumerate(sel):
                x = 20 + i * 180 + len(self._boxes) * 180
                self._add_table(t, max(20, x % 800), 20)

        bf = ttk.Frame(dlg)
        bf.pack(fill="x", padx=8, pady=6)
        ttk.Button(bf, text="Adicionar", command=do_add  ).pack(side="left")
        ttk.Button(bf, text="Fechar",    command=dlg.destroy).pack(side="right")

    def _add_table(self, name: str, x: int, y: int):
        if name in self._boxes:
            return
        cols = self.db.get_columns(name)
        box  = TableBox(
            self._canvas, name, cols, x, y,
            on_field_dbl        = self._qbe.add_field,
            on_field_drag_start = self._field_drag_start,
        )
        self._boxes[name] = box

    # ── join drawing ─────────────────────────────────────────

    def _field_drag_start(self, event, tname, fname):
        box = self._boxes.get(tname)
        if not box:
            return
        pt = box.field_center(fname)
        if pt:
            self._join_pending = (tname, fname, pt)
            if self._temp_line:
                self._canvas.delete(self._temp_line)
            self._temp_line = self._canvas.create_line(
                pt[0], pt[1], pt[0], pt[1],
                fill="#FF6600", width=2, dash=(4, 2), tags=["tempjoin"])

    def _canvas_motion(self, event):
        if self._join_pending and self._temp_line:
            x = self._canvas.canvasx(event.x)
            y = self._canvas.canvasy(event.y)
            sx, sy = self._join_pending[2]
            self._canvas.coords(self._temp_line, sx, sy, x, y)

    def _canvas_release(self, event):
        if not self._join_pending:
            return
        if self._temp_line:
            self._canvas.delete(self._temp_line)
            self._temp_line = None

        x = self._canvas.canvasx(event.x)
        y = self._canvas.canvasy(event.y)

        # Detect which field was released over
        hit_tags = self._canvas.find_overlapping(x-4, y-4, x+4, y+4)
        for item in hit_tags:
            for tag in self._canvas.gettags(item):
                if tag.startswith("field_"):
                    parts = tag.split("_", 2)
                    if len(parts) == 3:
                        _, t2, f2 = parts
                        t1, f1, pt1 = self._join_pending
                        if t1 != t2:
                            self._create_join(t1, f1, t2, f2)
                        break

        self._join_pending = None

    def _create_join(self, t1, f1, t2, f2):
        for j in self._joins:
            if (j["t1"]==t1 and j["f1"]==f1 and
                j["t2"]==t2 and j["f2"]==f2):
                return

        jtype = self._ask_join_type()
        self._joins.append(dict(t1=t1, f1=f1, t2=t2, f2=f2, type=jtype))
        self._redraw_joins()

    def _ask_join_type(self) -> str:
        dlg = tk.Toplevel(self)
        dlg.title("Tipo de Join")
        dlg.geometry("280x180")
        dlg.transient(self); dlg.grab_set()
        result = tk.StringVar(value="INNER")

        ttk.Label(dlg, text="Selecione o tipo de join:",
            font=("Segoe UI", 9, "bold")).pack(pady=10)
        opts = [("INNER JOIN (apenas correspondências)", "INNER"),
                ("LEFT JOIN (todos do lado esquerdo)",   "LEFT"),
                ("RIGHT JOIN (todos do lado direito)",   "RIGHT")]
        for txt, val in opts:
            ttk.Radiobutton(dlg, text=txt, variable=result, value=val).pack(
                anchor="w", padx=20, pady=2)

        def ok():
            dlg.destroy()
        ttk.Button(dlg, text="OK", command=ok).pack(pady=8)
        dlg.wait_window()
        return result.get()

    def _redraw_joins(self):
        for lid in self._join_line_ids:
            self._canvas.delete(lid)
        self._join_line_ids.clear()

        colors = {"INNER": "#2B579A", "LEFT": "#CC6600", "RIGHT": "#007700"}
        for j in self._joins:
            b1 = self._boxes.get(j["t1"])
            b2 = self._boxes.get(j["t2"])
            if not b1 or not b2:
                continue
            p1 = b1.field_center(j["f1"]) or (b1.x+b1.WIDTH//2, b1.y+b1.HDR_H//2)
            p2 = b2.field_center(j["f2"]) or (b2.x+b2.WIDTH//2, b2.y+b2.HDR_H//2)
            color = colors.get(j["type"], "#2B579A")

            lid = self._canvas.create_line(
                p1[0], p1[1], p2[0], p2[1],
                fill=color, width=2, tags=["joinline"],
                arrow="last")
            # label
            mx, my = (p1[0]+p2[0])//2, (p1[1]+p2[1])//2
            lbl = self._canvas.create_text(
                mx, my-8, text=j["type"], fill=color,
                font=("Segoe UI", 7, "bold"), tags=["joinline"])
            self._join_line_ids += [lid, lbl]

    # ── actions ──────────────────────────────────────────────

    def _build_sql(self) -> str:
        return self._qbe.build_sql(list(self._boxes.keys()), self._joins)

    def _run(self):
        sql = self._build_sql()
        if sql and self.on_run:
            self.on_run(sql)

    def _show_sql(self):
        sql = self._build_sql()
        _show_sql_dialog(self, sql)

    def _toggle_totals(self):
        self._qbe.toggle_aggregation(self._agg_var.get())

    def _clear(self):
        for box in self._boxes.values():
            box.destroy()
        self._boxes.clear()
        for lid in self._join_line_ids:
            self._canvas.delete(lid)
        self._join_line_ids.clear()
        self._joins.clear()
        self._qbe.clear()
        self._agg_var.set(False)
        self._qbe.toggle_aggregation(False)


def _show_sql_dialog(parent, sql: str):
    dlg = tk.Toplevel(parent)
    dlg.title("SQL Gerado")
    dlg.geometry("560x320")
    dlg.transient(parent)

    txt = tk.Text(dlg, font=("Consolas", 10), wrap="word")
    txt.pack(fill="both", expand=True, padx=6, pady=6)
    txt.insert("end", sql or "-- (nenhuma query gerada)")

    def copy():
        dlg.clipboard_clear(); dlg.clipboard_append(txt.get("1.0", "end"))
    bf = ttk.Frame(dlg)
    bf.pack(fill="x", padx=6, pady=4)
    ttk.Button(bf, text="Copiar", command=copy     ).pack(side="left")
    ttk.Button(bf, text="Fechar", command=dlg.destroy).pack(side="right")


# ─────────────────────────────────────────────────────────────
#  EDITOR SQL
# ─────────────────────────────────────────────────────────────

_SQL_KW = (
    "SELECT", "FROM", "WHERE", "JOIN", "LEFT", "RIGHT", "INNER", "OUTER",
    "FULL", "CROSS", "ON", "AND", "OR", "NOT", "IN", "LIKE", "IS", "NULL",
    "ORDER", "BY", "GROUP", "HAVING", "DISTINCT", "TOP", "AS", "UNION",
    "ALL", "INSERT", "INTO", "VALUES", "UPDATE", "SET", "DELETE", "COUNT",
    "SUM", "AVG", "MIN", "MAX", "ASC", "DESC", "BETWEEN", "EXISTS",
    "CASE", "WHEN", "THEN", "ELSE", "END", "IIF",
)

class SQLEditorFrame(ttk.Frame):
    def __init__(self, parent, db: MDBConnection, on_run=None, **kw):
        super().__init__(parent, **kw)
        self.db     = db
        self.on_run = on_run
        self._build()

    def _build(self):
        # Toolbar
        tb = ttk.Frame(self)
        tb.pack(fill="x", padx=4, pady=2)
        ttk.Button(tb, text="▶ Executar",  command=self._run  ).pack(side="left", padx=2)
        ttk.Button(tb, text="Limpar",      command=self._clear).pack(side="left", padx=2)
        ttk.Button(tb, text="Copiar SQL",  command=self._copy ).pack(side="left", padx=2)

        # Editor frame
        ef = ttk.Frame(self)
        ef.pack(fill="both", expand=True)

        # Line numbers
        self._ln = tk.Text(ef, width=4, state="disabled",
            font=("Consolas", 11), bg="#F0F0F0", fg="#888",
            relief="flat", cursor="arrow")
        self._ln.pack(side="left", fill="y")

        # Main text area
        self._ed = tk.Text(ef, font=("Consolas", 11),
            wrap="none", undo=True, bg="white", fg="#111",
            insertbackground="#2B579A",
            selectbackground="#CCE4FF",
            padx=4, pady=4)
        vs = ttk.Scrollbar(ef, orient="vertical", command=self._scroll_both)
        hs = ttk.Scrollbar(self, orient="horizontal", command=self._ed.xview)
        self._ed.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)

        self._ed.pack(side="left", fill="both", expand=True)
        vs.pack(side="right", fill="y")
        hs.pack(fill="x", side="bottom")

        self._ed.insert("end", "SELECT *\nFROM [NomeTabela]\nWHERE 1=1")
        self._ed.bind("<KeyRelease>", self._on_key)

        self._setup_tags()
        self._highlight()
        self._update_ln()

    def _scroll_both(self, *args):
        self._ed.yview(*args)
        self._ln.yview(*args)

    def _setup_tags(self):
        self._ed.tag_configure("kw",  foreground="#0033AA",
                                font=("Consolas", 11, "bold"))
        self._ed.tag_configure("str", foreground="#CC0000")
        self._ed.tag_configure("cmt", foreground="#007700",
                                font=("Consolas", 11, "italic"))
        self._ed.tag_configure("num", foreground="#CC6600")
        self._ed.tag_configure("brk", foreground="#888888")

    def _on_key(self, _):
        self._highlight()
        self._update_ln()

    def _highlight(self):
        content = self._ed.get("1.0", "end")
        for tag in ("kw", "str", "cmt", "num", "brk"):
            self._ed.tag_remove(tag, "1.0", "end")

        for kw in _SQL_KW:
            for m in re.finditer(r"\b" + kw + r"\b", content, re.IGNORECASE):
                self._ed.tag_add("kw", f"1.0+{m.start()}c", f"1.0+{m.end()}c")
        for m in re.finditer(r"'[^']*'", content):
            self._ed.tag_add("str", f"1.0+{m.start()}c", f"1.0+{m.end()}c")
        for m in re.finditer(r"--[^\n]*", content):
            self._ed.tag_add("cmt", f"1.0+{m.start()}c", f"1.0+{m.end()}c")
        for m in re.finditer(r"\b\d+(\.\d+)?\b", content):
            self._ed.tag_add("num", f"1.0+{m.start()}c", f"1.0+{m.end()}c")
        for m in re.finditer(r"[\[\]\(\)]", content):
            self._ed.tag_add("brk", f"1.0+{m.start()}c", f"1.0+{m.end()}c")

    def _update_ln(self):
        self._ln.configure(state="normal")
        self._ln.delete("1.0", "end")
        n = int(self._ed.index("end-1c").split(".")[0])
        self._ln.insert("end", "\n".join(str(i) for i in range(1, n + 1)))
        self._ln.configure(state="disabled")

    def _run(self):
        sql = self._ed.get("1.0", "end").strip()
        if sql and self.on_run:
            self.on_run(sql)

    def _clear(self):
        self._ed.delete("1.0", "end")
        self._update_ln()

    def _copy(self):
        self.clipboard_clear()
        self.clipboard_append(self._ed.get("1.0", "end"))

    def set_sql(self, sql: str):
        self._ed.delete("1.0", "end")
        self._ed.insert("end", sql)
        self._highlight()
        self._update_ln()

    def get_sql(self) -> str:
        return self._ed.get("1.0", "end").strip()


# ─────────────────────────────────────────────────────────────
#  GRADE DE RESULTADOS
# ─────────────────────────────────────────────────────────────

class ResultsGrid(ttk.Frame):
    def __init__(self, parent, **kw):
        super().__init__(parent, **kw)
        self._columns: list = []
        self._rows:    list = []
        self._build()

    def _build(self):
        tb = ttk.Frame(self)
        tb.pack(fill="x", padx=4, pady=2)

        self._stvar = tk.StringVar(value="Pronto")
        ttk.Label(tb, textvariable=self._stvar, foreground="#333").pack(side="left", padx=4)
        ttk.Button(tb, text="📊 Exportar Excel",
            command=self._export).pack(side="right", padx=2)
        ttk.Button(tb, text="📋 Copiar CSV",
            command=self._copy_csv).pack(side="right", padx=2)

        gf = ttk.Frame(self)
        gf.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(gf, show="headings")
        vs = ttk.Scrollbar(gf, orient="vertical",   command=self.tree.yview)
        hs = ttk.Scrollbar(gf, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        gf.rowconfigure(0, weight=1); gf.columnconfigure(0, weight=1)
        self.tree.tag_configure("odd",  background="#F0F4FF")
        self.tree.tag_configure("even", background="white")

    def show_results(self, columns, rows):
        self._columns, self._rows = columns, rows
        self.tree["columns"] = columns
        for c in columns:
            sample_max = max((len(str(r[columns.index(c)])) for r in rows[:50]
                               if r[columns.index(c)] is not None), default=0)
            w = min(max(len(c) * 9, sample_max * 7, 60), 220)
            self.tree.heading(c, text=c, anchor="w",
                command=lambda col=c: self._sort(col))
            self.tree.column(c, width=w, minwidth=40, anchor="w")

        self.tree.delete(*self.tree.get_children())
        for i, row in enumerate(rows):
            vals = ["" if v is None else str(v) for v in row]
            self.tree.insert("", "end", values=vals,
                tags=("odd" if i % 2 else "even",))
        self._stvar.set(f"{len(rows)} registro(s)")

    def show_error(self, msg: str):
        self._stvar.set("Erro na consulta")
        self.tree["columns"] = ["Erro"]
        self.tree.heading("Erro", text="Mensagem de Erro")
        self.tree.column("Erro", width=600)
        self.tree.delete(*self.tree.get_children())
        self.tree.insert("", "end", values=[msg])

    def _sort(self, col):
        items = [(self.tree.set(i, col), i) for i in self.tree.get_children("")]
        try:    items.sort(key=lambda x: float(x[0]) if x[0] else -1e99)
        except: items.sort()
        for idx, (_, item) in enumerate(items):
            self.tree.move(item, "", idx)
            self.tree.item(item, tags=("odd" if idx % 2 else "even",))

    def _export(self):
        if not self._columns:
            messagebox.showwarning("Aviso", "Sem dados para exportar.")
            return
        if not HAS_OPENPYXL:
            messagebox.showerror("Erro",
                "openpyxl não instalado.\nExecute: pip install openpyxl")
            return
        path = filedialog.asksaveasfilename(
            title="Salvar como Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx"), ("Todos", "*.*")])
        if not path:
            return
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Resultados"

            hfont  = Font(bold=True, color="FFFFFF")
            hfill  = PatternFill("solid", fgColor="2B579A")
            halign = Alignment(horizontal="center", vertical="center")
            thin   = Border(
                left=Side(style="thin"), right=Side(style="thin"),
                top=Side(style="thin"),  bottom=Side(style="thin"))

            for ci, col in enumerate(self._columns, 1):
                cell = ws.cell(row=1, column=ci, value=col)
                cell.font  = hfont
                cell.fill  = hfill
                cell.alignment = halign
                cell.border = thin

            alt_fill = PatternFill("solid", fgColor="EEF2FF")
            for ri, row in enumerate(self._rows, 2):
                for ci, val in enumerate(row, 1):
                    cell = ws.cell(row=ri, column=ci, value=val)
                    cell.border = thin
                    if ri % 2 == 0:
                        cell.fill = alt_fill

            for col in ws.columns:
                max_len = max(
                    (len(str(c.value)) for c in col if c.value), default=8)
                ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 52)

            ws.freeze_panes = "A2"
            wb.save(path)
            messagebox.showinfo("Exportado", f"Arquivo salvo em:\n{path}")
        except Exception as exc:
            messagebox.showerror("Erro ao exportar", str(exc))

    def _copy_csv(self):
        if not self._columns:
            return
        lines = [";".join(self._columns)]
        for row in self._rows:
            lines.append(";".join("" if v is None else str(v) for v in row))
        self.clipboard_clear()
        self.clipboard_append("\n".join(lines))
        self._stvar.set("CSV copiado!")


# ─────────────────────────────────────────────────────────────
#  JANELA PRINCIPAL
# ─────────────────────────────────────────────────────────────

class DbViewerApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("DbViewer – Leitor de Arquivos MDB")
        self.root.geometry("1280x800")
        self.root.minsize(900, 600)

        self.db: MDBConnection | None = None
        self._open_tabs: dict[str, ttk.Frame] = {}
        self._query_count = 0

        self._style()
        self._build_ui()
        self._build_menu()
        self._check_deps()

    # ── style ────────────────────────────────────────────────

    def _style(self):
        s = ttk.Style()
        for theme in ("vista", "winnative", "xpnative", "clam"):
            if theme in s.theme_names():
                s.theme_use(theme)
                break
        s.configure("TNotebook.Tab", padding=[10, 4], font=("Segoe UI", 9))
        s.configure("Accent.TButton",
            background="#2B579A", foreground="white",
            font=("Segoe UI", 9, "bold"))

    # ── UI ───────────────────────────────────────────────────

    def _build_ui(self):
        # Toolbar
        self._build_toolbar()

        pw = ttk.PanedWindow(self.root, orient="horizontal")
        pw.pack(fill="both", expand=True)

        self._nav = NavigationPane(
            pw,
            callbacks={"open_table": self._open_table,
                       "new_query":  self._new_query},
            width=230,
        )
        pw.add(self._nav, weight=0)

        area = ttk.Frame(pw)
        pw.add(area, weight=1)

        self._nb = ttk.Notebook(area)
        self._nb.pack(fill="both", expand=True)
        self._nb.bind("<<NotebookTabChanged>>", self._on_tab_change)

        self._show_welcome()

        # Status bar
        sb = ttk.Frame(self.root, relief="sunken")
        sb.pack(fill="x", side="bottom")
        self._stvar  = tk.StringVar(value="Pronto  –  Abra um arquivo MDB para começar.")
        self._dbvar  = tk.StringVar(value="")
        ttk.Label(sb, textvariable=self._stvar,  anchor="w").pack(side="left",  padx=6)
        ttk.Label(sb, textvariable=self._dbvar,  anchor="e").pack(side="right", padx=6)

    def _build_toolbar(self):
        tb = tk.Frame(self.root, bg="#F0F0F0", relief="raised", bd=1, height=36)
        tb.pack(fill="x")
        tb.pack_propagate(False)

        def btn(text, cmd, side="left", padx=2):
            b = tk.Button(tb, text=text, command=cmd,
                bg="#F0F0F0", relief="flat", padx=8, pady=3,
                font=("Segoe UI", 9), cursor="hand2",
                activebackground="#DDEEFF")
            b.pack(side=side, padx=padx, pady=3)
            return b

        btn("📂 Abrir MDB",      self._open_file)
        btn("✕ Fechar DB",       self._close_db)
        tk.Frame(tb, width=1, bg="#CCCCCC").pack(side="left", fill="y", padx=4, pady=4)
        btn("🔍 Nova Consulta",  self._new_query)
        btn("{ } Editor SQL",    self._new_sql)
        tk.Frame(tb, width=1, bg="#CCCCCC").pack(side="left", fill="y", padx=4, pady=4)
        btn("▶ Executar",        self._run_active)

    def _build_menu(self):
        m = tk.Menu(self.root)
        self.root.configure(menu=m)

        fm = tk.Menu(m, tearoff=0)
        m.add_cascade(label="Arquivo", menu=fm)
        fm.add_command(label="Abrir MDB…",  accelerator="Ctrl+O", command=self._open_file)
        fm.add_command(label="Fechar",                              command=self._close_db)
        fm.add_separator()
        fm.add_command(label="Sair",        accelerator="Alt+F4",  command=self.root.quit)
        self.root.bind("<Control-o>", lambda _: self._open_file())

        cm = tk.Menu(m, tearoff=0)
        m.add_cascade(label="Criar", menu=cm)
        cm.add_command(label="Nova Consulta (Design)", command=self._new_query)
        cm.add_command(label="Novo Editor SQL",        command=self._new_sql)

        vm = tk.Menu(m, tearoff=0)
        m.add_cascade(label="Exibir", menu=vm)
        vm.add_command(label="Planilha de Dados",
            command=lambda: self._open_active_as("datasheet"))
        vm.add_command(label="Modo Design",
            command=lambda: self._open_active_as("design"))

        tools = tk.Menu(m, tearoff=0)
        m.add_cascade(label="Ferramentas", menu=tools)
        tools.add_command(label="Verificar Backends / Drivers", command=self._check_drivers)
        tools.add_command(label="Instalar Dependências",   command=self._install_deps)

        hm = tk.Menu(m, tearoff=0)
        m.add_cascade(label="Ajuda", menu=hm)
        hm.add_command(label="Sobre DbViewer", command=self._about)

    # ── welcome ──────────────────────────────────────────────

    def _show_welcome(self):
        w = ttk.Frame(self._nb)
        self._nb.add(w, text="  Início  ")

        c = tk.Frame(w, bg="white")
        c.place(relx=.5, rely=.38, anchor="center")

        tk.Label(c, text="DbViewer", bg="white",
            font=("Segoe UI", 32, "bold"),
            fg="#2B579A").pack()
        tk.Label(c, text="Leitor de Arquivos Microsoft Access (MDB/ACCDB)", bg="white",
            font=("Segoe UI", 12), fg="#555").pack(pady=4)

        ttk.Separator(c).pack(fill="x", pady=14)

        ttk.Button(c, text="Abrir Arquivo MDB…",
            command=self._open_file,
            style="Accent.TButton").pack(ipadx=24, ipady=6, pady=4)

        tk.Label(c,
            text="Suporta Access 1.0 / Jet / MDB / ACCDB\n"
                 "Requer: Microsoft Access ODBC Driver (32 ou 64 bit)",
            bg="white", fg="#888", font=("Segoe UI", 9)).pack(pady=6)

    # ── file operations ──────────────────────────────────────

    def _open_file(self):
        path = filedialog.askopenfilename(
            title="Abrir Arquivo de Banco de Dados",
            filetypes=[("Access Database", "*.mdb *.accdb"),
                       ("MDB", "*.mdb"),
                       ("ACCDB", "*.accdb"),
                       ("Todos", "*.*")])
        if path:
            self._load(path)

    def _load(self, path: str):
        if self.db:
            self._close_db()
        self._stvar.set(f"Conectando a {os.path.basename(path)}…")
        self.root.update()
        try:
            self.db = MDBConnection(path)
            self._nav.load(self.db)
            name = os.path.basename(path)
            self.root.title(f"DbViewer  –  {name}")
            self._dbvar.set(f"  {name}  [{self.db.backend_info()}]")
            self._stvar.set(f"Conectado via {self.db.backend_info()}:  {path}")
        except Exception as exc:
            messagebox.showerror("Erro ao Abrir", str(exc))
            self.db = None
            self._stvar.set("Falha ao conectar.")

    def _close_db(self):
        if self.db:
            self.db.close()
            self.db = None
        for key in list(self._open_tabs):
            try:
                self._nb.forget(self._open_tabs[key])
            except Exception:
                pass
        self._open_tabs.clear()
        self._nav.tree.delete(*self._nav.tree.get_children())
        self.root.title("DbViewer – Leitor de Arquivos MDB")
        self._dbvar.set("")
        self._stvar.set("Banco de dados fechado.")

    # ── tab helpers ──────────────────────────────────────────

    def _add_tab(self, frame: ttk.Frame, title: str, key: str):
        self._nb.add(frame, text=f"  {title}  ")
        self._open_tabs[key] = frame
        self._nb.select(frame)

    def _on_tab_change(self, _):
        tab = self._nb.select()
        if not tab:
            return

    # ── open table ───────────────────────────────────────────

    def _open_table(self, table: str, mode: str):
        if not self.db:
            return
        key = f"{table}|{mode}"
        if key in self._open_tabs:
            self._nb.select(self._open_tabs[key])
            return
        if mode == "datasheet":
            frame = DatasheetView(self._nb, self.db, table)
            title = table
        else:
            frame = DesignView(self._nb, self.db, table)
            title = f"{table} [Design]"
        self._add_tab(frame, title, key)

    def _open_active_as(self, mode):
        tab = self._nb.select()
        if not tab or not self.db:
            return
        frame = self.root.nametowidget(tab)
        if isinstance(frame, (DatasheetView, DesignView)):
            self._open_table(frame.table, mode)

    # ── query builder ────────────────────────────────────────

    def _new_query(self):
        if not self.db:
            messagebox.showwarning("Aviso", "Abra um arquivo MDB primeiro.")
            return
        self._query_count += 1
        qnum = self._query_count

        frame = ttk.Frame(self._nb)

        # PanedWindow vertical: parte de cima = abas Design/SQL
        #                        parte de baixo = grade de resultados
        paned = ttk.PanedWindow(frame, orient="vertical")
        paned.pack(fill="both", expand=True)

        inner = ttk.Notebook(paned)
        paned.add(inner, weight=3)

        # ResultsGrid como filho direto do paned (obrigatório para paned.add)
        results = ResultsGrid(paned)
        paned.add(results, weight=2)

        def run(sql: str):
            self._execute_sql(sql, results)

        design_tab = QueryBuilderFrame(inner, self.db, on_run=run)
        inner.add(design_tab, text="  Modo Design  ")

        sql_tab = SQLEditorFrame(inner, self.db, on_run=run)
        inner.add(sql_tab, text="  Modo SQL  ")

        def on_inner_change(_):
            tab_txt = inner.tab(inner.select(), "text").strip()
            if tab_txt == "Modo SQL":
                sql = design_tab._build_sql()
                if sql:
                    sql_tab.set_sql(sql)

        inner.bind("<<NotebookTabChanged>>", on_inner_change)

        self._add_tab(frame, f"Consulta{qnum}", f"query|{qnum}")

    # ── sql editor ───────────────────────────────────────────

    def _new_sql(self):
        if not self.db:
            messagebox.showwarning("Aviso", "Abra um arquivo MDB primeiro.")
            return
        self._query_count += 1
        qnum = self._query_count

        frame = ttk.Frame(self._nb)
        paned = ttk.PanedWindow(frame, orient="vertical")
        paned.pack(fill="both", expand=True)

        # editor e results como filhos diretos do paned
        editor  = SQLEditorFrame(paned, self.db,
            on_run=lambda sql: self._execute_sql(sql, results))
        results = ResultsGrid(paned)

        paned.add(editor,  weight=2)
        paned.add(results, weight=2)

        self._add_tab(frame, f"SQL{qnum}", f"sql|{qnum}")

    # ── run active ───────────────────────────────────────────

    def _run_active(self):
        tab = self._nb.select()
        if not tab:
            return
        # Walk widget tree looking for SQLEditorFrame or QueryBuilderFrame
        w = self.root.nametowidget(tab)
        self._try_run_in(w)

    def _try_run_in(self, widget):
        if isinstance(widget, SQLEditorFrame):
            widget._run()
            return True
        if isinstance(widget, QueryBuilderFrame):
            widget._run()
            return True
        for child in widget.winfo_children():
            if self._try_run_in(child):
                return True
        return False

    # ── execute sql ──────────────────────────────────────────

    def _execute_sql(self, sql: str, results: ResultsGrid):
        if not self.db:
            return
        self._stvar.set("Executando…")
        self.root.update()
        try:
            cur = self.db.execute(sql)
            if cur.description:
                cols = [d[0] for d in cur.description]
                rows = cur.fetchall()
                results.show_results(cols, rows)
                self._stvar.set(f"OK  –  {len(rows)} registro(s)")
            else:
                results.show_results(["Mensagem"], [["Comando executado com sucesso."]])
                self._stvar.set("Comando executado.")
        except Exception as exc:
            results.show_error(str(exc))
            self._stvar.set(f"Erro: {exc}")

    # ── tools ────────────────────────────────────────────────

    def _check_deps(self):
        missing = []
        if not HAS_WIN32COM:  missing.append("pywin32")
        if not HAS_OPENPYXL:  missing.append("openpyxl")
        if missing:
            self._stvar.set(
                f"⚠  Recomendado instalar: {', '.join(missing)}  "
                "– use Ferramentas > Instalar Dependências")

    def _check_drivers(self):
        lines = []

        # ADO / OLE DB providers
        lines.append("── Método primário: Windows COM / ADODB ──")
        if HAS_WIN32COM:
            lines.append("✔  pywin32 instalado (win32com disponível)")
            import winreg
            for provider in MDBConnection.ADO_PROVIDERS:
                try:
                    winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                                   rf"SOFTWARE\Classes\{provider}")
                    lines.append(f"  ✔  {provider}")
                except Exception:
                    try:
                        winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                            rf"SOFTWARE\WOW6432Node\Classes\{provider}")
                        lines.append(f"  ✔  {provider}  (32-bit)")
                    except Exception:
                        lines.append(f"  ✗  {provider}  (não encontrado)")
        else:
            lines.append("✗  pywin32 não instalado  →  pip install pywin32")

        lines.append("")
        lines.append("── Fallback: ODBC ──")
        if HAS_PYODBC:
            odbc_drivers = [d for d in pyodbc.drivers()
                            if "access" in d.lower() or "mdb" in d.lower()]
            if odbc_drivers:
                for d in odbc_drivers:
                    lines.append(f"  ✔  {d}")
            else:
                lines.append("  ✗  Nenhum driver ODBC do Access encontrado")
        else:
            lines.append("  ✗  pyodbc não instalado")

        messagebox.showinfo("Backends Disponíveis", "\n".join(lines))

    def _install_deps(self):
        if not messagebox.askyesno("Instalar",
            "Executar:\n  pip install pywin32 openpyxl\n\nContinuar?"):
            return
        import subprocess
        try:
            subprocess.run(
                [sys.executable, "-m", "pip", "install", "pywin32", "openpyxl"],
                check=True)
            messagebox.showinfo("Sucesso",
                "Instalação concluída!\nReinicie o programa.")
        except subprocess.CalledProcessError as exc:
            messagebox.showerror("Falha", str(exc))

    def _about(self):
        dlg = tk.Toplevel(self.root)
        dlg.title("Sobre DbViewer")
        dlg.geometry("360x220")
        dlg.resizable(False, False)
        dlg.transient(self.root)

        tk.Label(dlg, text="DbViewer", font=("Segoe UI", 22, "bold"),
            fg="#2B579A").pack(pady=12)
        tk.Label(dlg, text="Leitor de arquivos Microsoft Access (MDB/ACCDB)").pack()
        tk.Label(dlg, text="Versão 1.0  –  Python + Tkinter + pyodbc").pack()
        tk.Label(dlg, text="").pack()
        tk.Label(dlg, text="Requer: Microsoft Access ODBC Driver",
            fg="#666").pack()
        tk.Label(dlg, text="(incluído no MS Office ou Access Database Engine)",
            fg="#666").pack()
        ttk.Button(dlg, text="OK", command=dlg.destroy).pack(pady=12)

    # ── run ──────────────────────────────────────────────────

    def run(self):
        self.root.mainloop()


# ─────────────────────────────────────────────────────────────
#  ENTRY POINT
# ─────────────────────────────────────────────────────────────

if __name__ == "__main__":
    app = DbViewerApp()
    app.run()
