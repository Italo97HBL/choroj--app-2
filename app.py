
import streamlit as st
import pandas as pd
import sqlite3
from datetime import datetime, date
from pathlib import Path

APP_TITLE = "Chorojô • Vendas & Estoque"
DB_PATH = Path("data") / "chorojô.db"

def get_conn():
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn

def init_db(conn: sqlite3.Connection):
    conn.execute("""
    CREATE TABLE IF NOT EXISTS products (
        code TEXT PRIMARY KEY,
        name TEXT,
        category TEXT,
        unit_price REAL,
        default_channel TEXT,
        status TEXT,
        notes TEXT
    );
    """)
    conn.execute("""
    CREATE TABLE IF NOT EXISTS movements (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        dt TEXT NOT NULL,
        type TEXT NOT NULL CHECK(type IN ('IN','OUT')),
        code TEXT NOT NULL,
        qty INTEGER NOT NULL CHECK(qty > 0),
        unit_price REAL,
        channel TEXT,
        payment TEXT,
        client TEXT,
        location TEXT,
        obs TEXT,
        FOREIGN KEY(code) REFERENCES products(code) ON UPDATE CASCADE ON DELETE RESTRICT
    );
    """)
    conn.commit()

def upsert_products(conn, df: pd.DataFrame):
    df = df.copy()
    df.columns = [c.strip() for c in df.columns]
    # accept either Portuguese headers or internal ones
    colmap = {
        "CÓDIGO": "code",
        "CODIGO": "code",
        "NOME": "name",
        "FLOR/PLANTA": "category",
        "FLOR": "category",
        "PLANTA": "category",
        "VALOR": "unit_price",
        "CANAL": "default_channel",
        "STATUS": "status",
        "OBS": "notes",
    }
    df = df.rename(columns={k:v for k,v in colmap.items() if k in df.columns})
    for col in ["code","name","category","unit_price","default_channel","status","notes"]:
        if col not in df.columns:
            df[col] = None
    df = df[["code","name","category","unit_price","default_channel","status","notes"]]
    df = df.dropna(subset=["code"])
    df["code"] = df["code"].astype(str).str.strip()
    with conn:
        for _, r in df.iterrows():
            conn.execute("""
            INSERT INTO products(code,name,category,unit_price,default_channel,status,notes)
            VALUES(?,?,?,?,?,?,?)
            ON CONFLICT(code) DO UPDATE SET
                name=COALESCE(excluded.name, products.name),
                category=COALESCE(excluded.category, products.category),
                unit_price=COALESCE(excluded.unit_price, products.unit_price),
                default_channel=COALESCE(excluded.default_channel, products.default_channel),
                status=COALESCE(excluded.status, products.status),
                notes=COALESCE(excluded.notes, products.notes);
            """, (r["code"], r["name"], r["category"], r["unit_price"], r["default_channel"], r["status"], r["notes"]))

def add_movement(conn, dt: datetime, mtype: str, code: str, qty: int,
                 unit_price=None, channel=None, payment=None, client=None, location=None, obs=None):
    code = str(code).strip()
    with conn:
        conn.execute("""
        INSERT INTO movements(dt,type,code,qty,unit_price,channel,payment,client,location,obs)
        VALUES(?,?,?,?,?,?,?,?,?,?)
        """, (dt.isoformat(sep=" ", timespec="seconds"), mtype, code, int(qty), unit_price, channel, payment, client, location, obs))

def get_products(conn):
    return pd.read_sql_query("SELECT * FROM products ORDER BY code;", conn)

def get_movements(conn, limit=None):
    q = "SELECT * FROM movements ORDER BY datetime(dt) DESC"
    if limit:
        q += f" LIMIT {int(limit)}"
    return pd.read_sql_query(q + ";", conn)

def stock_view(conn):
    # current stock = sum(IN) - sum(OUT)
    mv = pd.read_sql_query("""
        SELECT code,
               SUM(CASE WHEN type='IN' THEN qty ELSE 0 END) AS in_qty,
               SUM(CASE WHEN type='OUT' THEN qty ELSE 0 END) AS out_qty
        FROM movements
        GROUP BY code
    """, conn)
    pr = get_products(conn)
    df = pr.merge(mv, on="code", how="left")
    df["in_qty"] = df["in_qty"].fillna(0).astype(int)
    df["out_qty"] = df["out_qty"].fillna(0).astype(int)
    df["qty"] = df["in_qty"] - df["out_qty"]
    return df.sort_values(["status","code"], na_position="last")

def ensure_product_exists(conn, code):
    cur = conn.execute("SELECT 1 FROM products WHERE code=?;", (str(code).strip(),))
    if cur.fetchone() is None:
        raise ValueError(f"Código '{code}' não cadastrado em Produtos.")

def check_stock_available(conn, code, qty):
    df = stock_view(conn)
    row = df[df["code"] == str(code).strip()]
    current = int(row["qty"].iloc[0]) if len(row) else 0
    return current >= int(qty), current

def import_from_excel(conn, uploaded):
    xl = pd.ExcelFile(uploaded)
    sheet_names = xl.sheet_names
    # products from ESTOQUE
    if "ESTOQUE" in sheet_names:
        estoque = pd.read_excel(uploaded, sheet_name="ESTOQUE")
        upsert_products(conn, estoque)
        # also treat QUANTIDADE as opening stock (IN)
        if "CÓDIGO" in estoque.columns and "QUANTIDADE" in estoque.columns:
            tmp = estoque[["CÓDIGO","QUANTIDADE"]].dropna()
            tmp["CÓDIGO"] = tmp["CÓDIGO"].astype(str).str.strip()
            tmp["QUANTIDADE"] = pd.to_numeric(tmp["QUANTIDADE"], errors="coerce").fillna(0).astype(int)
            for _, r in tmp.iterrows():
                if r["QUANTIDADE"] > 0:
                    ensure_product_exists(conn, r["CÓDIGO"])
                    add_movement(conn, datetime.now(), "IN", r["CÓDIGO"], int(r["QUANTIDADE"]), obs="Importação inicial (planilha)")
    # sales from VENDAS
    if "VENDAS" in sheet_names:
        vendas = pd.read_excel(uploaded, sheet_name="VENDAS")
        if len(vendas) > 0 and "CÓDIGO" in vendas.columns:
            # Each sale row becomes an OUT movement of qty=1 by default (can be edited later)
            for _, r in vendas.iterrows():
                code = r.get("CÓDIGO")
                if pd.isna(code):
                    continue
                code = str(int(code)) if isinstance(code, float) and code.is_integer() else str(code)
                code = code.strip()
                # Ensure product exists
                if conn.execute("SELECT 1 FROM products WHERE code=?;", (code,)).fetchone() is None:
                    # create minimal product
                    with conn:
                        conn.execute("INSERT OR IGNORE INTO products(code,name,category,unit_price,default_channel,status,notes) VALUES(?,?,?,?,?,?,?)",
                                     (code, r.get("NOME"), None, r.get("VALOR"), r.get("CANAL"), None, "Importado de VENDAS"))
                dt = r.get("DATA")
                if pd.isna(dt):
                    dt = datetime.now()
                elif isinstance(dt, pd.Timestamp):
                    dt = dt.to_pydatetime()
                add_movement(conn, dt, "OUT", code, 1,
                             unit_price=r.get("VALOR"),
                             channel=r.get("CANAL"),
                             payment=r.get("PAGAMENTO"),
                             client=r.get("CLIENTE"),
                             location=r.get("LOCAL"),
                             obs="Importado de VENDAS")
    return sheet_names

def export_to_excel(conn, out_path: Path):
    st_df = stock_view(conn)
    mv = get_movements(conn)
    # Build ESTOQUE like original, but with useful fields
    estoque = st_df.rename(columns={
        "code":"CÓDIGO",
        "qty":"QUANTIDADE",
        "name":"NOME",
        "category":"FLOR/PLANTA",
        "unit_price":"VALOR",
        "default_channel":"CANAL",
        "status":"STATUS",
        "notes":"OBS",
    })[["CÓDIGO","QUANTIDADE","NOME","FLOR/PLANTA","VALOR","CANAL","STATUS","OBS"]]
    vendas = mv[mv["type"]=="OUT"].copy()
    vendas["DATA"] = pd.to_datetime(vendas["dt"])
    vendas = vendas.rename(columns={
        "code":"CÓDIGO",
        "channel":"CANAL",
        "unit_price":"VALOR",
        "payment":"PAGAMENTO",
        "client":"CLIENTE",
        "location":"LOCAL",
        "obs":"OBS"
    })
    # include product name
    prod = get_products(conn)[["code","name"]].rename(columns={"code":"CÓDIGO","name":"NOME"})
    vendas["CÓDIGO"] = vendas["code"]
    vendas = vendas.merge(prod, on="CÓDIGO", how="left")
    vendas = vendas[["DATA","CÓDIGO","NOME","CANAL","VALOR","PAGAMENTO","CLIENTE","LOCAL","OBS"]]
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        estoque.to_excel(writer, sheet_name="ESTOQUE", index=False)
        vendas.to_excel(writer, sheet_name="VENDAS", index=False)
        mv.to_excel(writer, sheet_name="MOVIMENTAÇÕES", index=False)

def page_header():
    st.set_page_config(page_title=APP_TITLE, layout="wide")
    st.title(APP_TITLE)
    st.caption("Cadastro de produtos + entradas/saídas + relatório de vendas e estoque (baseado na sua planilha).")

def sidebar_nav():
    return st.sidebar.radio("Menu", ["📊 Painel", "📦 Produtos", "➕ Entrada", "💸 Registrar venda", "🧾 Histórico", "⬇️ Importar/Exportar"])

def main():
    page_header()
    conn = get_conn()
    init_db(conn)

    page = sidebar_nav()

    if page == "⬇️ Importar/Exportar":
        st.subheader("Importar da planilha (.xlsx)")
        up = st.file_uploader("Envie sua planilha (ex.: CHOROJÔ - Planilha Geral.xlsx)", type=["xlsx"])
        if up is not None:
            if st.button("Importar agora"):
                try:
                    sheets = import_from_excel(conn, up)
                    st.success(f"Importação concluída. Abas lidas: {', '.join(sheets)}")
                except Exception as e:
                    st.error(str(e))

        st.divider()
        st.subheader("Exportar para Excel")
        if st.button("Gerar arquivo Excel para baixar"):
            out = Path("data") / f"chorojô_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            export_to_excel(conn, out)
            st.download_button("Baixar exportação", data=out.read_bytes(), file_name=out.name, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    elif page == "📦 Produtos":
        st.subheader("Produtos")
        st.write("Cadastre e edite produtos. O **código** é o identificador único.")
        df = get_products(conn)
        edited = st.data_editor(df, num_rows="dynamic", use_container_width=True, key="prod_editor")
        c1, c2 = st.columns([1,1])
        with c1:
            if st.button("Salvar alterações"):
                try:
                    upsert_products(conn, edited)
                    st.success("Produtos atualizados.")
                except Exception as e:
                    st.error(str(e))
        with c2:
            if st.button("Recarregar"):
                st.rerun()

        st.divider()
        st.subheader("Estoque atual por produto")
        st.dataframe(stock_view(conn)[["code","name","category","unit_price","default_channel","status","qty"]], use_container_width=True)

    elif page == "➕ Entrada":
        st.subheader("Entrada de estoque")
        stock = stock_view(conn)
        codes = stock["code"].tolist()
        code = st.selectbox("Produto (código)", options=codes, index=0 if codes else None)
        qty = st.number_input("Quantidade de entrada", min_value=1, step=1, value=1)
        dt = st.date_input("Data", value=date.today())
        channel = st.text_input("Canal (opcional)")
        unit_price = st.number_input("Valor unitário (opcional)", min_value=0.0, step=1.0, value=0.0)
        obs = st.text_input("Observação (opcional)")
        if st.button("Registrar entrada"):
            try:
                ensure_product_exists(conn, code)
                add_movement(conn, datetime.combine(dt, datetime.now().time()), "IN", code, qty,
                             unit_price=(unit_price if unit_price > 0 else None),
                             channel=(channel or None),
                             obs=(obs or None))
                st.success("Entrada registrada.")
            except Exception as e:
                st.error(str(e))

    elif page == "💸 Registrar venda":
        st.subheader("Registrar venda (saída)")
        stock = stock_view(conn)
        stock["label"] = stock["code"] + " — " + stock["name"].fillna("").astype(str)
        options = stock["label"].tolist()
        sel = st.selectbox("Produto", options=options, index=0 if options else None)
        code = sel.split(" — ")[0] if sel else None
        qty = st.number_input("Quantidade vendida", min_value=1, step=1, value=1)
        dt = st.date_input("Data", value=date.today())
        channel = st.text_input("Canal (ex.: Instagram, Feira, Loja)")
        unit_price = st.number_input("Valor (total ou unitário)", min_value=0.0, step=1.0, value=0.0)
        payment = st.text_input("Pagamento (ex.: Pix, Crédito, Dinheiro)")
        client = st.text_input("Cliente (opcional)")
        location = st.text_input("Local (opcional)")
        obs = st.text_input("Obs (opcional)")

        if st.button("Registrar venda"):
            try:
                ensure_product_exists(conn, code)
                ok, current = check_stock_available(conn, code, qty)
                if not ok:
                    st.error(f"Estoque insuficiente. Atual: {current} | Tentativa de saída: {qty}")
                    st.stop()
                add_movement(conn, datetime.combine(dt, datetime.now().time()), "OUT", code, qty,
                             unit_price=(unit_price if unit_price > 0 else None),
                             channel=(channel or None),
                             payment=(payment or None),
                             client=(client or None),
                             location=(location or None),
                             obs=(obs or None))
                st.success("Venda registrada.")
            except Exception as e:
                st.error(str(e))

    elif page == "🧾 Histórico":
        st.subheader("Histórico de movimentações")
        mv = get_movements(conn)
        st.dataframe(mv, use_container_width=True)
        st.caption("Dica: para corrigir um lançamento, exporte, edite e reimporte — ou apague diretamente no banco (avançado).")

    else:  # Painel
        st.subheader("Painel")
        st.write("Resumo rápido de estoque e vendas.")
        st_df = stock_view(conn)
        c1, c2, c3 = st.columns(3)
        c1.metric("Produtos cadastrados", int(st_df["code"].nunique()))
        c2.metric("Itens em estoque (soma)", int(st_df["qty"].clip(lower=0).sum()))
        mv = get_movements(conn)
        total_sales = float(mv.loc[mv["type"]=="OUT","unit_price"].fillna(0).sum()) if len(mv) else 0.0
        c3.metric("Total vendido (somatório do campo VALOR)", f"R$ {total_sales:,.2f}".replace(",", "X").replace(".", ",").replace("X","."))
        st.divider()
        st.dataframe(st_df[["code","name","category","status","qty"]], use_container_width=True)

if __name__ == "__main__":
    main()
