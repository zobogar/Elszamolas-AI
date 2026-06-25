import streamlit as st
import pandas as pd
import numpy as np
from st_aggrid import AgGrid, GridOptionsBuilder, GridUpdateMode, JsCode

st.set_page_config(page_title="Elszámolás AI", page_icon="💼", layout="wide")

INHABER = ["B. Csaba", "B. Roland", "B. Zoltán", "D. Róbert"]
KUERZEL = ["BCS", "BR", "BZ", "DR"]
INHABER_EXCEL = {
    "B. Csaba":  ["B.Csaba",  "B. Csaba",  "BCS"],
    "B. Roland": ["B.Roland", "B. Roland", "BR"],
    "B. Zoltán": ["Bogár Z.", "B. Zoltán", "B.Zoltan", "BZ"],
    "D. Róbert": ["D. Róbert","D.Róbert",  "DR"],
}
# Reverse lookup: excel name -> display name
EXCEL_TO_INHABER = {}
for inh, variants in INHABER_EXCEL.items():
    for v in variants:
        EXCEL_TO_INHABER[v] = inh


# ── Hilfsfunktionen ───────────────────────────────────────────────────────────

def find_header_row(df, markers):
    """Findet die Zeile mit den Spaltenüberschriften."""
    for i in range(min(10, len(df))):
        row_vals = df.iloc[i].astype(str).tolist()
        if any(m in row_vals for m in markers):
            return i
    return None


def parse_bank_sheet(df_raw):
    """
    Liest einen Bankauszug-Sheet und gibt einen sauberen DataFrame zurück.
    Erwartet Header-Zeile mit 'Valutanap', 'Partner neve', 'Összeg'.
    """
    header_row = find_header_row(df_raw, ["Valutanap", "Partner neve", "Összeg"])
    if header_row is None:
        return None

    df = df_raw.iloc[header_row:].copy()
    raw_cols = df.iloc[0].astype(str).str.strip().tolist()
    # Doppelte Spaltennamen eindeutig machen
    seen = {}
    unique_cols = []
    for c in raw_cols:
        if c in seen:
            seen[c] += 1
            unique_cols.append(f"{c}.{seen[c]}")
        else:
            seen[c] = 0
            unique_cols.append(c)
    df.columns = unique_cols
    df = df.iloc[1:].reset_index(drop=True)

    # Nur Zeilen mit gültigem Datum / Betrag
    amount_col = next((c for c in df.columns if "Összeg" in c and "nettó" not in c.lower()), None)
    date_col = "Valutanap"
    if amount_col is None or date_col not in df.columns:
        return None

    df = df[pd.to_numeric(df[amount_col], errors="coerce").notna()].copy()
    df = df[df[date_col].astype(str).str.strip().ne("nan")].copy()
    return df


def get_session_elemzes():
    return st.session_state.get("elemzes", pd.DataFrame())


def save_session_elemzes(df):
    st.session_state["elemzes"] = df


# ── Sidebar ────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.title("💼 Elszámolás AI")
    st.markdown("---")
    eur_huf = st.number_input("EUR/HUF árfolyam", value=float(st.session_state.get("eur_huf", 391.29)), step=0.01, format="%.2f")
    st.session_state["eur_huf"] = eur_huf
    st.markdown("---")
    st.caption("Feltöltött bankkivonatok:")
    if "bank_files" in st.session_state and st.session_state["bank_files"]:
        for name in st.session_state["bank_files"].keys():
            st.caption(f"✅ {name}")
    else:
        st.caption("_(még nincs feltöltve)_")


# ── Tabs ───────────────────────────────────────────────────────────────────────
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "🏦 Bankkivonatok feltöltés",
    "📋 Elemzés",
    "📊 Projektvezetés",
    "📑 Összesítő",
    "ℹ️ Súgó",
])


# ══════════════════════════════════════════════════════════════════════════════
# TAB 1 – Bankkivonatok feltöltés
# ══════════════════════════════════════════════════════════════════════════════
with tab1:
    st.header("Bankkivonatok feltöltése")
    st.info(
        "Tölts fel egy vagy több bankkivonat Excel fájlt. "
        "Minden fájlhoz add meg a számla nevét. "
        "A feltöltött adatok az Elemzés fülön szerkeszthetők."
    )

    uploaded_files = st.file_uploader(
        "Excel fájlok kiválasztása (.xlsx)",
        type=["xlsx"],
        accept_multiple_files=True,
        key="bank_uploader",
    )

    if uploaded_files:
        if "bank_files" not in st.session_state:
            st.session_state["bank_files"] = {}

        new_rows = []
        for uf in uploaded_files:
            xl = pd.ExcelFile(uf)
            sheet_choice = st.selectbox(
                f"Sheet kiválasztása — **{uf.name}**",
                xl.sheet_names,
                key=f"sheet_{uf.name}",
            )
            account_name = st.text_input(
                "Számla neve (pl. DVCON Informatika HUF)",
                value=uf.name.replace(".xlsx", ""),
                key=f"acct_{uf.name}",
            )
            df_raw = pd.read_excel(uf, sheet_name=sheet_choice, header=None)
            df_parsed = parse_bank_sheet(df_raw)
            if df_parsed is not None:
                df_parsed["__számla__"] = account_name
                new_rows.append(df_parsed)
                st.success(f"{uf.name}: {len(df_parsed)} sor beolvasva")
                with st.expander("Előnézet"):
                    st.dataframe(df_parsed.head(10), use_container_width=True)
            else:
                st.warning(f"{uf.name}: Nem sikerült beolvasni (ismeretlen formátum)")

        if st.button("➕ Hozzáadás az Elemzéshez", type="primary"):
            if new_rows:
                combined = pd.concat(new_rows, ignore_index=True)
                existing = get_session_elemzes()

                # Közös oszlopok normalizálása
                amount_col = next((c for c in combined.columns if "Összeg" in c and "nettó" not in c.lower()), "Összeg")
                partner_col = next((c for c in combined.columns if "Partner" in c or "partner" in c), None)
                date_col = "Valutanap"

                rows = []
                for _, r in combined.iterrows():
                    try:
                        ossz = float(r.get(amount_col, 0) or 0)
                    except Exception:
                        ossz = 0.0
                    rows.append({
                        "Számla":        r.get("__számla__", ""),
                        "Valutanap":     r.get(date_col, ""),
                        "Partner neve":  r.get(partner_col, "") if partner_col else "",
                        "Összeg":        ossz,
                        "BCS%":          float(r.get("BCS%", 0) or 0),
                        "BR%":           float(r.get("BR%",  0) or 0),
                        "BZ%":           float(r.get("BZ%",  0) or 0),
                        "DR%":           float(r.get("DR%",  0) or 0),
                        "közös%":        float(r.get("közös%", 0) or 0),
                        "típus":         "",
                        "Összeg nettó":  0.0,
                        "Megjegyzés":    "",
                    })

                new_df = pd.DataFrame(rows)
                if not existing.empty:
                    merged = pd.concat([existing, new_df], ignore_index=True)
                else:
                    merged = new_df
                save_session_elemzes(merged)
                st.success(f"{len(new_df)} sor hozzáadva az Elemzéshez!")
                st.rerun()


# ══════════════════════════════════════════════════════════════════════════════
# TAB 2 – Elemzés (szerkeszthető)
# ══════════════════════════════════════════════════════════════════════════════
with tab2:
    st.header("Elemzés")

    # Elemzés Excel feltöltése (opcionális)
    with st.expander("📂 Meglévő Elemzés Excel betöltése (opcionális)"):
        el_file = st.file_uploader(
            "Elemzés Excel (.xlsx) — az összes lapot betölti",
            type=["xlsx"],
            key="elemzes_uploader",
        )
        if el_file and st.button("Betöltés", key="load_elemzes"):
            df_raw = pd.read_excel(el_file, sheet_name="Elemzés", header=1)
            # Sor 0 = valódi fejlécek
            real_headers = df_raw.iloc[0].astype(str).tolist()
            df_raw.columns = real_headers
            df_el = df_raw.iloc[1:].reset_index(drop=True)

            rows = []
            for _, r in df_el.iterrows():
                ossz = r.get("Összeg", 0)
                netto = r.get("Összeg nettó", 0)
                try:
                    ossz = float(ossz)
                except Exception:
                    ossz = 0.0
                try:
                    netto = float(netto)
                except Exception:
                    netto = 0.0

                rows.append({
                    "Számla":       str(r.get("cég", "")),
                    "Valutanap":    r.get("Valutanap", ""),
                    "Partner neve": str(r.get("a Partner neve", "")),
                    "Összeg":       ossz,
                    "BCS%":         float(r.get("BCS%", 0) or 0),
                    "BR%":          float(r.get("BR%",  0) or 0),
                    "BZ%":          float(r.get("BZ%",  0) or 0),
                    "DR%":          float(r.get("DR%",  0) or 0),
                    "közös%":       float(r.get("közös%", 0) or 0),
                    "típus":        str(r.get("típus", "")),
                    "Összeg nettó": netto,
                    "Megjegyzés":   "",
                })
            save_session_elemzes(pd.DataFrame(rows))
            st.success(f"{len(rows)} sor betöltve!")
            st.rerun()

    df_el = get_session_elemzes()

    if df_el.empty:
        st.info("Még nincsenek adatok. Tölts fel bankkivonatokat az első fülön, vagy tölts be egy Elemzés Excel fájlt.")
    else:
        TIPUS_OPTIONS = [
            "", "K bank", "K könyvelés", "K iroda", "K munkabér", "K Robi", "K Zoli",
            "K Csabi", "K Roland", "K Rafu", "B munka", "közös",
        ]

        st.caption("💡 Kattints a fejlécre szűréshez és rendezéshez — mint Excelben. A típus cella szerkeszthető.")

        # AgGrid beállítás
        gb = GridOptionsBuilder.from_dataframe(df_el)
        gb.configure_default_column(
            filter=True,
            sortable=True,
            resizable=True,
            floatingFilter=True,   # szűrőmező közvetlenül a fejléc alatt
            editable=False,
        )
        # Típus: szerkeszthető legördülő
        gb.configure_column("típus", editable=True,
            cellEditor="agSelectCellEditor",
            cellEditorParams={"values": TIPUS_OPTIONS},
            filter="agSetColumnFilter",
        )
        # Számok
        for col in ["Összeg", "Összeg nettó", "BCS összeg", "BR összeg", "BZ összeg", "DR összeg"]:
            if col in df_el.columns:
                gb.configure_column(col, type=["numericColumn", "numberColumnFilter"],
                    valueFormatter="Math.round(value).toLocaleString('hu-HU')")
        for col in ["BCS%", "BR%", "BZ%", "DR%", "közös%"]:
            if col in df_el.columns:
                gb.configure_column(col, type=["numericColumn", "numberColumnFilter"],
                    valueFormatter="(value*100).toFixed(1)+'%'")
        # Dátum
        gb.configure_column("Valutanap", filter="agDateColumnFilter")
        # Sor kijelölés
        gb.configure_selection("multiple", use_checkbox=False)
        gb.configure_grid_options(domLayout="normal")

        grid_resp = AgGrid(
            df_el,
            gridOptions=gb.build(),
            update_mode=GridUpdateMode.VALUE_CHANGED,
            height=500,
            fit_columns_on_grid_load=False,
            allow_unsafe_jscode=True,
            key="elemzes_grid",
        )

        if st.button("💾 Változások mentése", type="primary"):
            updated = grid_resp["data"]
            if updated is not None:
                save_session_elemzes(pd.DataFrame(updated))
                st.success("Mentve!")
                st.rerun()

        # Gyors típus-hozzárendelés a kiválasztott sorokhoz
        with st.expander("⚡ Gyors típus-hozzárendelés"):
            st.caption("Szűrd a táblázatot, majd rendeld hozzá a típust az összes látható sorhoz.")
            quick_tipus = st.selectbox("Típus", TIPUS_OPTIONS, key="quick_tipus")
            col_q1, col_q2 = st.columns(2)
            with col_q1:
                if st.button("Alkalmazás a kiválasztott sorokra"):
                    selected = grid_resp.get("selected_rows")
                    if selected is not None and len(selected) > 0:
                        sel_df = pd.DataFrame(selected)
                        df_updated = df_el.copy()
                        # Egyeztetés Valutanap + Összeg + Partner neve alapján
                        for _, sel_row in sel_df.iterrows():
                            mask = (
                                (df_updated["Valutanap"].astype(str) == str(sel_row.get("Valutanap",""))) &
                                (df_updated["Partner neve"].astype(str) == str(sel_row.get("Partner neve",""))) &
                                (df_updated["Összeg"].astype(str) == str(sel_row.get("Összeg","")))
                            )
                            df_updated.loc[mask, "típus"] = quick_tipus
                        save_session_elemzes(df_updated)
                        st.success(f"{len(sel_df)} sorhoz rendelve: '{quick_tipus}'")
                        st.rerun()
                    else:
                        st.warning("Nincs kijelölt sor. Kattints a sorokra a kijelöléshez.")


# ══════════════════════════════════════════════════════════════════════════════
# TAB 3 – Projektvezetés (automatikus számítás)
# ══════════════════════════════════════════════════════════════════════════════
with tab3:
    st.header("Projektvezetés – Automatikus számítás")

    df_el = get_session_elemzes()

    if df_el.empty:
        st.info("Még nincsenek adatok. Tölts fel és rendeld hozzá a típusokat az Elemzés fülön.")
        st.stop()

    # ── Számítás ────────────────────────────────────────────────────────────
    df_calc = df_el.copy()
    df_calc["Összeg nettó"] = pd.to_numeric(df_calc["Összeg nettó"], errors="coerce").fillna(0)
    df_calc["Összeg"] = pd.to_numeric(df_calc["Összeg"], errors="coerce").fillna(0)

    # Nettó összeg: ha kitöltött, akkor azt vesszük, egyébként Összeg
    df_calc["_netto"] = df_calc["Összeg nettó"].where(
        df_calc["Összeg nettó"].abs() > 0, df_calc["Összeg"]
    )

    is_cost = df_calc["típus"].str.startswith("K", na=False)
    is_profit = df_calc["típus"].str.startswith("B", na=False)
    is_kozos = df_calc["típus"].str.lower() == "közös"

    total_costs = df_calc.loc[is_cost, "_netto"].sum()
    total_revenue = df_calc.loc[is_profit, "_netto"].sum()
    total_kozos = df_calc.loc[is_kozos, "_netto"].sum()
    netto_eredmeny = total_revenue + total_costs + total_kozos  # costs are negative

    projektvezetes_30 = netto_eredmeny * 0.30
    kozos_nyereseg_70 = netto_eredmeny * 0.70

    # Projektvezetes 30% arány: BCS%, BR%, BZ%, DR% súlyozással
    # Ha nincs kitöltve, egyenlő arány
    pct_cols = {"B. Csaba": "BCS%", "B. Roland": "BR%", "B. Zoltán": "BZ%", "D. Róbert": "DR%"}
    weights = {}
    for inh, col in pct_cols.items():
        if col in df_calc.columns:
            w = pd.to_numeric(df_calc.loc[is_profit, col], errors="coerce").fillna(0).sum()
        else:
            w = 0.0
        weights[inh] = w

    total_weight = sum(weights.values())
    if total_weight == 0:
        # Egyenlő arány
        for inh in INHABER:
            weights[inh] = 1.0
        total_weight = 4.0

    # Egyéni összegek
    results = {}
    for inh in INHABER:
        share_30 = projektvezetes_30 * (weights[inh] / total_weight)
        share_70 = kozos_nyereseg_70 / 4
        results[inh] = {
            "Projektvezetés 30%": share_30,
            "Közös nyereség 70%": share_70,
            "Összesen": share_30 + share_70,
        }

    # ── Megjelenítés ─────────────────────────────────────────────────────────
    c1, c2, c3 = st.columns(3)
    c1.metric("Bevétel (B...)", f"{total_revenue:,.0f} HUF")
    c2.metric("Költségek (K...)", f"{total_costs:,.0f} HUF")
    c3.metric("Nettó eredmény", f"{netto_eredmeny:,.0f} HUF")

    st.markdown("---")
    st.subheader("Kifizetendő összegek")

    cols = st.columns(4)
    for i, inh in enumerate(INHABER):
        cols[i].metric(inh, f"{results[inh]['Összesen']:,.0f} HUF")

    st.markdown("---")
    st.subheader("Részletezés")

    detail_rows = []
    for inh in INHABER:
        detail_rows.append({
            "Inhaber": inh,
            "Projektvezetés 30% (HUF)": f"{results[inh]['Projektvezetés 30%']:,.0f}",
            "Közös nyereség 70% (HUF)": f"{results[inh]['Közös nyereség 70%']:,.0f}",
            "Összesen (HUF)":           f"{results[inh]['Összesen']:,.0f}",
        })
    st.dataframe(pd.DataFrame(detail_rows).set_index("Inhaber"), use_container_width=True)

    st.markdown("---")
    st.subheader("Típus szerinti bontás")
    typ_grp = df_calc.groupby("típus")["_netto"].sum().reset_index()
    typ_grp.columns = ["Típus", "Összeg (HUF)"]
    typ_grp = typ_grp.sort_values("Összeg (HUF)")
    typ_grp["Összeg (HUF)"] = typ_grp["Összeg (HUF)"].map(lambda x: f"{x:,.0f}")
    st.dataframe(typ_grp, use_container_width=True)


# ══════════════════════════════════════════════════════════════════════════════
# TAB 4 – Összesítő
# ══════════════════════════════════════════════════════════════════════════════
with tab4:
    st.header("Összesítő")

    df_el = get_session_elemzes()

    if df_el.empty:
        st.info("Még nincsenek adatok. Tölts fel bankkivonatokat az első fülön.")
    else:
        df_sum = df_el.copy()
        for col in ["Összeg", "BCS%", "BR%", "BZ%", "DR%", "közös%", "Összeg nettó"]:
            df_sum[col] = pd.to_numeric(df_sum[col], errors="coerce").fillna(0)

        # Nettó alap: ha Összeg nettó kitöltött, azt vesszük, egyébként Összeg
        df_sum["_alap"] = df_sum["Összeg nettó"].where(
            df_sum["Összeg nettó"].abs() > 0, df_sum["Összeg"]
        )

        # Egyéni összegek kiszámítása: Összeg * X%
        df_sum["BCS összeg"] = df_sum["_alap"] * df_sum["BCS%"]
        df_sum["BR összeg"]  = df_sum["_alap"] * df_sum["BR%"]
        df_sum["BZ összeg"]  = df_sum["_alap"] * df_sum["BZ%"]
        df_sum["DR összeg"]  = df_sum["_alap"] * df_sum["DR%"]
        df_sum["közös összeg"] = df_sum["_alap"] * df_sum["közös%"]

        # ── Összefoglaló táblázat cégek szerint ──────────────────────────────
        st.subheader("Cégek szerinti összefoglaló")

        grp_cols = ["Számla"] if "Számla" in df_sum.columns else []
        if grp_cols:
            grp = df_sum.groupby("Számla").agg(
                Összes_HUF=("_alap", "sum"),
                **{"B. Csaba": ("BCS összeg", "sum")},
                **{"B. Roland": ("BR összeg", "sum")},
                **{"B. Zoltán": ("BZ összeg", "sum")},
                **{"D. Róbert": ("DR összeg", "sum")},
                Közös=("közös összeg", "sum"),
            ).reset_index()
            grp.columns = ["Számla", "Összes (HUF)", "B. Csaba", "B. Roland", "B. Zoltán", "D. Róbert", "Közös"]

            fmt_cols = {c: "{:,.0f}" for c in grp.columns if c != "Számla"}
            st.dataframe(grp.style.format(fmt_cols), use_container_width=True)

            # Végösszeg sor
            totals = grp.select_dtypes(include="number").sum()
            st.markdown("**Végösszeg:**")
            tot_cols = st.columns(5)
            labels = ["Összes (HUF)", "B. Csaba", "B. Roland", "B. Zoltán", "D. Róbert"]
            for i, lbl in enumerate(labels):
                if lbl in totals.index:
                    tot_cols[i].metric(lbl, f"{totals[lbl]:,.0f} HUF")

        # ── Tagok szerinti összefoglaló ───────────────────────────────────────
        st.markdown("---")
        st.subheader("Tagok szerinti összefoglaló")

        inh_cols = st.columns(4)
        for i, (inh, pct_col, sum_col) in enumerate([
            ("B. Csaba",  "BCS%", "BCS összeg"),
            ("B. Roland", "BR%",  "BR összeg"),
            ("B. Zoltán", "BZ%",  "BZ összeg"),
            ("D. Róbert", "DR%",  "DR összeg"),
        ]):
            total = df_sum[sum_col].sum()
            inh_cols[i].metric(inh, f"{total:,.0f} HUF")

        # ── Bankkivonatok részletes megtekintése ──────────────────────────────
        st.markdown("---")
        st.subheader("Bankkivonat részletes nézet (%-os bontással)")

        if "Számla" in df_sum.columns:
            szamlak = sorted(df_sum["Számla"].dropna().unique())
            selected_szamla = st.selectbox("Számla kiválasztása", szamlak, key="osszesito_szamla")
            df_detail = df_sum[df_sum["Számla"] == selected_szamla].copy()

            display_cols = [
                "Valutanap", "Partner neve", "típus", "Összeg",
                "BCS%", "BR%", "BZ%", "DR%", "közös%",
                "BCS összeg", "BR összeg", "BZ összeg", "DR összeg", "közös összeg",
            ]
            display_cols = [c for c in display_cols if c in df_detail.columns]

            fmt = {}
            for c in display_cols:
                if "összeg" in c.lower() or c == "Összeg":
                    fmt[c] = "{:,.0f}"
                elif c.endswith("%"):
                    fmt[c] = "{:.1%}"

            st.caption("💡 Kattints a fejlécre szűréshez és rendezéshez.")
            gb_det = GridOptionsBuilder.from_dataframe(df_detail[display_cols])
            gb_det.configure_default_column(filter=True, sortable=True, resizable=True, floatingFilter=True)
            for col in ["Összeg", "BCS összeg", "BR összeg", "BZ összeg", "DR összeg", "közös összeg"]:
                if col in display_cols:
                    gb_det.configure_column(col, type=["numericColumn","numberColumnFilter"],
                        valueFormatter="Math.round(value).toLocaleString('hu-HU')")
            for col in ["BCS%", "BR%", "BZ%", "DR%", "közös%"]:
                if col in display_cols:
                    gb_det.configure_column(col, type=["numericColumn","numberColumnFilter"],
                        valueFormatter="(value*100).toFixed(1)+'%'")
            AgGrid(
                df_detail[display_cols],
                gridOptions=gb_det.build(),
                height=450,
                fit_columns_on_grid_load=False,
                allow_unsafe_jscode=True,
                key="detail_grid",
            )

            # Részösszeg az adott számlára
            st.markdown(f"**{selected_szamla} — összegzés:**")
            s_cols = st.columns(5)
            for i, (lbl, col) in enumerate([
                ("Összes", "_alap"),
                ("B. Csaba", "BCS összeg"),
                ("B. Roland", "BR összeg"),
                ("B. Zoltán", "BZ összeg"),
                ("D. Róbert", "DR összeg"),
            ]):
                s_cols[i].metric(lbl, f"{df_detail[col].sum():,.0f} HUF")


# ══════════════════════════════════════════════════════════════════════════════
# TAB 5 – Súgó
# ══════════════════════════════════════════════════════════════════════════════
with tab5:
    st.header("Használati útmutató")
    st.markdown("""
### Lépések

**1. Bankkivonatok feltöltése**
- Menj a **Bankkivonatok feltöltés** fülre
- Tölts fel egy vagy több Excel fájlt (egy fájl = egy számla)
- Válaszd ki a megfelelő sheetet, add meg a számla nevét
- Kattints **Hozzáadás az Elemzéshez**

**2. Elemzés – típusok hozzárendelése**
- Az **Elemzés** fülön látod az összes tranzakciót
- A **Típus** oszlopban rendeld hozzá minden sorhoz a kategóriát:
  - `K bank`, `K könyvelés`, `K iroda`, ... → Költségszámla
  - `B munka` → Projektbevétel
  - `közös` → Közös tétel
- Használd a **Gyors típus-hozzárendelés** funkciót a szűrt sorokhoz
- Mentsd el a változásokat

**3. Projektvezetés – automatikus számítás**
- A **Projektvezetés** fülön azonnal látod az eredményt:
  - Bevétel / Költségek / Nettó eredmény
  - Kifizetendő összeg tagokra (30% projektvezetés + 70% közös)

### Típus jelölések
| Típus | Jelentés |
|-------|----------|
| `B munka` | Projektbevétel |
| `K bank` | Bankköltség |
| `K könyvelés` | Könyvelési díj |
| `K iroda` | Irodaköltség |
| `K munkabér` | Bérek |
| `K Robi` | D. Róbert személyes költség |
| `K Zoli` | B. Zoltán személyes költség |
| `K Csabi` | B. Csaba személyes költség |
| `K Roland` | B. Roland személyes költség |
| `közös` | Közös tétel (mindenkire egyenlő arányban) |
    """)
