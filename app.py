import streamlit as st
import pandas as pd
import numpy as np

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
tab1, tab2, tab3, tab4 = st.tabs([
    "🏦 Bankkivonatok feltöltés",
    "📋 Elemzés",
    "📊 Projektvezetés",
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
        # Szűrők
        col_f1, col_f2, col_f3 = st.columns(3)
        with col_f1:
            filter_szamla = st.multiselect(
                "Számla szűrő",
                options=sorted(df_el["Számla"].dropna().unique()),
                default=[],
            )
        with col_f2:
            filter_tipus = st.multiselect(
                "Típus szűrő",
                options=sorted(df_el["típus"].dropna().unique()),
                default=[],
            )
        with col_f3:
            search_text = st.text_input("Keresés (Partner neve)")

        df_view = df_el.copy()
        if filter_szamla:
            df_view = df_view[df_view["Számla"].isin(filter_szamla)]
        if filter_tipus:
            df_view = df_view[df_view["típus"].isin(filter_tipus)]
        if search_text:
            df_view = df_view[df_view["Partner neve"].str.contains(search_text, case=False, na=False)]

        st.caption(f"{len(df_view)} sor látható / {len(df_el)} összesen")

        # Típus legördülő lista - B és K értékek
        TIPUS_OPTIONS = [
            "", "K bank", "K könyvelés", "K iroda", "K munkabér", "K Robi", "K Zoli",
            "K Csabi", "K Roland", "K Rafu", "B munka", "közös",
        ]

        edited = st.data_editor(
            df_view,
            use_container_width=True,
            height=500,
            num_rows="dynamic",
            column_config={
                "típus": st.column_config.SelectboxColumn(
                    "Típus",
                    options=TIPUS_OPTIONS,
                    required=False,
                ),
                "Összeg": st.column_config.NumberColumn("Összeg", format="%.0f"),
                "Összeg nettó": st.column_config.NumberColumn("Összeg nettó", format="%.0f"),
                "BCS%": st.column_config.NumberColumn("BCS%", format="%.3f", min_value=0, max_value=1),
                "BR%":  st.column_config.NumberColumn("BR%",  format="%.3f", min_value=0, max_value=1),
                "BZ%":  st.column_config.NumberColumn("BZ%",  format="%.3f", min_value=0, max_value=1),
                "DR%":  st.column_config.NumberColumn("DR%",  format="%.3f", min_value=0, max_value=1),
                "közös%": st.column_config.NumberColumn("közös%", format="%.3f", min_value=0, max_value=1),
            },
            key="elemzes_editor",
        )

        if st.button("💾 Változások mentése", type="primary"):
            # Szerkesztett sorokat visszaírjuk az eredeti df-be
            df_updated = df_el.copy()
            df_updated.update(edited)
            # Ha új sorok vagy törölt sorok
            save_session_elemzes(edited)
            st.success("Mentve!")
            st.rerun()

        # Gyors típus-hozzárendelés
        with st.expander("⚡ Gyors típus-hozzárendelés (szűrt sorokhoz)"):
            quick_tipus = st.selectbox("Típus", TIPUS_OPTIONS, key="quick_tipus")
            if st.button("Alkalmazás a szűrt sorokra"):
                idx = df_view.index
                df_el.loc[idx, "típus"] = quick_tipus
                save_session_elemzes(df_el)
                st.success(f"{len(idx)} sorhoz rendelve: '{quick_tipus}'")
                st.rerun()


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
# TAB 4 – Súgó
# ══════════════════════════════════════════════════════════════════════════════
with tab4:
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
