"""
Логистика +1  —  облачная версия (Streamlit)
"""
import io
from datetime import datetime

import pandas as pd
import streamlit as st

# ── Настройки страницы ────────────────────────────────────────────────
st.set_page_config(
    page_title="Логистика +1",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Константы ─────────────────────────────────────────────────────────
SVC_NAMES = [
    "Сборный груз", "Маркетплейс", "ДБС", "СДЭК Документы",
    "Клиентский возврат", "Фулфилмент", "Интер", "ЕАЭС",
    "Интеграция", "Новые Территории",
]
SVC_COUNT_COLS = [
    "Кол-во заказов (Сборный груз)", "Кол-во заказов (Маркетплейс)",
    "Кол-во заказов (СДЭК Документы)", "Кол-во заказов (ЕАЭС)",
    "Кол-во заказов (Интер)", "Кол-во заказов (Интеграция)",
    "Кол-во заказов (Клиентский возврат)", "Кол-во заказов (Новые территории)",
]
SVC_REV_COLS = [
    "Выручка (Сборный груз), руб.", "Выручка (СДЭК Документы), руб.",
    "Выручка (Маркетплейс), руб.", "Выручка (ЕАЭС), руб.",
    "Выручка (Интер), руб.", "Выручка (Интеграция), руб.",
    "Выручка (Клиентский возврат), руб.", "Выручка (Новые территории), руб.",
]
REV_OPTS = ["(нет)"] + SVC_REV_COLS

# ── Инициализация session state ───────────────────────────────────────
if "svc_counter" not in st.session_state:
    st.session_state.svc_counter = 2
if "services" not in st.session_state:
    st.session_state.services = [
        {"id": 0, "name": "Сборный груз", "col": "Кол-во заказов (Сборный груз)", "rev_col": ""},
        {"id": 1, "name": "Маркетплейс",  "col": "Кол-во заказов (Маркетплейс)",  "rev_col": ""},
    ]
for _k in ("result_df", "svc_data", "has_ref", "n_total", "log_lines"):
    if _k not in st.session_state:
        st.session_state[_k] = None


# ── Логика обработки ──────────────────────────────────────────────────
def run_process(old_file, new_file, ref_file, col_d, col_office, svc_snapshot):
    log = []
    def lg(msg): log.append(msg)

    ts = datetime.now().strftime("%d.%m.%Y  %H:%M:%S")
    lg(f"{'─' * 52}")
    lg(f"  Логистика +1  ·  {ts}")
    lg(f"{'─' * 52}")

    df_old = pd.read_excel(old_file, engine="openpyxl")
    df_new = pd.read_excel(new_file, engine="openpyxl")
    lg(f"\nЗагрузка:")
    lg(f"  ✓ Старый файл: {len(df_old):,} строк")
    lg(f"  ✓ Новый файл:  {len(df_new):,} строк")

    cnt_cols     = [col for _, col, _ in svc_snapshot]
    rev_cols     = [rev for _, _, rev in svc_snapshot]
    all_data_cols = cnt_cols + [r for r in rev_cols if r]

    # Извлечение кодов офисов (до агрегации, приоритет — новый файл)
    office_map = None
    if ref_file and col_office:
        old_s, new_s = None, None
        if col_office in df_old.columns:
            t = df_old[[col_d, col_office]].copy()
            t[col_d] = t[col_d].astype(str).str.strip()
            t = t.drop_duplicates(subset=[col_d], keep="first")
            old_s = t.set_index(col_d)[col_office].rename("__office")
        if col_office in df_new.columns:
            t = df_new[[col_d, col_office]].copy()
            t[col_d] = t[col_d].astype(str).str.strip()
            t = t.drop_duplicates(subset=[col_d], keep="first")
            new_s = t.set_index(col_d)[col_office].rename("__office")
        if new_s is not None or old_s is not None:
            combined = new_s if new_s is not None else pd.Series(dtype=object)
            if old_s is not None:
                combined = combined.combine_first(old_s)
            office_map = combined.reset_index()
            office_map.columns = ["Номер договора", "__office"]

    # Проверка столбцов
    required = [col_d] + cnt_cols + [r for r in rev_cols if r]
    for df, label in [(df_old, "старом"), (df_new, "новом")]:
        missing = [c for c in required if c not in df.columns]
        if missing:
            raise ValueError(
                f"В {label} файле не найдены столбцы: {missing}\n\n"
                f"Доступные столбцы: {list(df.columns)}"
            )

    # Агрегация
    def aggregate(df, suffix):
        d = df.copy()
        d[col_d] = d[col_d].astype(str).str.strip()
        for c in all_data_cols:
            d[c] = pd.to_numeric(d[c], errors="coerce").fillna(0)
        g = d.groupby(col_d, as_index=False)[all_data_cols].sum()
        return g.rename(columns={c: f"{c}__{suffix}" for c in all_data_cols})

    old_agg = aggregate(df_old, "old")
    new_agg = aggregate(df_new, "new")
    lg(f"\nАгрегация по договорам:")
    lg(f"  Старый: {len(old_agg):,} уникальных")
    lg(f"  Новый:  {len(new_agg):,} уникальных")

    # Объединение
    merged = pd.merge(old_agg, new_agg, on=col_d, how="outer")
    for c in all_data_cols:
        merged[f"{c}__old"] = merged[f"{c}__old"].fillna(0)
        merged[f"{c}__new"] = merged[f"{c}__new"].fillna(0)
    for c in cnt_cols:
        merged[f"{c}__old"] = merged[f"{c}__old"].astype(int)
        merged[f"{c}__new"] = merged[f"{c}__new"].astype(int)
        merged[f"flag__{c}"] = (merged[f"{c}__old"] == 0) & (merged[f"{c}__new"] > 0)

    # Финальная таблица
    rename_map = {col_d: "Номер договора"}
    flag_cols  = []
    for name, cnt_c, rev_c in svc_snapshot:
        safe = name.replace(" ", "_")
        rename_map[f"{cnt_c}__old"]  = f"cnt_{safe}_old"
        rename_map[f"{cnt_c}__new"]  = f"cnt_{safe}_new"
        rename_map[f"flag__{cnt_c}"] = f"flag_{safe}"
        flag_cols.append(f"flag_{safe}")
        if rev_c:
            rename_map[f"{rev_c}__old"] = f"rev_{safe}_old"
            rename_map[f"{rev_c}__new"] = f"rev_{safe}_new"

    result = merged.rename(columns=rename_map)
    for fc in flag_cols:
        result[fc] = result[fc].map({True: "Да", False: "Нет"})
    result = result.sort_values(
        by=flag_cols, ascending=[False] * len(flag_cols)
    ).reset_index(drop=True)

    # Справочник офисов
    has_ref = False
    if office_map is not None and ref_file:
        try:
            result = result.merge(office_map, on="Номер договора", how="left")
            lg("\nСправочник офисов:")
            df_ref = pd.read_excel(ref_file, engine="openpyxl")
            lg(f"  ✓ {len(df_ref):,} записей")
            missing_ref = [c for c in ["Код", "ВБ", "МРРП Развитие"] if c not in df_ref.columns]
            if missing_ref:
                lg(f"  ⚠ Нет столбцов: {missing_ref}")
                result = result.drop(columns=["__office"], errors="ignore")
            else:
                ref_slim = df_ref[["Код", "ВБ", "МРРП Развитие"]].copy()
                ref_slim["Код"] = ref_slim["Код"].astype(str).str.strip()
                result["__office"] = result["__office"].fillna("").astype(str).str.strip()
                result = result.merge(
                    ref_slim.rename(columns={"Код": "__office"}),
                    on="__office", how="left",
                )
                result = result.drop(columns=["__office"])
                has_ref = True
                lg("  ✓ ВБ и МРРП Развитие подтянуты")
        except Exception as e:
            lg(f"  ⚠ Ошибка справочника: {e}")
            result = result.drop(columns=["__office"], errors="ignore")

    n_total = len(result)

    # Сбор статистики
    svc_data = []
    for name, cnt_c, rev_c in svc_snapshot:
        safe    = name.replace(" ", "_")
        fc      = f"flag_{safe}"
        has_rev = bool(rev_c)
        new_mask = result[fc] == "Да"
        sub      = result[new_mask]
        rows = []
        for _, r in sub.iterrows():
            rows.append({
                "contract": r["Номер договора"],
                "cnt_old":  int(r[f"cnt_{safe}_old"]),
                "cnt_new":  int(r[f"cnt_{safe}_new"]),
                "rev_old":  float(r[f"rev_{safe}_old"]) if has_rev else None,
                "rev_new":  float(r[f"rev_{safe}_new"]) if has_rev else None,
                "vb":   r.get("ВБ")            if has_ref else None,
                "mrrp": r.get("МРРП Развитие") if has_ref else None,
            })
        svc_data.append({
            "name":          name,
            "count":         int(new_mask.sum()),
            "rows":          rows,
            "has_rev":       has_rev,
            "rev_total_new": sum(r["rev_new"] for r in rows) if has_rev else None,
        })

    lg(f"\n{'─' * 52}")
    lg(f"  Итог: {n_total:,} договоров в таблице")
    lg(f"{'─' * 52}")
    for svc in svc_data:
        lg(f"\n{svc['name']} — новых договоров: {svc['count']}")
        if svc["has_rev"] and svc["rev_total_new"] is not None:
            lg(f"  Выручка по новым: {svc['rev_total_new']:,.0f} ₽")
        for r in svc["rows"]:
            rev = f"  |  {r['rev_new']:,.0f} ₽" if svc["has_rev"] else ""
            lg(f"  · {r['contract']}{rev}")
        if not svc["rows"]:
            lg("  Договоров не найдено.")

    return result, n_total, svc_data, has_ref, log


def _fmt_num(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return "—"
    return f"{v:,.0f}"

def _fmt_ref(v):
    if v is None or (isinstance(v, float) and pd.isna(v)) or str(v) == "nan":
        return "Нет данных"
    return str(v)


# ── Заголовок ─────────────────────────────────────────────────────────
st.markdown(
    "<h1 style='margin-bottom:0'>Логистика <span style='color:#3B82F6'>+1</span></h1>"
    "<p style='color:#64748B;margin-top:4px;margin-bottom:1.5rem'>"
    "Анализ новых договоров по услугам</p>",
    unsafe_allow_html=True,
)

# ── Сайдбар — настройки ───────────────────────────────────────────────
with st.sidebar:
    st.markdown("### Столбцы")
    col_d      = st.text_input("Номер договора", value="Номер договора плательщика")
    col_office = st.text_input(
        "Код офиса в файлах", value="Код офиса ВВ",
        help="Только при использовании справочника офисов",
    )

    st.divider()
    st.markdown("### Услуги для анализа")

    hc1, hc2, hc3, _ = st.columns([5, 7, 7, 2])
    hc1.caption("Название")
    hc2.caption("Кол-во заказов")
    hc3.caption("Выручка")

    to_delete = None
    for svc in st.session_state.services:
        sid = svc["id"]
        c1, c2, c3, c4 = st.columns([5, 7, 7, 2])
        with c1:
            svc["name"] = st.selectbox(
                "Название", SVC_NAMES,
                index=SVC_NAMES.index(svc["name"]) if svc["name"] in SVC_NAMES else 0,
                key=f"n_{sid}", label_visibility="collapsed",
            )
        with c2:
            svc["col"] = st.selectbox(
                "Кол-во", SVC_COUNT_COLS,
                index=SVC_COUNT_COLS.index(svc["col"]) if svc["col"] in SVC_COUNT_COLS else 0,
                key=f"c_{sid}", label_visibility="collapsed",
            )
        with c3:
            r_val = svc["rev_col"] if svc["rev_col"] in SVC_REV_COLS else REV_OPTS[0]
            chosen = st.selectbox(
                "Выручка", REV_OPTS,
                index=REV_OPTS.index(r_val),
                key=f"r_{sid}", label_visibility="collapsed",
            )
            svc["rev_col"] = "" if chosen == REV_OPTS[0] else chosen
        with c4:
            if len(st.session_state.services) > 1:
                if st.button("✕", key=f"d_{sid}"):
                    to_delete = sid

    if to_delete is not None:
        st.session_state.services = [
            s for s in st.session_state.services if s["id"] != to_delete
        ]
        st.rerun()

    if st.button("＋  Добавить услугу", use_container_width=True):
        new_id = st.session_state.svc_counter
        st.session_state.svc_counter += 1
        st.session_state.services.append(
            {"id": new_id, "name": SVC_NAMES[0], "col": SVC_COUNT_COLS[0], "rev_col": ""}
        )
        st.rerun()

# ── Загрузка файлов ───────────────────────────────────────────────────
fc1, fc2, fc3 = st.columns(3)
with fc1:
    old_file = st.file_uploader("Старый файл  (прошлый период)", type=["xlsx", "xls"])
with fc2:
    new_file = st.file_uploader("Новый файл  (текущий период)", type=["xlsx", "xls"])
with fc3:
    ref_file = st.file_uploader("Справочник офисов  —  необязательно", type=["xlsx", "xls"])

st.markdown("")

# ── Кнопка запуска ────────────────────────────────────────────────────
if st.button("▶  Сравнить", type="primary"):
    errors = []
    if not old_file:      errors.append("Не загружен старый файл.")
    if not new_file:      errors.append("Не загружен новый файл.")
    if not col_d.strip(): errors.append("Не указан столбец с номером договора.")
    if errors:
        for e in errors:
            st.error(e)
    else:
        svc_snapshot = [
            (s["name"], s["col"], s["rev_col"])
            for s in st.session_state.services
            if s["name"] and s["col"]
        ]
        with st.spinner("Обработка…"):
            try:
                result, n_total, svc_data, has_ref, log_lines = run_process(
                    old_file, new_file, ref_file,
                    col_d.strip(), col_office.strip(),
                    svc_snapshot,
                )
                st.session_state.result_df = result
                st.session_state.svc_data  = svc_data
                st.session_state.has_ref   = has_ref
                st.session_state.n_total   = n_total
                st.session_state.log_lines = log_lines
                st.success(f"Готово! Обработано {n_total:,} договоров.")
            except Exception as exc:
                st.error(f"Ошибка: {exc}")

# ── Результаты ────────────────────────────────────────────────────────
if st.session_state.result_df is not None:
    result   = st.session_state.result_df
    svc_data = st.session_state.svc_data
    has_ref  = st.session_state.has_ref
    n_total  = st.session_state.n_total

    st.divider()

    # Метрики
    metric_cols = st.columns(1 + len(svc_data))
    with metric_cols[0]:
        st.metric("Всего договоров", f"{n_total:,}")
    for i, svc in enumerate(svc_data):
        with metric_cols[i + 1]:
            delta = (
                f"{svc['rev_total_new']:,.0f} ₽"
                if svc["has_rev"] and svc["rev_total_new"] else None
            )
            st.metric(
                f"Новых · {svc['name']}", svc["count"],
                delta=delta, delta_color="normal" if svc["count"] > 0 else "off",
            )

    st.divider()

    # Вкладки: по одной на услугу + журнал
    tab_labels = [f"{s['name']}  ({s['count']})" for s in svc_data] + ["📋 Журнал"]
    tabs = st.tabs(tab_labels)

    for i, svc in enumerate(svc_data):
        with tabs[i]:
            if not svc["rows"]:
                st.info("Новых договоров по этой услуге не найдено.")
                continue
            records = []
            for r in svc["rows"]:
                rec = {
                    "Номер договора": r["contract"],
                    "Кол-во (было)":  r["cnt_old"],
                    "Кол-во (стало)": r["cnt_new"],
                }
                if svc["has_rev"]:
                    rec["Выручка (было)"]  = _fmt_num(r["rev_old"])
                    rec["Выручка (стало)"] = _fmt_num(r["rev_new"])
                if has_ref:
                    rec["ВБ"]            = _fmt_ref(r["vb"])
                    rec["МРРП Развитие"] = _fmt_ref(r["mrrp"])
                records.append(rec)
            st.dataframe(pd.DataFrame(records), use_container_width=True, hide_index=True)

    with tabs[-1]:
        st.code("\n".join(st.session_state.log_lines or []), language=None)

    # Скачать Excel
    st.divider()
    buf = io.BytesIO()
    result.to_excel(buf, index=False, engine="openpyxl")
    st.download_button(
        label="⬇  Скачать результат Excel",
        data=buf.getvalue(),
        file_name=f"результат_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
