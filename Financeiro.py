
# Financeiro_corrigido.py
# Sistema Financeiro - Andrey
# Dependencias recomendadas:
# py -m pip install streamlit pandas numpy openpyxl reportlab

import io
import random
from datetime import datetime
from calendar import monthrange

import pandas as pd
import streamlit as st

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    EXCEL_OK = True
except Exception:
    EXCEL_OK = False

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    PDF_OK = True
except Exception:
    PDF_OK = False


# ============================================================
# CONFIGURACAO
# ============================================================
st.set_page_config(page_title="Sistema Financeiro - Andrey", layout="wide")

st.markdown(
    """
    <style>
        .block-container {padding-top: 1.4rem;}
        .card {
            padding: 18px;
            border-radius: 16px;
            border: 1px solid rgba(255,255,255,0.12);
            background: rgba(120,120,120,0.08);
            margin-bottom: 12px;
        }
        .okbox {padding: 14px; border-radius: 14px; background:#0b3d21; color:#d8ffe8; border-left:6px solid #00c853; font-weight:700;}
        .warnbox {padding: 14px; border-radius: 14px; background:#4a3c05; color:#fff2b3; border-left:6px solid #ffd54f; font-weight:700;}
        .badbox {padding: 14px; border-radius: 14px; background:#4a1418; color:#ffd9dd; border-left:6px solid #ff5252; font-weight:700;}
        .bar-bg {display:flex; width:100%; height:34px; background:#262730; border-radius:18px; overflow:hidden; border:1px solid #555;}
        .bar-used {height:34px; background:linear-gradient(90deg,#ff5252,#b71c1c); color:white; line-height:34px; text-align:center; font-weight:700; font-size:12px;}
        .bar-free {height:34px; background:linear-gradient(90deg,#00c853,#1b5e20); color:white; line-height:34px; text-align:center; font-weight:700; font-size:12px;}
    </style>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# HELPERS
# ============================================================
def rerun():
    if hasattr(st, "rerun"):
        st.rerun()
    else:
        st.experimental_rerun()


def init_state():
    defaults = {
        "vt_bus": [{"descricao": "Ônibus 1", "valor": 0.0}],
        "vt_train": [{"descricao": "Trem 1", "valor": 0.0}],
        "cards": [],
        "fixed_expenses": [],
        "discounts": [],
        "investments": [],
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def brl(v):
    try:
        return f"R$ {float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except Exception:
        return "R$ 0,00"


def months_list(qtd=36):
    base = pd.Timestamp(datetime.now().date()).replace(day=1)
    return [(base + pd.DateOffset(months=i)).strftime("%Y-%m") for i in range(qtd)]


def mes_pt(yyyy_mm):
    nomes = [
        "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
        "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"
    ]
    y, m = map(int, yyyy_mm.split("-"))
    return f"{nomes[m-1]}/{y}"


def count_weekdays_in_month(yyyy_mm, weekdays):
    y, m = map(int, yyyy_mm.split("-"))
    days = monthrange(y, m)[1]
    dates = pd.date_range(f"{y}-{m:02d}-01", periods=days)
    return sum(1 for d in dates if d.weekday() in weekdays)


def dataframe_to_excel(sheets):
    """Retorna bytes, mime e extensao. Se openpyxl nao existir, retorna CSV em texto."""
    if not EXCEL_OK:
        text = ""
        for name, df in sheets.items():
            text += f"### {name}\n"
            text += df.to_csv(index=False, sep=";")
            text += "\n\n"
        return text.encode("utf-8"), "text/plain", ".txt"

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            clean_name = sheet_name[:31]
            df.to_excel(writer, sheet_name=clean_name, index=False)
            ws = writer.book[clean_name]

            header_fill = PatternFill("solid", fgColor="1F4E78")
            header_font = Font(color="FFFFFF", bold=True)
            thin = Side(border_style="thin", color="D9D9D9")

            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center")

            for row in ws.iter_rows():
                for cell in row:
                    cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)

            for col_idx, col in enumerate(ws.columns, 1):
                max_len = 12
                for cell in col:
                    if cell.value is not None:
                        max_len = max(max_len, len(str(cell.value)) + 2)
                ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len, 36)

    return output.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx"


def vt_pdf_bytes(df_resumo, df_semana):
    if not PDF_OK:
        return None

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4)
    styles = getSampleStyleSheet()
    story = []

    story.append(Paragraph("Demonstrativo de Vale Transporte", styles["Title"]))
    story.append(Spacer(1, 12))

    def add_table(title, df):
        story.append(Paragraph(title, styles["Heading2"]))
        data = [list(df.columns)] + df.astype(str).values.tolist()
        table = Table(data, repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("FONTSIZE", (0, 0), (-1, -1), 7),
        ]))
        story.append(table)
        story.append(Spacer(1, 16))

    add_table("Resumo", df_resumo)
    add_table("Semana", df_semana)
    doc.build(story)
    return buffer.getvalue()


def salary_excel(df_items, df_resumo, salario):
    if not EXCEL_OK:
        return dataframe_to_excel({"Itens": df_items, "Resumo": df_resumo})

    output = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Demonstrativo"

    headers = ["Mês", "Tipo", "Descrição", "Parcela", "Valor"]
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    title = ws.cell(row=1, column=1)
    title.value = "DEMONSTRATIVO"
    title.font = Font(size=16, bold=True, color="FFFFFF")
    title.fill = PatternFill("solid", fgColor="1F4E78")
    title.alignment = Alignment(horizontal="center")

    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=3, column=c)
        cell.value = h
        cell.font = Font(color="FFFFFF", bold=True)
        cell.fill = PatternFill("solid", fgColor="5B9BD5")
        cell.alignment = Alignment(horizontal="center")

    start_row = 4
    for r, row in enumerate(df_items.itertuples(index=False), start_row):
        ws.cell(r, 1).value = row.Mês
        ws.cell(r, 2).value = row.Tipo
        ws.cell(r, 3).value = row.Descrição
        ws.cell(r, 4).value = row.Parcela
        ws.cell(r, 5).value = float(row.Valor)
        ws.cell(r, 5).number_format = 'R$ #,##0.00'

    total_row = start_row + len(df_items) + 1
    ws.cell(total_row, 4).value = "Total geral"
    ws.cell(total_row, 4).font = Font(bold=True)
    ws.cell(total_row, 5).value = f"=SUM(E{start_row}:E{total_row-1})"
    ws.cell(total_row, 5).font = Font(bold=True)
    ws.cell(total_row, 5).number_format = 'R$ #,##0.00'

    thin = Side(border_style="thin", color="D9D9D9")
    for row in ws.iter_rows(min_row=3, max_row=total_row, min_col=1, max_col=5):
        for cell in row:
            cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)

    for col in range(1, 6):
        ws.column_dimensions[get_column_letter(col)].width = 24

    ws2 = wb.create_sheet("Resumo Mensal")
    headers2 = ["Mês", "Descontos", "Fixas", "Cartão", "Total Saídas", "Salário", "Saldo Líquido"]
    for c, h in enumerate(headers2, 1):
        cell = ws2.cell(1, c)
        cell.value = h
        cell.font = Font(color="FFFFFF", bold=True)
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center")

    for r, row in enumerate(df_resumo.itertuples(index=False), 2):
        ws2.cell(r, 1).value = row.Mês
        ws2.cell(r, 2).value = f'=SUMIFS(Demonstrativo!E:E,Demonstrativo!A:A,A{r},Demonstrativo!B:B,"Desconto")'
        ws2.cell(r, 3).value = f'=SUMIFS(Demonstrativo!E:E,Demonstrativo!A:A,A{r},Demonstrativo!B:B,"Fixa")'
        ws2.cell(r, 4).value = f'=SUMIFS(Demonstrativo!E:E,Demonstrativo!A:A,A{r},Demonstrativo!B:B,"Cartão")'
        ws2.cell(r, 5).value = f"=SUM(B{r}:D{r})"
        ws2.cell(r, 6).value = float(salario)
        ws2.cell(r, 7).value = f"=F{r}-E{r}"
        for c in range(2, 8):
            ws2.cell(r, c).number_format = 'R$ #,##0.00'

    for col in range(1, 8):
        ws2.column_dimensions[get_column_letter(col)].width = 22

    wb.save(output)
    return output.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx"


init_state()

# ============================================================
# TITULO
# ============================================================
st.title("💼 Sistema Financeiro — Andrey")
st.caption("Controle de VT, VR, salário, cartão, despesas fixas e investimentos.")

tab_vt, tab_vr, tab_salario, tab_inv, tab_conf = st.tabs([
    "🚍 Cálculo VT", "🍽️ Cálculo VR", "💵 Salário", "📈 Investimentos", "⚙️ Configurações"
])


# ============================================================
# ABA VT
# ============================================================
with tab_vt:
    st.header("🚍 Cálculo de Vale Transporte")

    col_form, col_result = st.columns([2, 1])

    with col_form:
        salary_vt = st.number_input("Salário para desconto em folha", min_value=0.0, step=100.0, value=0.0, key="w_vt_salary")

        st.subheader("Ônibus — valor diário")
        for i, item in enumerate(st.session_state["vt_bus"]):
            c1, c2, c3 = st.columns([4, 2, 1])
            desc = c1.text_input("Descrição", value=item.get("descricao", f"Ônibus {i+1}"), key=f"w_bus_desc_{i}")
            val = c2.number_input("Valor", min_value=0.0, step=0.10, value=float(item.get("valor", 0.0)), key=f"w_bus_val_{i}")
            st.session_state["vt_bus"][i] = {"descricao": desc, "valor": val}
            if c3.button("🗑️", key=f"btn_bus_del_{i}"):
                st.session_state["vt_bus"].pop(i)
                rerun()

        if st.button("➕ Adicionar ônibus", key="btn_bus_add"):
            st.session_state["vt_bus"].append({"descricao": f"Ônibus {len(st.session_state['vt_bus'])+1}", "valor": 0.0})
            rerun()

        st.divider()
        st.subheader("Trem — valor diário")
        for i, item in enumerate(st.session_state["vt_train"]):
            c1, c2, c3 = st.columns([4, 2, 1])
            desc = c1.text_input("Descrição", value=item.get("descricao", f"Trem {i+1}"), key=f"w_train_desc_{i}")
            val = c2.number_input("Valor", min_value=0.0, step=0.10, value=float(item.get("valor", 0.0)), key=f"w_train_val_{i}")
            st.session_state["vt_train"][i] = {"descricao": desc, "valor": val}
            if c3.button("🗑️", key=f"btn_train_del_{i}"):
                st.session_state["vt_train"].pop(i)
                rerun()

        if st.button("➕ Adicionar trem", key="btn_train_add"):
            st.session_state["vt_train"].append({"descricao": f"Trem {len(st.session_state['vt_train'])+1}", "valor": 0.0})
            rerun()

        st.divider()
        vt_student = st.number_input("VT estudante mensal, fora do desconto CLT", min_value=0.0, step=0.10, value=0.0, key="w_vt_student")
        discount_pct = st.number_input("Percentual de desconto em folha (%)", min_value=0.0, max_value=100.0, step=0.10, value=6.0, key="w_vt_pct")
        vt_month = st.selectbox("Mês para cálculo", months_list(18), key="w_vt_month")

        st.subheader("Dias usados na semana")
        day_names = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"]
        day_cols = st.columns(7)
        selected_weekdays = []
        selected_day_names = []
        for idx, day in enumerate(day_names):
            checked = day_cols[idx].checkbox(day, value=(idx < 5), key=f"w_vt_day_{idx}")
            if checked:
                selected_weekdays.append(idx)
                selected_day_names.append(day)

    bus_daily = sum(float(x.get("valor", 0.0)) for x in st.session_state["vt_bus"])
    train_daily = sum(float(x.get("valor", 0.0)) for x in st.session_state["vt_train"])
    total_daily = bus_daily + train_daily
    total_week = total_daily * len(selected_weekdays)
    month_days = count_weekdays_in_month(vt_month, selected_weekdays)
    total_month = total_daily * month_days
    payroll_discount_theory = salary_vt * (discount_pct / 100.0)
    payroll_discount = min(payroll_discount_theory, total_month)
    company_pays = max(0.0, total_month - payroll_discount)
    personal_total = total_month + vt_student

    with col_result:
        st.subheader("Resumo")
        st.metric("Gasto diário", brl(total_daily))
        st.metric("Gasto semanal", brl(total_week))
        st.metric(f"Gasto mensal ({month_days} dias)", brl(total_month))
        st.divider()
        st.write(f"Desconto teórico: **{brl(payroll_discount_theory)}**")
        st.write(f"Desconto em folha: **{brl(payroll_discount)}**")
        st.write(f"Empresa paga: **{brl(company_pays)}**")
        st.write(f"VT estudante: **{brl(vt_student)}**")
        st.success(f"Total pessoal com estudante: {brl(personal_total)}")

    st.subheader("Planilha semanal")
    week_rows = []
    for idx, day in enumerate(day_names):
        use = idx in selected_weekdays
        week_rows.append({
            "Dia": day,
            "Usa VT": "Sim" if use else "Não",
            "Ônibus": bus_daily if use else 0.0,
            "Trem": train_daily if use else 0.0,
            "Total do dia": total_daily if use else 0.0,
        })
    df_week = pd.DataFrame(week_rows)
    st.dataframe(df_week.style.format({"Ônibus": brl, "Trem": brl, "Total do dia": brl}), use_container_width=True)

    df_vt_summary = pd.DataFrame([{
        "Salário": salary_vt,
        "Mês": mes_pt(vt_month),
        "Dias calculados": month_days,
        "Gasto diário": total_daily,
        "Gasto semanal": total_week,
        "Gasto mensal sem estudante": total_month,
        "VT estudante": vt_student,
        "Gasto mensal total": personal_total,
        "Percentual desconto": discount_pct,
        "Desconto folha": payroll_discount,
        "Empresa paga": company_pays,
    }])
    file_vt, mime_vt, ext_vt = dataframe_to_excel({"Resumo VT": df_vt_summary, "Semana": df_week})
    c1, c2 = st.columns(2)
    c1.download_button("📥 Baixar Excel VT", data=file_vt, file_name=f"vt_demonstrativo{ext_vt}", mime=mime_vt, use_container_width=True)
    pdf = vt_pdf_bytes(df_vt_summary, df_week)
    if pdf:
        c2.download_button("📄 Baixar PDF VT", data=pdf, file_name="vt_demonstrativo.pdf", mime="application/pdf", use_container_width=True)
    else:
        c2.info("PDF indisponível. Instale: py -m pip install reportlab")


# ============================================================
# ABA VR
# ============================================================
with tab_vr:
    st.header("🍽️ Cálculo de Vale Refeição — 5x2")
    c1, c2 = st.columns([2, 1])
    with c1:
        vr_month = st.selectbox("Mês", months_list(18), key="w_vr_month")
        vr_day = st.number_input("Valor por dia de VR", min_value=0.0, step=0.10, value=0.0, key="w_vr_day")
        absences = st.number_input("Faltas no mês", min_value=0, step=1, value=0, key="w_vr_absences")
    working_days = count_weekdays_in_month(vr_month, [0, 1, 2, 3, 4])
    paid_days = max(0, working_days - int(absences))
    total_vr = paid_days * vr_day
    with c2:
        st.metric("Dias úteis", working_days)
        st.metric("Dias pagos", paid_days)
        st.metric("Total VR", brl(total_vr))
    df_vr = pd.DataFrame([{
        "Mês": mes_pt(vr_month),
        "Valor por dia": vr_day,
        "Dias úteis": working_days,
        "Faltas": int(absences),
        "Dias pagos": paid_days,
        "Total VR": total_vr,
    }])
    st.dataframe(df_vr.style.format({"Valor por dia": brl, "Total VR": brl}), use_container_width=True)
    file_vr, mime_vr, ext_vr = dataframe_to_excel({"VR": df_vr})
    st.download_button("📥 Baixar Excel VR", data=file_vr, file_name=f"vr_demonstrativo{ext_vr}", mime=mime_vr, use_container_width=True)


# ============================================================
# ABA SALARIO
# ============================================================
with tab_salario:
    st.header("💵 Salário, Descontos e Cartão de Crédito")
    col_left, col_right = st.columns([2, 1])

    with col_left:
        salary = st.number_input("Salário que cai na conta", min_value=0.0, step=100.0, value=0.0, key="w_salary_main")

        st.subheader("Descontos")
        with st.form("form_discount", clear_on_submit=True):
            title = st.text_input("Título do desconto")
            value = st.number_input("Valor", min_value=0.0, step=0.10)
            submitted = st.form_submit_button("➕ Adicionar desconto")
            if submitted:
                st.session_state["discounts"].append({"title": title or f"Desconto {len(st.session_state['discounts'])+1}", "value": value})
                rerun()

        for i, d in enumerate(st.session_state["discounts"]):
            a, b, c = st.columns([4, 2, 1])
            a.write(d["title"])
            b.write(brl(d["value"]))
            if c.button("🗑️", key=f"btn_del_discount_{i}"):
                st.session_state["discounts"].pop(i)
                rerun()

        st.subheader("Valores fixos mensais")
        with st.form("form_fixed", clear_on_submit=True):
            title = st.text_input("Título do valor fixo")
            value = st.number_input("Valor fixo", min_value=0.0, step=0.10)
            submitted = st.form_submit_button("➕ Adicionar valor fixo")
            if submitted:
                st.session_state["fixed_expenses"].append({"title": title or f"Fixo {len(st.session_state['fixed_expenses'])+1}", "value": value})
                rerun()

        for i, f in enumerate(st.session_state["fixed_expenses"]):
            a, b, c = st.columns([4, 2, 1])
            a.write(f["title"])
            b.write(brl(f["value"]))
            if c.button("🗑️", key=f"btn_del_fixed_{i}"):
                st.session_state["fixed_expenses"].pop(i)
                rerun()

        st.subheader("Cartão de crédito")
        with st.expander("➕ Adicionar compra parcelada"):
            with st.form("form_card", clear_on_submit=True):
                card_title = st.text_input("Título da compra")
                card_value = st.number_input("Valor total", min_value=0.0, step=0.10)
                installments = st.number_input("Parcelas", min_value=1, step=1, value=1)
                start = st.selectbox("Mês inicial da fatura", months_list(36))
                submitted = st.form_submit_button("Adicionar compra")
                if submitted:
                    st.session_state["cards"].append({
                        "title": card_title or f"Compra {len(st.session_state['cards'])+1}",
                        "value": card_value,
                        "installments": int(installments),
                        "start": start,
                    })
                    rerun()

        for i, card in enumerate(st.session_state["cards"]):
            parcela = card["value"] / card["installments"] if card["installments"] else 0.0
            a, b, c = st.columns([4, 3, 1])
            a.write(card["title"])
            b.write(f"{brl(card['value'])} em {card['installments']}x de {brl(parcela)}")
            if c.button("🗑️", key=f"btn_del_card_{i}"):
                st.session_state["cards"].pop(i)
                rerun()

    # Cronograma salario
    months = months_list(36)
    item_rows = []

    for m in months[:12]:
        for d in st.session_state["discounts"]:
            item_rows.append({"Mês": mes_pt(m), "Tipo": "Desconto", "Descrição": d["title"], "Parcela": "-", "Valor": float(d["value"])})
        for f in st.session_state["fixed_expenses"]:
            item_rows.append({"Mês": mes_pt(m), "Tipo": "Fixa", "Descrição": f["title"], "Parcela": "-", "Valor": float(f["value"])})

    for card in st.session_state["cards"]:
        start_idx = months.index(card["start"]) if card["start"] in months else 0
        parcelas = int(card["installments"])
        per = float(card["value"]) / parcelas if parcelas > 0 else 0.0
        for p in range(parcelas):
            idx = start_idx + p
            if idx < len(months):
                item_rows.append({
                    "Mês": mes_pt(months[idx]),
                    "Tipo": "Cartão",
                    "Descrição": card["title"],
                    "Parcela": f"{p+1}/{parcelas}",
                    "Valor": per,
                })

    df_items = pd.DataFrame(item_rows, columns=["Mês", "Tipo", "Descrição", "Parcela", "Valor"])

    resumo_rows = []
    for m in months[:12]:
        nome = mes_pt(m)
        dfm = df_items[df_items["Mês"] == nome]
        descontos = dfm[dfm["Tipo"] == "Desconto"]["Valor"].sum()
        fixas = dfm[dfm["Tipo"] == "Fixa"]["Valor"].sum()
        cartao = dfm[dfm["Tipo"] == "Cartão"]["Valor"].sum()
        total = descontos + fixas + cartao
        saldo = salary - total
        resumo_rows.append({
            "Mês": nome,
            "Descontos": descontos,
            "Fixas": fixas,
            "Cartão": cartao,
            "Total Saídas": total,
            "Salário": salary,
            "Saldo Líquido": saldo,
        })
    df_resumo = pd.DataFrame(resumo_rows)
    current = df_resumo.iloc[0]
    saldo_atual = float(current["Saldo Líquido"])

    with col_right:
        st.subheader("Resumo do mês")
        st.metric("Saídas previstas", brl(current["Total Saídas"]))
        st.metric("Saldo líquido", brl(saldo_atual))

        red = [
            "🚨💳 PARE! O cartão está virando vilão do orçamento!",
            "🔴😱 Missão: sobreviver sem comprar mais nada hoje!",
            "🚫🛒 Fecha o carrinho online e salva a carteira!",
            "🔥💸 A fatura está fazendo cosplay de incêndio!",
            "🐍💳 Cuidado: parcelinha pequena também morde!",
            "🧯🔥 Alerta financeiro: contenha os gastos agora!",
            "😬💣 Compra por impulso detectada. Recue lentamente!",
        ]
        yellow = [
            "🟡👀 Atenção: margem curta, vá com calma.",
            "⚠️💰 Toda compra precisa passar por entrevista.",
            "🟡🧠 Pense duas vezes antes de parcelar.",
            "🚦💳 Sinal amarelo para o cartão.",
            "📉☕ Economias pequenas salvam o mês.",
            "🟨🛒 Carrinho cheio, saldo tímido.",
            "💡📊 Controle agora para respirar depois.",
        ]
        green = [
            "🟢🚀 Boa! Sobrou dinheiro para investir.",
            "💚📈 Saldo positivo e orçamento bonito.",
            "🌱💰 Faça esse dinheiro trabalhar por você.",
            "✅💵 Margem saudável para guardar.",
            "😎📊 Carteira respirando bem.",
            "🟢🎯 Disciplina financeira no caminho certo.",
            "🏦✨ Sobrou? Reserva e investimento agradecem.",
        ]

        if saldo_atual > 500:
            st.markdown(f'<div class="okbox">{random.choice(green)}</div>', unsafe_allow_html=True)
        elif 300 <= saldo_atual <= 500:
            st.markdown(f'<div class="warnbox">{random.choice(yellow)}</div>', unsafe_allow_html=True)
        else:
            st.markdown(f'<div class="badbox">{random.choice(red)}</div>', unsafe_allow_html=True)

        st.divider()
        st.subheader("Limite do cartão")
        credit_limit = st.number_input("Limite total", min_value=0.0, step=100.0, value=0.0, key="w_credit_limit")
        credit_used = st.number_input("Valor já usado", min_value=0.0, step=0.10, value=0.0, key="w_credit_used")
        available = max(0.0, credit_limit - credit_used)
        used_pct = (credit_used / credit_limit) if credit_limit > 0 else 0.0
        used_w = max(0.0, min(100.0, used_pct * 100.0))
        free_w = max(0.0, 100.0 - used_w)
        st.markdown(
            f'<div class="bar-bg"><div class="bar-used" style="width:{used_w}%">Usado {used_w:.1f}%</div><div class="bar-free" style="width:{free_w}%">Livre {free_w:.1f}%</div></div>',
            unsafe_allow_html=True,
        )
        st.write(f"Disponível: **{brl(available)}**")
        safe_card_value = max(0.0, min(available, saldo_atual - 500))
        st.info(f"Valor sugerido para usar sem prejudicar o mês: **{brl(safe_card_value)}**")

    st.subheader("Resumo mensal projetado")
    st.dataframe(df_resumo.style.format({
        "Descontos": brl, "Fixas": brl, "Cartão": brl,
        "Total Saídas": brl, "Salário": brl, "Saldo Líquido": brl
    }), use_container_width=True, height=340)

    st.subheader("Itens detalhados")
    st.dataframe(df_items.style.format({"Valor": brl}), use_container_width=True, height=320)

    file_sal, mime_sal, ext_sal = salary_excel(df_items, df_resumo, salary)
    st.download_button("📥 Baixar Excel demonstrativo", data=file_sal, file_name=f"salario_demonstrativo{ext_sal}", mime=mime_sal, use_container_width=True)


# ============================================================
# ABA INVESTIMENTOS
# ============================================================
with tab_inv:
    st.header("📈 Investimentos e Dividendos")
    st.info("Simulação educativa para comparação. Não é recomendação oficial de investimento.")

    with st.form("form_investment", clear_on_submit=True):
        c1, c2, c3 = st.columns(3)
        name = c1.text_input("Nome do ativo/dividendo")
        unit_value = c2.number_input("Valor da cota", min_value=0.0, step=0.01)
        units = c3.number_input("Quantidade de cotas", min_value=1, step=1, value=1)

        mode = st.radio("Tipo de rendimento", ["Percentual ao mês", "Valor por cota/mês"], horizontal=True)
        c4, c5 = st.columns(2)
        if mode == "Percentual ao mês":
            monthly_pct = c4.number_input("Rendimento mensal (%)", min_value=0.0, step=0.01)
            dividend_per_share = 0.0
        else:
            dividend_per_share = c4.number_input("Valor pago por cota/mês", min_value=0.0, step=0.01)
            monthly_pct = 0.0
        projection_months = c5.number_input("Meses de projeção", min_value=1, step=1, value=12)

        submitted = st.form_submit_button("➕ Adicionar investimento")
        if submitted:
            st.session_state["investments"].append({
                "name": name or f"Ativo {len(st.session_state['investments'])+1}",
                "unit_value": unit_value,
                "units": int(units),
                "mode": mode,
                "monthly_pct": monthly_pct,
                "dividend_per_share": dividend_per_share,
                "months": int(projection_months),
            })
            rerun()

    for i, inv in enumerate(st.session_state["investments"]):
        a, b, c = st.columns([4, 3, 1])
        a.write(f"**{inv['name']}** — {inv['units']} cotas de {brl(inv['unit_value'])}")
        if inv["mode"] == "Percentual ao mês":
            b.write(f"{inv['monthly_pct']:.2f}% ao mês")
        else:
            b.write(f"{brl(inv['dividend_per_share'])} por cota/mês")
        if c.button("🗑️", key=f"btn_del_inv_{i}"):
            st.session_state["investments"].pop(i)
            rerun()

    if st.session_state["investments"]:
        rows = []
        for inv in st.session_state["investments"]:
            invested = float(inv["unit_value"]) * int(inv["units"])
            if inv["mode"] == "Percentual ao mês":
                monthly_return = invested * (float(inv["monthly_pct"]) / 100.0)
            else:
                monthly_return = float(inv["dividend_per_share"]) * int(inv["units"])
            total_return = monthly_return * int(inv["months"])
            final_value = invested + total_return
            yield_month = (monthly_return / invested * 100.0) if invested > 0 else 0.0
            rows.append({
                "Ativo": inv["name"],
                "Cotas": inv["units"],
                "Valor da cota": inv["unit_value"],
                "Total investido": invested,
                "Retorno mensal estimado": monthly_return,
                "Yield mensal (%)": yield_month,
                "Meses": inv["months"],
                "Retorno total projetado": total_return,
                "Valor final projetado": final_value,
            })
        df_inv = pd.DataFrame(rows)

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Total investido", brl(df_inv["Total investido"].sum()))
        m2.metric("Retorno mensal", brl(df_inv["Retorno mensal estimado"].sum()))
        m3.metric("Retorno projetado", brl(df_inv["Retorno total projetado"].sum()))
        m4.metric("Valor final", brl(df_inv["Valor final projetado"].sum()))

        st.dataframe(df_inv.style.format({
            "Valor da cota": brl,
            "Total investido": brl,
            "Retorno mensal estimado": brl,
            "Yield mensal (%)": "{:.2f}%",
            "Retorno total projetado": brl,
            "Valor final projetado": brl,
        }), use_container_width=True)

        st.subheader("Gráfico de retorno projetado")
        st.bar_chart(df_inv.set_index("Ativo")[["Retorno total projetado"]])

        best_value = df_inv.sort_values("Retorno total projetado", ascending=False).iloc[0]
        best_yield = df_inv.sort_values("Yield mensal (%)", ascending=False).iloc[0]
        st.success(f"Maior retorno em valor: **{best_value['Ativo']}**, com {brl(best_value['Retorno total projetado'])} projetados.")
        st.info(f"Melhor yield mensal: **{best_yield['Ativo']}**, com {best_yield['Yield mensal (%)']:.2f}% ao mês.")
        st.warning("Compare retorno com risco, liquidez, diversificação e consistência dos pagamentos.")

        file_inv, mime_inv, ext_inv = dataframe_to_excel({"Investimentos": df_inv})
        st.download_button("📥 Baixar Excel investimentos", data=file_inv, file_name=f"investimentos{ext_inv}", mime=mime_inv, use_container_width=True)
    else:
        st.caption("Adicione um investimento para visualizar projeções e gráfico.")


# ============================================================
# CONFIGURACOES
# ============================================================
with tab_conf:
    st.header("⚙️ Configurações")
    st.write("Aqui você pode limpar todos os dados da sessão atual.")
    if st.button("🧹 Limpar todos os dados", type="primary", key="btn_reset_all"):
        for key in list(st.session_state.keys()):
            del st.session_state[key]
        rerun()

    st.divider()
    st.subheader("Comando recomendado para instalar dependências")
    st.code("py -m pip install streamlit pandas numpy openpyxl reportlab", language="bash")
    st.subheader("Comando para rodar")
    st.code("py -m streamlit run Financeiro_corrigido.py", language="bash")
