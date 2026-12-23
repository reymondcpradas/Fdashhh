"""Agusan del Sur palay dashboard. Run with python -m streamlit run app.py."""
# Running the file directly opens the original HTML layout without dependencies.
# Streamlit's runner already imported streamlit before executing this module.
import sys
if __name__ == "__main__" and "streamlit" not in sys.modules:
    import webbrowser
    from pathlib import Path
    dashboard = Path(__file__).resolve().with_name("Palay_Verified.html")
    if not dashboard.is_file():
        raise SystemExit("Extract the complete ZIP before running app.py.")
    print("Open", dashboard)
    webbrowser.open(dashboard.as_uri())
    raise SystemExit(0)


from io import BytesIO
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from html import escape
from zipfile import BadZipFile
import calendar
import re

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st
from openpyxl import load_workbook
from scipy.stats import pearsonr, t

PROV = "Agusan del Sur"
P, A, Y, F, R, T = METRICS = [
    "Production",
    "Harvested area",
    "Yield",
    "Farmgate price",
    "Rainfall",
    "Temperature",
]
UNITS = dict(zip(METRICS, ["MT", "ha", "MT/ha", "₱/kg", "mm", "°C"]))
PERIODS = {
    "Annual": ["Annual"],
    "Semester": ["S1", "S2"],
}
LABEL = dict(
    zip(
        sum(PERIODS.values(), []),
        [
            "Annual",
            "S1 · Jan–Jun",
            "S2 · Jul–Dec",
        ],
    )
)
COLORS = ["#94d75a", "#f4c44f", "#70c9eb", "#deb5ee", "#e9ac7b"]
FIELDS = "Year,Locality,Production_S1,Production_S2,Area_S1,Area_S2,Price_S1,Price_S2,Rain_mm_S1,Rain_mm_S2,Temp_C_S1,Temp_C_S2,Annual_price".split(
    ","
)


def num(x):
    if x is None:
        return np.nan
    try:
        return float(
            str(x)
            .strip()
            .replace(",", "")
            .replace("mm", "")
            .replace("°", "")
            .replace("₱", "")
        )
    except ValueError:
        return np.nan


def read_excel(blob):
    book = load_workbook(BytesIO(blob), read_only=True, data_only=True)
    try:

        def rows(name):
            if name not in book.sheetnames:
                raise ValueError(
                    f"Missing worksheet: {name}. Use the original workbook layout."
                )
            return list(book[name].values)

        base = rows("Dataset-analysis")
        if str(base[0][0]).strip() != "Year" or "Production" not in str(base[0][3]):
            raise ValueError("Use the original Dataset-analysis column order.")
        prices = rows("Farmgate Price")
        monthly, semester = {}, {}
        for i, row in enumerate(prices):
            if "SEMESTRAL" in str(row[1]).upper() and pd.notna(num(row[0])):
                semester[int(row[0])] = [num(row[2]), num(prices[i + 1][2])]
        for r in rows("Weather"):
            for i in range(len(r) - 3):
                month = str(r[i + 1]).strip()[:3].title()
                if month in calendar.month_abbr[1:] and pd.notna(num(r[i])):
                    monthly[int(r[i]), list(calendar.month_abbr).index(month)] = (
                        num(r[i + 3]),
                        num(r[i + 2]),
                    )

        def climate(year, first, count):
            a = np.array(
                [
                    monthly.get((year, i), (np.nan, np.nan))
                    for i in range(first, first + count)
                ]
            )
            return a[:, 0].sum(), a[:, 1].mean()

        records = []
        for r in base[1:]:
            if r[0] is None and r[1] is None:
                continue
            yr, city = int(r[0]), str(r[1] or "").strip()
            s1, s2 = climate(yr, 1, 6), climate(yr, 7, 6)
            prices_s = semester.get(yr, [np.nan] * 2)
            records.append(
                [
                    yr,
                    city,
                    r[3],
                    r[4],
                    r[6],
                    r[7],
                    *prices_s,
                    s1[0],
                    s2[0],
                    s1[1],
                    s2[1],
                    r[12],
                ]
            )
        return pd.DataFrame(records, columns=FIELDS), monthly
    finally:
        book.close()


def parse(blob, csv=False):
    monthly = {}
    if csv:
        raw = pd.read_csv(BytesIO(blob), encoding="utf-8-sig")
        if not set(FIELDS).issubset(raw.columns):
            raise ValueError("Use the CSV template or the original Excel workbook.")
        raw = raw[FIELDS].copy()
    else:
        raw, monthly = read_excel(blob)
    raw["Locality"] = raw.Locality.fillna("").str.strip()
    for c in FIELDS[:1] + FIELDS[2:]:
        raw[c] = raw[c].map(num)
    if (
        raw.empty
        or raw.Locality.eq("").any()
        or not np.isfinite(raw.Year).all()
        or (raw.Year % 1 != 0).any()
    ):
        raise ValueError("Each row must have a year and locality.")
    raw["Year"] = raw.Year.astype(int)
    if raw.duplicated(["Locality", "Year"]).any():
        raise ValueError(
            "Duplicate locality and year. Keep one row per locality per year."
        )
    years = sorted(raw.Year.unique())
    if (
        len(years) < 4
        or years[-1] - years[0] + 1 != len(years)
        or len(raw) != len(years) * raw.Locality.nunique()
    ):
        raise ValueError(
            "Use at least four consecutive years with the same localities each year."
        )
    if raw[FIELDS[2:6]].isna().any().any() or (raw[FIELDS[2:6]] < 0).any().any():
        raise ValueError("Check semester production and area values.")
    if (raw.groupby("Year")[FIELDS[6:]].nunique(dropna=False) > 1).any().any():
        raise ValueError("Provincial price and weather must agree within each year.")
    records = []
    for row in raw.itertuples(index=False, name=None):
        yr, city, p1, p2, a1, a2, f1, f2, r1, r2, t1, t2, annual = row
        if pd.isna(annual):
            annual = (f1 + f2) / 2
        records.extend(
            [
                [yr, city, "Annual", p1 + p2, a1 + a2, annual, r1 + r2, (t1 + t2) / 2],
                [yr, city, "S1", p1, a1, f1, r1, t1],
                [yr, city, "S2", p2, a2, f2, r2, t2],
            ]
        )
    d = pd.DataFrame(
        records, columns=["Year", "Locality", "Period", P, A, F, R, T]
    )
    if (d[[P, A, F, R]] < 0).any().any() or np.isinf(d[[P, A, F, R, T]]).any().any():
        raise ValueError("Check values and units in the source data.")
    group = d.groupby(["Year", "Period"])
    province = (
        group[[P, A]]
        .sum(min_count=raw.Locality.nunique())
        .join(group[[F, R, T]].first())
        .reset_index()
    )
    province["Locality"] = PROV
    # Follow the study's whole-MT annual production and full-precision reported annual price.
    annual_rows = province.Period.eq("Annual")
    province.loc[annual_rows, P] = province.loc[annual_rows, P].round()
    d = pd.concat([d, province], ignore_index=True)
    d[Y] = d[P] / d[A].where(d[A] > 0)
    d.attrs["weather"] = {f"{y}-{m}": vals for (y,m),vals in monthly.items()}
    return d.sort_values(["Year", "Period", "Locality"])


def regression(y, x=None):
    y = np.asarray(y, dtype=float)
    x = (
        np.arange(1, len(y) + 1, dtype=float)
        if x is None
        else np.asarray(x, dtype=float)
    )
    slope, intercept = np.polyfit(x, y, 1)
    err = y - (intercept + slope * x)
    ss = np.sum(err**2)
    total = np.sum((y - y.mean()) ** 2)
    return (
        intercept,
        slope,
        (1 - ss / total if total else np.nan),
        np.mean(abs(err)),
        np.sqrt(ss / len(y)),
    )


def validation(y):
    y = np.asarray(y, dtype=float)
    n = len(y)
    x = np.arange(1, n + 1)
    a, b, *_ = regression(y[:-1])
    forecast = a + b * n
    pct = 100 * (forecast - y[-1]) / y[-1] if y[-1] else np.nan
    errors = []
    for i in x:
        a, b, *_ = regression(y[x != i], x[x != i])
        if y[i - 1]:
            errors.append(100 * abs((a + b * i - y[i - 1]) / y[i - 1]))
    return forecast, pct, np.mean(errors) if len(errors) == n else np.nan


def association(x, y):
    pairs = pd.DataFrame({"x": x, "y": y}).dropna()
    if len(pairs) < 3 or pairs.nunique().min() < 2:
        return np.nan, np.nan, len(pairs), "Unavailable"
    r, p = pearsonr(pairs.x, pairs.y)
    strength = ["Weak", "Moderate", "Strong", "Very strong"][
        sum(abs(r) >= v for v in (0.4, 0.7, 0.9))
    ]
    return (
        r,
        p,
        len(pairs),
        strength + (" positive" if r > 0 else " negative" if r < 0 else " · zero"),
    )


def value(k, v):
    if pd.isna(v):
        return "Unavailable"
    if k == F:
        price = Decimal(str(v)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        return f"₱{price:,.2f}/kg"
    return f"{v:,.2f} {UNITS[k]}"


def note(msg):
    st.markdown(f'<div class="note">{escape(str(msg))}</div>', unsafe_allow_html=True)


def table(df, key):
    frame = df.rename(columns={k: f"{k} ({u})" for k, u in UNITS.items()})
    frame.attrs.clear()
    st.dataframe(frame, hide_index=True, width="stretch")
    st.download_button(
        "↓ Export CSV",
        frame.to_csv(index=False, encoding=None).encode("utf-8-sig"),
        file_name=key + ".csv",
        mime="text/csv",
        key=key,
    )


def chart(fig):
    fig.update_layout(
        template="plotly_dark",
        paper_bgcolor="#223329",
        plot_bgcolor="#223329",
        font_color="#f0edd9",
        height=340,
        margin=dict(l=12, r=15, t=35, b=25),
        legend=dict(orientation="h", y=1.15),
    )
    fig.update_xaxes(gridcolor="#3b5344")
    fig.update_yaxes(gridcolor="#3b5344")
    st.plotly_chart(fig, width="stretch", theme=None)


def line(d, metric, group=None):
    fig = px.line(
        d,
        x="Year",
        y=metric,
        color=group,
        markers=True,
        color_discrete_sequence=COLORS,
        labels={metric: f"{metric} ({UNITS.get(metric, '%')})"},
    )
    fig.update_xaxes(dtick=1)
    if metric == F:
        fig.update_yaxes(tickprefix="₱")
    chart(fig)


def month_frame(d):
    monthly = d.attrs.get("weather", {})
    if not monthly:
        return pd.DataFrame()
    records = []
    for year in sorted(d.Year.unique()):
        for month in range(1, 13):
            rain, temp = monthly.get(f"{year}-{month}", (np.nan, np.nan))
            records.append([year, month, calendar.month_abbr[month], rain, temp])
    return pd.DataFrame(records, columns=["Year","Number","Month",R,T])


def month_plots(w, year, months, selected=None, source="Provincial"):
    part = w[w.Number.isin(months)]
    normal = part.groupby("Number")[[R,T]].mean()
    view = part[part.Year==year].copy()
    cols = st.columns(2)
    for col, k in zip(cols,[R,T]):
        with col:
            st.markdown("#### "+("Monthly rainfall · mm" if k==R else "Mean monthly temperature · °C"))
            if not view[k].notna().any():
                st.info("No monthly observations for this period.")
                continue
            if k==R:
                fig=px.bar(view,x="Month",y=k,color_discrete_sequence=[COLORS[2]])
            else:
                fig=px.line(view,x="Month",y=k,markers=True,color_discrete_sequence=[COLORS[1]])
            fig.update_traces(showlegend=True,name=str(year))
            fig.add_scatter(x=view.Month,y=view.Number.map(normal[k]),name="Same-month mean",
                            mode="lines+markers",line=dict(dash="dot",color="#bbd9a4"))
            if selected is not None:
                focus=view[view.Number==selected]
                fig.add_scatter(x=focus.Month,y=focus[k],mode="markers",showlegend=False,
                                marker=dict(size=14,color="#fcf7de",line=dict(color="#23362c",width=2)))
            fig.update_yaxes(title_text=UNITS[k])
            fig.update_xaxes(title_text=None)
            chart(fig)
    st.caption(f"{source} weather. The dotted line averages each calendar month across {w.Year.min()}–{w.Year.max()}, including the selected year. It is a study-period reference, not a long-term climate normal.")


def weather_pairs(w, loc, month, timing):
    # Each calendar month contributes one observation per year, never 12 copies of one harvest.
    period = "Annual" if timing=="Annual" else ("S1" if month<=6 else "S2")
    monthly = w[w.Number==month].copy()
    monthly["Harvest year"] = monthly.Year
    monthly["Period"] = period
    output = loc[loc.Period==period][["Year",P,A,Y,F]].rename(columns={"Year":"Harvest year"})
    pairs = monthly.merge(output,how="left",on="Harvest year",validate="many_to_one")
    return pairs.drop(columns="Number").rename(columns={"Year":"Weather year"})


def local_weather(blob,cities,years):
    raw=pd.read_csv(BytesIO(blob),encoding="utf-8-sig")
    columns=["Locality","Year","Month","Rainfall_mm","Temperature_C"]
    if not set(columns).issubset(raw):
        raise ValueError("Use the five columns from the municipal weather template.")
    data=raw[columns].copy()
    data["Locality"]=data.Locality.str.strip()
    for c in columns[1:]:
        data[c]=pd.to_numeric(data[c],errors="coerce")
    if data.empty or data.isna().any().any() or not np.isfinite(data[columns[1:]]).all().all():
        raise ValueError("Enter a locality, year, month, rainfall and temperature for each supplied observation.")
    if not data.Locality.isin(cities).all():
        raise ValueError("Use the municipality or city names from the template.")
    if not data.Year.isin(years).all() or not data.Month.isin(range(1,13)).all() or (data.Rainfall_mm<0).any():
        raise ValueError("Check year, month (1–12) and nonnegative rainfall.")
    if data.duplicated(["Locality","Year","Month"]).any():
        raise ValueError("Only one weather record is allowed per locality, year and month.")
    return data.rename(columns={"Month":"Number","Rainfall_mm":R,"Temperature_C":T})


def weather_for(place,w,local):
    if local is None or place==PROV:
        return w
    obs=local[local.Locality==place]
    return w[["Year","Number","Month"]].merge(obs[["Year","Number",R,T]],on=["Year","Number"],how="left",validate="one_to_one")


def municipal_results(d,w,local,cities,timing):
    # One comparison per calendar month, location and weather variable.
    # Use the same harvest period across years and never pool the localities.
    grids={c:weather_for(c,w,local) for c in cities}
    count=len(cities)*24
    rows=[]
    for m in range(1,13):
        proto=weather_pairs(w,d[d.Locality==PROV],m,timing)
        period=proto.Period.iloc[0]
        years=proto["Harvest year"].to_numpy()
        harvest=d[d.Period==period].pivot(index="Year",columns="Locality",values=P).reindex(years)
        for c in cities:
            weather=grids[c]
            sub=weather[weather.Number==m]
            output=harvest[c].to_numpy()
            row={"Locality":c,"Month":calendar.month_abbr[m],"Harvest":period}
            for k,step,prefix in [(R,100,"Rain"),(T,1,"Temp")]:
                vals=sub[k].to_numpy()
                valid=np.isfinite(vals)&np.isfinite(output)
                x,y=vals[valid],output[valid]
                slope=r=p=np.nan
                if len(x)>=3 and np.ptp(x)>0 and np.ptp(y)>0:
                    r,p=pearsonr(x,y)
                    slope=step*np.dot(x-x.mean(),y-y.mean())/np.sum((x-x.mean())**2)
                row[prefix+" pairs"]=len(x)
                row[prefix+" r"]=r
                row[prefix+" p"]=p
                row[prefix+" adj p"]=min(1.,p*count) if np.isfinite(p) else np.nan
                row["MT per 100 mm" if k==R else "MT per °C"]=slope
            rows.append(row)
    return pd.DataFrame(rows)


def comparison_panel(d,w,local,cities,year,month,timing,city,row):
    name=calendar.month_name[month]
    period=row.Period
    harvest_year=int(row["Harvest year"])
    label=f"{period} {harvest_year}"
    st.markdown("### Municipal comparison · "+name+" weather")
    st.caption("Pearson r compares years within each municipality or city. The selected year changes the displayed observations. All years contribute to each correlation.")
    summary=municipal_results(d,w,local,cities,timing)
    selected=summary[summary.Month==calendar.month_abbr[month]].copy()
    current=d[(d.Year==harvest_year)&(d.Period==period)&(d.Locality!=PROV)]
    selected=selected.merge(current[["Locality",P,A,Y,F]],how="left",on="Locality")
    for k in [R,T]:
        selected[k]=[weather_for(c,w,local).set_index(["Year","Number"])[k].get((year,month),np.nan) for c in selected.Locality]
    if local is None:
        note(f"All localities use the same provincial {name} weather. Differences in correlations reflect their separate production histories. No local weather observations are assumed.")
    else:
        note("Municipal rows use the uploaded local measurements only. Missing observations remain blank. The province retains its own workbook series.")
    st.markdown(f"#### {name} {year} weather and {label} harvest")
    if current.empty:
        st.info("There is no harvest record for this target period. Historical comparisons below use the years that can be matched.")
    else:
        table(selected[["Locality",R,T,P,A,Y,F]].round(3),"municipal_weather_harvest")
    st.markdown("#### Monthly associations across years")
    which=st.radio("Weather indicator",["Rainfall","Temperature"],horizontal=True,key="mun_metric")
    prefix="Rain" if which==R else "Temp"
    pivot=summary.pivot(index="Locality",columns="Month",values=prefix+" r").reindex(index=cities,columns=list(calendar.month_abbr)[1:])
    import plotly.graph_objects as go
    cells=[[f"{v:.2f}" if np.isfinite(v) else "—" for v in line] for line in pivot.to_numpy()]
    fig=go.Figure(go.Heatmap(z=pivot.to_numpy(),x=pivot.columns.tolist(),y=cities,zmin=-1,zmax=1,
        text=cells,texttemplate="%{text}",textfont=dict(size=11,color="white"),xgap=2,ygap=2,
        colorscale=[[0,"#975022"],[.5,"#283935"],[1,"#147158"]],colorbar=dict(title="r",thickness=12),
        hovertemplate="%{y} · %{x}<br>Pearson r = %{z:.4f}<extra></extra>",hoverongaps=False))
    fig.update_layout(template="plotly_dark",paper_bgcolor="#223329",plot_bgcolor="#13271f",
                      height=max(340,33*len(cities)+110),margin=dict(l=15,r=15,t=36,b=15),
                      font_color="#f0edd9")
    fig.update_yaxes(autorange="reversed",automargin=True)
    fig.update_xaxes(side="top",tickangle=0)
    st.plotly_chart(fig,width="stretch",theme=None)
    st.caption("Green indicates a positive association and amber a negative one. A blank or dash means fewer than three usable pairs or no variation. January to December refer to weather months.")
    st.markdown(f"#### {name} · {which.lower()} and production")
    unit="MT per 100 mm" if which==R else "MT per °C"
    st.latex(r"b=\frac{\sum_i(x_i-\bar{x})(y_i-\bar{y})}{\sum_i(x_i-\bar{x})^2}")
    st.caption("The fitted slope describes how output varied with weather in the observed years. Rainfall slopes are multiplied by 100 for readability. Each fit uses one weather variable and no other controls.")
    table(selected[["Locality",prefix+" pairs",prefix+" r",prefix+" p",prefix+" adj p",unit]].round(4),"municipal_associations")
    if city!=PROV:
        entry=selected[selected.Locality==city].iloc[0]
        slope=entry[unit]
        if pd.notna(slope):
            note(f"{city} · {name} across years. The fitted difference was {slope:+,.2f} {unit} for {period} output. This is an association, not a measured loss or gain caused by weather.")
        else:
            note(f"{city} has insufficient variation or too few complete observations for this comparison.")
    valid=summary[["Rain adj p","Temp adj p"]].stack()
    if len(valid):
        st.caption(f"{int((valid<.05).sum())} comparisons met the 5% threshold after Bonferroni adjustment across both weather variables, all months and all localities for this timing. Tests are exploratory and may be sensitive to individual years.")
    else:
        st.caption("No correlations could be estimated from the available paired values.")
    st.download_button("↓ All municipalities and months · CSV",summary.assign(Timing=timing,Weather_source="Municipal" if local is not None else "Provincial").to_csv(index=False).encode("utf-8-sig"),"municipal_monthly_analysis.csv")


def describe_changes(now, prior, label):
    changes=[]
    for key in [P,R,T]:
        diff=now[key]-prior[key]
        if np.isfinite(diff):
            changes.append(f"{key.lower()} {diff:+,.2f} {UNITS[key]}")
    if len(changes)==3:
        note(label+" · "+", ".join(changes)+". These changes alone cannot identify a weather effect.")

def weather_page(d,cities,ys):
    w=month_frame(d)
    if w.empty:
        st.info("Monthly weather requires the original Excel workbook. The CSV template contains semester totals only.")
        return
    base_weather=w
    local=None
    with st.expander("Optional municipal weather measurements"):
        st.caption("Use a CSV with monthly totals in millimeters and mean temperatures in °C. Remove rows without observations. This file applies only to Correlations → Monthly weather. Other pages use the provincial workbook.")
        template=pd.MultiIndex.from_product([cities,sorted(ys),range(1,13)],names=["Locality","Year","Month"]).to_frame(index=False)
        template["Rainfall_mm"]=""
        template["Temperature_C"]=""
        st.download_button("↓ Municipal weather template",template.to_csv(index=False).encode("utf-8-sig"),"municipal_weather_template.csv")
        local_file=st.file_uploader("Local observations (optional)",type=["csv"],key=f"municipal_{st.session_state.upload_key}")
        if local_file is not None:
            try:
                local=local_weather(local_file.getvalue(),cities,ys)
            except (ValueError,AttributeError,UnicodeError) as err:
                st.warning(str(err))
                return
    c1,c2,c3,c4=st.columns([1,1.3,1.8,1.6])
    year=c1.selectbox("Weather year",ys[::-1])
    month=c2.selectbox("Weather month",range(1,13),format_func=lambda m:calendar.month_name[m])
    city=c3.selectbox("Harvest location",[PROV]+cities)
    options=["Same semester","Annual"]
    timing=c4.selectbox("Compare with production in",options)
    loc=d[d.Locality==city]
    w=weather_for(city,base_weather,local)
    pairs=weather_pairs(w,loc,month,timing)
    row=pairs[pairs["Weather year"]==year].iloc[0]
    name=calendar.month_name[month]
    label=f"{row.Period} {int(row['Harvest year'])}"
    source=city if local is not None and city!=PROV else "Provincial"
    st.subheader(f"{name} {year} · {source} weather")
    st.caption("Rainfall is the monthly total. Temperature is the monthly mean. Select a location for its production history. The workbook supplies provincial weather unless a local CSV is loaded.")
    cols=st.columns(3)
    for col,k in zip(cols,[R,T]):
        mean=pairs[k].mean()
        diff=row[k]-mean
        delta=f"{diff:+.2f} {UNITS[k]} vs. {name} mean" if np.isfinite(diff) else None
        col.metric(k,value(k,row[k]),delta,delta_color="off")
    cols[2].metric(f"{label} production",value(P,row[P]))
    for col,k in zip(st.columns(3), [A,Y,F]):
        col.metric("Provincial farmgate price" if k==F else k,value(k,row[k]))
    st.caption(f"{city} · {label} harvest and provincial price. Weather refers to {name} {year}. Exact harvest dates are unavailable.")
    if pd.isna(row[P]):
        note(f"The workbook has no complete {label} harvest for {city}. This observation is excluded from the production correlations.")
    else:
        note(f"{city} produced {value(P,row[P])} on {value(A,row[A])} in {label}. The provincial price was {value(F,row[F])}. Production covers the full period.")
        prior=pairs[pairs["Weather year"]==year-1]
        if len(prior):
            describe_changes(row,prior.iloc[0],f"{name} weather and {row.Period} production compared with the previous year")
    month_plots(w,year,range(1,13),month,source)
    selected=w[w.Year==year]
    if selected[[R,T]].notna().all().all():
        wet=selected.loc[selected[R].idxmax()]
        hot=selected[T].max()
        hot_names=", ".join(selected.loc[selected[T]==hot,"Month"])
        note(f"{wet.Month} had the highest rainfall ({value(R,wet[R])}). The highest monthly mean temperature was {value(T,hot)} in {hot_names}.")
    with st.expander("Monthly weather table and CSV download"):
        table(selected[["Year","Month",R,T]].round(2),"monthly_weather")
        st.download_button("↓ All years · monthly weather",w[["Year","Month",R,T]].rename(columns={R:"Rainfall (mm)",T:"Temperature (°C)"}).to_csv(index=False).encode("utf-8-sig"),"weather_all_years.csv")
    st.markdown(f"### {name} weather and palay production · {city}")
    st.markdown("**Pearson correlation across years · Two-sided tests**")
    st.caption("Each point pairs the selected calendar month with the corresponding semester or annual harvest in the same year.")
    st.latex(r"r=\frac{\sum(x_i-\bar x)(y_i-\bar y)}{\sqrt{\sum(x_i-\bar x)^2\sum(y_i-\bar y)^2}}")
    for col,k in zip(st.columns(2),[R,T]):
        with col:
            r,p,n,strength=association(pairs[k],pairs[P])
            st.markdown(f"#### {k} vs. production")
            if not np.isfinite(r):
                note(f"Correlation unavailable for {n} complete pairs. At least three pairs and variation in both measures are needed.")
                continue
            st.markdown(f"**r = {r:.3f}** · p = {p:.4f} · {n} pairs")
            st.caption(f"Adjusted p = {min(1.,24*p):.4f} across 24 monthly tests.")
            plot=pairs.dropna(subset=[k,P])
            fig=px.scatter(plot,x=k,y=P,text="Weather year",hover_data=["Harvest year","Period"],
                           labels={k:f"{name} {k.lower()} ({UNITS[k]})",P:"Period production (MT)"})
            fig.update_traces(textposition="top center",marker=dict(size=11,color=[COLORS[1] if y==year else COLORS[0] for y in plot["Weather year"]]))
            chart(fig)
            note(f"{strength} association. "+("Higher" if r>0 else "Lower" if r<0 else "Similar")+f" output tended to accompany {('wetter' if k==R else 'warmer')} {name} conditions." if r else "No linear association.")
    st.caption("These comparisons are exploratory. With few years, estimates can change sharply. Harvested area, crop timing and management may also influence output. A correlation cannot establish how many tons rainfall or temperature caused or prevented.")
    table(pairs.round(4),"weather_and_harvest")
    comparison_panel(d,base_weather,local,cities,year,month,timing,city,row)
    st.markdown(f"### All months · {city} production")
    st.caption("Each row is a separate comparison across years using the selected timing. The adjusted p-values account for 24 comparisons using the Bonferroni method. Blank entries indicate too few pairs or constant values.")
    rows=[]
    for m in range(1,13):
        a=weather_pairs(w,loc,m,timing)
        record=[calendar.month_abbr[m],a.Period.iloc[0]]
        for k in [R,T]:
            r,p,n,_=association(a[k],a[P])
            record.extend([n,r,p,min(1.,p*24) if np.isfinite(p) else np.nan])
        rows.append(record)
    result=pd.DataFrame(rows,columns=["Month","Harvest","Rain pairs","Rain r","Rain p","Rain adjusted p","Temp pairs","Temp r","Temp p","Temp adjusted p"])
    fig=px.bar(result,x="Month",y=["Rain r","Temp r"],barmode="group",color_discrete_sequence=[COLORS[2],COLORS[1]])
    fig.update_yaxes(range=[-1.05,1.05],title="Pearson r",zeroline=True,zerolinecolor="#e6e3c3")
    fig.update_layout(legend_title_text="")
    chart(fig)
    adjusted=result[["Rain adjusted p","Temp adjusted p"]]
    count=int((adjusted < .05).sum().sum())
    if adjusted.notna().any().any():
        note(f"After adjustment within this location, {count} monthly associations met the 5% threshold for {city}. An inconclusive result does not rule out weather effects.")
    table(result.round(4),"monthly_correlations")


def main():
    st.set_page_config(
        page_title="Palay | Agusan del Sur", page_icon="🌾", layout="wide"
    )
    st.markdown(
        """<style>
    .stApp{background:linear-gradient(#17231c,#121c16);color:#f1ead2;font-family:"Segoe UI",system-ui,sans-serif}
    header[data-testid=stHeader]{display:none}
    .block-container{max-width:1650px;padding:12px 2% 16px}
    [data-testid=stVerticalBlock]{gap:.7rem}
    .hero{margin-bottom:10px;background:linear-gradient(100deg,#0f3a1a,#2d6a24 55%,#b08a0c 130%);padding:13px 22px;border-radius:16px;border-bottom:5px solid #f2b705;box-shadow:0 3px 12px #0006;position:relative;overflow:hidden;color:white}
    .hero:after{content:"";position:absolute;inset:0;background:url("data:image/svg+xml,%3Csvg%20xmlns%3D%27http%3A%2F%2Fwww.w3.org%2F2000%2Fsvg%27%20width%3D%27140%27%20height%3D%27110%27%20viewBox%3D%270%200%20140%20110%27%3E%3Cpath%20d%3D%27M20%20110%20C22%2070%2040%2040%2085%2012%27%20fill%3D%27none%27%20stroke%3D%27white%27%20stroke-opacity%3D%27.25%27%20stroke-width%3D%272.5%27%2F%3E%3Cg%20fill%3D%27white%27%20fill-opacity%3D%27.30%27%3E%3Cellipse%20cx%3D%2730%27%20cy%3D%2762%27%20rx%3D%273.5%27%20ry%3D%278%27%20transform%3D%27rotate%28-25%2030%2062%29%27%2F%3E%3Cellipse%20cx%3D%2744%27%20cy%3D%2748%27%20rx%3D%273.5%27%20ry%3D%278%27%20transform%3D%27rotate%28-40%2044%2048%29%27%2F%3E%3Cellipse%20cx%3D%2760%27%20cy%3D%2735%27%20rx%3D%273.5%27%20ry%3D%278%27%20transform%3D%27rotate%28-55%2060%2035%29%27%2F%3E%3Cellipse%20cx%3D%2776%27%20cy%3D%2722%27%20rx%3D%273.5%27%20ry%3D%278%27%20transform%3D%27rotate%28-65%2076%2022%29%27%2F%3E%3Cellipse%20cx%3D%2736%27%20cy%3D%2778%27%20rx%3D%273.5%27%20ry%3D%278%27%20transform%3D%27rotate%2810%2036%2078%29%27%2F%3E%3Cellipse%20cx%3D%2752%27%20cy%3D%2760%27%20rx%3D%273.5%27%20ry%3D%278%27%20transform%3D%27rotate%28-5%2052%2060%29%27%2F%3E%3Cellipse%20cx%3D%2768%27%20cy%3D%2746%27%20rx%3D%273.5%27%20ry%3D%278%27%20transform%3D%27rotate%28-15%2068%2046%29%27%2F%3E%3Cellipse%20cx%3D%2784%27%20cy%3D%2732%27%20rx%3D%273.5%27%20ry%3D%278%27%20transform%3D%27rotate%28-25%2084%2032%29%27%2F%3E%3C%2Fg%3E%3C%2Fsvg%3E") right bottom repeat-x;opacity:.8;pointer-events:none}
    .hero b,.hero div{position:relative;z-index:1;text-shadow:0 1px 4px #123b20}
    .hero b{font-size:clamp(20px,2vw,27px);font-weight:800}.hero div{font-size:13px}
    .note{background:#2b2e1e;border-left:5px solid #f2b705;border-radius:8px;padding:9px 12px;font-size:14px;color:#f1ead2;line-height:1.42;margin:4px 0}
    [data-testid=stMetric],.methodcard,.indicators article,[data-testid=stPlotlyChart]{background:#223329;border:1px solid #37503f;border-radius:14px;padding:12px;box-shadow:0 2px 8px #0004}
    [data-testid=stMetric],.indicators article{border-top:5px solid #f2b705}
    .indicators{margin:12px 0;display:grid;grid-template-columns:repeat(6,minmax(0,1fr));gap:12px}
    .indicators article:nth-last-child(-n+2){border-top-color:#5bb4e0}
    .indicators b,.methodcard small{color:#e6bc79;letter-spacing:.055em;font-size:11.5px;text-transform:uppercase;display:block}
    .indicators strong{display:block;color:white;font-size:clamp(18px,1.56vw,26px);font-weight:800;margin:5px 0}
    .indicators small{font-size:12px;color:#cee5be}
    .methodcard{border-left:5px solid #f2b705;margin:4px 0;font-size:14px}
    .methodcard small{color:#f2c64a;font-weight:700;margin-bottom:4px}
    [data-testid=stMetricValue]{font-size:clamp(18px,1.7vw,26px);color:white}
    .stApp h2,.stApp h3,.stApp h4{color:#d7ecae;font-size:19px;padding:6px 0}
    .stApp [data-testid=stCaptionContainer] p{color:#bcc7ab}
    .stApp [data-testid=stFileUploaderDropzone]{background:#223329;border:1px dashed #537253}
    .st-key-page [role=radiogroup]{display:flex;gap:5px;border-bottom:2px solid #37503f;flex-wrap:wrap}
    .st-key-page [role=radiogroup] label{padding:9px 14px;margin:0;border-radius:10px 10px 0 0;border-bottom:4px solid transparent}
    .st-key-page [role=radiogroup] label p{font-size:14px;font-weight:700;color:#bcc7ab}
    .st-key-page label:has(input:checked){background:#223329;border-bottom-color:#f2b705!important}
    .st-key-page label:has(input:checked) p{color:#f2b705}
    .st-key-page label:focus-within{outline:1px solid #edc561}
    .st-key-page label:hover{background:#304735}
    [data-testid=stBaseButton-primary]{background:#f2b705;color:#15391c;border:none;font-weight:800}
    .st-key-welcome{max-width:790px;margin:7vh auto 0;padding:25px;border:2px dashed #608361;background:#223329;text-align:center;border-radius:16px}
    .field{margin-top:20px;border-radius:10px;background:linear-gradient(90deg,#0f3a1a,#2d6a24,#b08a0c,#2d6a24,#0f3a1a);height:26px;letter-spacing:8px;overflow:hidden;white-space:nowrap;text-align:center}
    @media(max-width:1150px){.indicators{grid-template-columns:repeat(3,1fr)}}@media(max-width:650px){.indicators{grid-template-columns:repeat(2,1fr)}.st-key-page [role=radiogroup] label{padding:7px}}
    </style><div class="hero"><b>🌾 Palay Production Dashboard — Agusan del Sur</b><div>Production · Harvested area · Yield · Farmgate price · Monthly weather</div></div>""",
        unsafe_allow_html=True,
    )
    ready = "parsed" in st.session_state or st.session_state.get("bundled", False)
    if ready:
        box = st.expander("Upload or clear dataset",expanded=False)
    else:
        box = st.container(key="welcome")
        box.markdown("### Upload your palay dataset")
    key = st.session_state.setdefault("upload_key", 0)
    upload = box.file_uploader(
        "Upload dataset", type=["xlsm", "xlsx", "csv"], key=f"upload_{key}"
    )
    bundled = Path(__file__).resolve().parent / "data" / "PalayDataset.xlsm"
    if upload is not None:
        st.session_state["bundled"] = False
    elif bundled.is_file() and not st.session_state.get("bundled", False):
        if box.button("Use included dataset", type="primary"):
            st.session_state["bundled"] = True
            st.rerun()
    if upload is None and not st.session_state.get("bundled", False):
        st.session_state.pop("parsed", None)
        box.download_button(
            "↓ Blank CSV template", ",".join(FIELDS) + "\n", "Palay_input.csv"
        )
        box.caption(
            "Excel supports monthly weather analysis. CSV supports annual and semester summaries."
        )
        return
    if box.button("Clear dataset"):
        st.session_state.pop("parsed", None)
        st.session_state["bundled"] = False
        st.session_state.upload_key += 1
        st.rerun()
    try:
        blob = bundled.read_bytes() if upload is None else upload.getvalue()
        csv = upload is not None and upload.name.lower().endswith(".csv")
        cached = st.session_state.get("parsed")
        if cached is None or cached[0] != blob or cached[1] != csv:
            cached = (blob, csv, parse(blob, csv))
            st.session_state["parsed"] = cached
        d = cached[2]
        if not ready:
            st.rerun()
    except (ValueError, TypeError, IndexError, KeyError, BadZipFile, OSError) as e:
        st.warning(f"Please check the workbook layout. {e}")
        return
    render(d)
    st.markdown('<div class="field">'+'🌾'*95+'</div>',unsafe_allow_html=True)
    st.caption("Agusan del Sur State University · Pradas & Penaflor · Trends in Palay Production in Agusan del Sur")


def render(d):
    cities = sorted(set(d.Locality) - {PROV})
    ys = sorted(d.Year.unique())
    end = int(ys[-1])
    pages = [
        "Overview",
        "Trends",
        "Growth",
        "Correlations",
        "Forecasts",
        "Model evaluation",
    ]
    page = st.radio("Analysis", pages, horizontal=True, label_visibility="collapsed",key="page")
    methods = {
        "Overview": ("Descriptive statistics · period totals and averages", "Sum production (MT) and harvested area (ha). Divide total MT by total ha for yield. Use the provincial price in ₱/kg, total rainfall in mm and mean temperature in °C."),
        "Trends": ("Descriptive time series · observed harvests", "Annual production and area equal S1 + S2. Yield = total MT ÷ total ha. Farmgate price uses the reported provincial average (₱/kg), or the two semester prices averaged if the annual figure is missing."),
        "Growth": ("Year-on-year percentage change", "Growth = 100 × (current − previous) ÷ previous. Each indicator uses the same period one year earlier. Annual growth compares full years."),
        "Correlations": ("Pearson product–moment correlation · two-sided test", "Compare production with area, yield, price, rainfall and temperature across years for the same period. The final table compares municipalities within each year. Tests use α = 0.05."),
        "Monthly weather": ("Pearson correlation and simple linear regression", "Pair one calendar month per year with the selected harvest period. Slopes show differences in MT per 100 mm of rain or 1 °C. These exploratory associations cannot establish cause."),
        "Forecasts": ("Forecasting model · simple linear regression (OLS)", "Ordinary least squares fits Ŷ = a + bt separately to each provincial annual series. The slope b is the estimated change per year. Projections extend the fitted trend for five years."),
        "Model evaluation": ("Linear trend model · historical fit and validation", "R² measures the share of variation explained in the fitted years. MAE and RMSE measure errors in each indicator’s units. A final-year holdout tests a forecast on unseen data.")
    }
    if page=="Correlations":
        choice=st.radio("Correlation analysis",["Production relationships","Monthly weather"],horizontal=True)
        if choice=="Monthly weather":
            page=choice
    heading, detail = methods[page]
    st.markdown(f'<div class="methodcard"><small>{heading}</small>{detail}</div>', unsafe_allow_html=True)
    annual = d[(d.Locality == PROV) & (d.Period == "Annual")].set_index("Year")[METRICS]
    if page=="Monthly weather":
        weather_page(d,cities,ys)
        return
    if page in pages[-2:]:
        model(annual, page, end)
        return
    mode = st.radio("Time period", list(PERIODS), horizontal=True)
    c1, c2, c3, c4 = st.columns([1, 1.7, 1.4, 1.4])
    year = c1.selectbox("Year", ys[::-1])
    city = c2.selectbox("Location", [PROV] + cities)
    period = c3.selectbox("Period", PERIODS[mode], format_func=LABEL.get)
    m = c4.selectbox("Indicator", METRICS[:4])
    loc = d[d.Locality == city]
    history = loc[loc.Period == period].set_index("Year")[METRICS]
    now = history.loc[year]
    area = d[(d.Year == year) & (d.Period == period) & (d.Locality != PROV)]
    st.subheader(f"{city} · {year} · {LABEL[period]}")
    st.caption(
        "Farmgate prices and weather are provincial. Temperature is the period mean. Exact harvest dates are unavailable."
    )
    if now[A] == 0:
        note("Yield is unavailable because the recorded harvested area is zero.")
    if page == "Overview":
        cards=[]
        for k in [F,A,P,Y,R,T]:
            old=history[k].get(year-1,np.nan)
            delta="Base year" if year==ys[0] else "Comparison unavailable"
            if np.isfinite(now[k]) and np.isfinite(old):
                if k==T:
                    delta=f"{now[k]-old:+.2f} °C vs {year-1}"
                elif old:
                    delta=f"{100*(now[k]-old)/old:+.2f}% vs {year-1}"
            v=value(k,now[k])
            if k in [A,P] and np.isfinite(now[k]) and float(now[k]).is_integer():
                v=f"{now[k]:,.0f} {UNITS[k]}"
            unit = "<small>Philippine pesos per kg</small>" if k==F else ""
            cards.append(f"<article><b>{k}</b><strong>{v}</strong>{unit}<small>{delta}</small></article>")
        st.markdown('<div class="indicators">'+"".join(cards)+"</div>",unsafe_allow_html=True)
        st.markdown("#### Harvest and weather by period")
        shown=loc[(loc.Year==year)&loc.Period.isin(["S1","S2","Annual"])].copy()
        shown["Period"]=pd.Categorical(shown.Period,["S1","S2","Annual"],ordered=True)
        shown=shown.sort_values("Period")
        shown["Period"]=shown.Period.map(LABEL)
        table(shown[["Period",F,A,P,Y,R,T]].round({P:2,A:2,Y:2,F:4,R:2,T:2}),"period_summary")
        note(f"{city} produced {value(P,now[P])} on {value(A,now[A])} in {LABEL[period]} {year}. The provincial farmgate price was {value(F,now[F])}.")
        if year-1 in history.index:
            describe_changes(now,history.loc[year-1],f"{LABEL[period]} {year} vs. {year-1}")
        st.markdown("#### Municipal harvest comparison · "+str(year)+" · "+LABEL[period])
        table(area[["Locality",F,A,P,Y,R,T]].sort_values(P,ascending=False).round({P:2,A:2,Y:2,F:4,R:2,T:2}),"harvest_by_place")
        st.caption("Price and weather are shared provincial observations. The harvested area counts each harvest.")
        with st.expander("Annual formulas"):
            st.latex(r"P=P_{S1}+P_{S2}\qquad A=A_{S1}+A_{S2}\qquad Y=P/A")
            st.latex(r"\bar{F}_{sem}=(F_{S1}+F_{S2})/2")
            st.caption("Provincial annual production is rounded to whole MT. The semester mean is used only when the reported annual price is missing.")
        for column,variable in zip(st.columns(2),[A,F]):
            with column:
                st.markdown("#### Production vs. "+variable.lower())
                r,pv,pairs,_=association(history[P],history[variable])
                sample=history[[P,variable]].dropna().reset_index()
                if len(sample):
                    fig=px.scatter(sample,x=variable,y=P,text="Year",labels={P:"Production (MT)",variable:variable+" ("+UNITS[variable]+")"})
                    fig.update_traces(textposition="top center",marker=dict(size=11,color=[COLORS[1] if t==year else COLORS[0] for t in sample.Year]))
                    chart(fig)
                if np.isfinite(r):
                    note(f"Pearson r = {r:.4f} · p = {pv:.4f} · {pairs} paired years")
        weather = month_frame(d)
        if not weather.empty:
            size={"Annual":12,"Semester":6}[mode]
            start=1 if mode=="Annual" else (int(period[1])-1)*size+1
            st.markdown("#### Monthly rainfall and temperature")
            month_plots(weather,year,range(start,start+size))
            st.caption("Open Correlations → Monthly weather to compare each month with production across years.")
        rain_r, rain_p, pairs, _ = association(history[P], history[R])
        if np.isfinite(rain_r):
            note(
                f"Rainfall and production across {pairs} years for {LABEL[period]} had r = {rain_r:.4f} and p = {rain_p:.4f}. This does not isolate rainfall’s effect on one harvest."
            )
        temp_r,temp_p,temp_n,_=association(history[P],history[T])
        if np.isfinite(temp_r):
            note(f"Mean temperature and production across {temp_n} years for {LABEL[period]} had r = {temp_r:.4f} and p = {temp_p:.4f}.")
        line(history.reset_index(), m)
        table(history.reset_index().round(4), "period_history")
        st.markdown("#### Descriptive statistics")
        table(
            history.agg(["mean", "min", "max", "std"])
            .rename(index={"std": "Sample SD"})
            .rename_axis("Statistic")
            .reset_index()
            .round(3),
            "statistics",
        )
    elif page == "Trends":
        st.markdown("**Trend analysis · Observed values by period**")
        periods = ["Annual", "S1", "S2"] if mode == "Annual" else PERIODS[mode]
        trends = loc[loc.Period.isin(periods)]
        for idx, k in enumerate(METRICS[:4]):
            if idx % 2 == 0:
                cols = st.columns(2)
            with cols[idx % 2]:
                st.markdown("#### " + k + " · " + UNITS[k])
                line(trends, k, "Period")
                a = history[k].dropna()
                if len(a):
                    note(
                        f"{LABEL[period]} peaked in {a.idxmax()} at {value(k,a.max())}."
                    )
        table(trends[["Year", "Period"] + METRICS[:4]].round(4), "observed_trends")
        st.markdown("#### Municipal and provincial comparison")
        for col,metric in zip(st.columns(2),[P,A]):
            with col:
                st.markdown("#### Municipal trends · "+metric+" ("+UNITS[metric]+")")
                line(d[(d.Period==period)&(d.Locality!=PROV)],metric,"Locality")
        compare = area[["Locality", P, A, Y]].copy()
        province = d[
            (d.Year == year) & (d.Period == period) & (d.Locality == PROV)
        ].iloc[0]
        for k in [P, A]:
            compare[k + " share %"] = (
                100 * compare[k] / province[k] if province[k] > 0 else np.nan
            )
        bar_metric = m if m != F else P
        if compare[bar_metric].notna().any():
            chart(
                px.bar(
                    compare.sort_values(bar_metric),
                    x=bar_metric,
                    y="Locality",
                    orientation="h",
                    color_discrete_sequence=COLORS,
                    labels={bar_metric: bar_metric + " (" + UNITS[bar_metric] + ")"},
                )
            )
        table(compare.sort_values(A, ascending=False).round(3), "municipal_comparison")
        note(
            f"Provincial output was {value(P,province[P])} across {value(A,province[A])}."
        )
    elif page == "Growth":
        st.markdown("**Year-on-year growth · Same period in consecutive years**")
        st.latex(r"\mathrm{Growth}=\frac{X_t-X_{t-1}}{X_{t-1}}\times100\%")
        rates = (
            history[METRICS[:4]]
            .pct_change(fill_method=None)
            .replace([np.inf, -np.inf], np.nan)
            * 100
        )
        if pd.notna(rates.loc[year, m]):
            note(
                f"{m} changed by {rates.loc[year,m]:+.2f}% from {year-1} to {year} for {LABEL[period]}."
            )
        chart(
            px.bar(
                rates.reset_index(),
                x="Year",
                y=m,
                labels={m: m + " growth (%)"},
                color_discrete_sequence=COLORS,
            )
        )
        table(
            rates.rename(columns=lambda k: k + " (%)").reset_index().round(2),
            "annual_growth",
        )
        st.caption("A missing or zero prior value leaves growth undefined.")
        st.markdown("#### Harvest breakdown · metric tons (MT)")
        harvest = loc.pivot(index="Year", columns="Period", values=P)[["S1", "S2"]]
        harvest["Annual MT"] = harvest.S1 + harvest.S2
        for k in ["S1", "S2"]:
            harvest[k + " share %"] = (
                100 * harvest[k] / harvest["Annual MT"].replace(0, np.nan)
            )
        table(harvest.reset_index().round(2), "semester_harvest")
    else:
        relationships(d, history, period, city, cities, year)


def relationships(d, history, period, city, cities, year):
    st.markdown("#### "+city+" · paired observations by year")
    table(history.reset_index().round(4),"paired_years")
    if period=="Annual" and city==PROV:
        with st.expander("How price aggregation and temperature rounding affect Pearson r"):
            half=d[(d.Locality==PROV)&d.Period.isin(["S1","S2"])].copy()
            half[T]=half[T].round(2)
            alt=half.groupby("Year")[[F,T]].mean().reindex(history.index)
            alt=alt.where(half.groupby("Year")[[F,T]].count().reindex(history.index)==2)
            rows=[]
            for key in [F,T]:
                for label,values in [("Main",history[key]),("Alternative",alt[key])]:
                    coef,pval,count,_=association(history[P],values)
                    rows.append([key,label,coef,pval,count])
            table(pd.DataFrame(rows,columns=["Indicator","Calculation","r","Two-sided p","Pairs"]).round(4),"input_choices")
            st.caption("Main uses the reported annual price when available and unrounded mean temperatures. The alternative averages two semester prices and averages semester temperatures rounded to two decimals. This comparison does not change other results.")
    k = st.selectbox("Compare production with", METRICS[1:])
    st.markdown("**Pearson product–moment correlation · Two-sided test at α = 0.05**")
    st.latex(
        r"r=\frac{\sum(x_i-\bar x)(y_i-\bar y)}{\sqrt{\sum(x_i-\bar x)^2\sum(y_i-\bar y)^2}}"
    )
    r, p, n, strength = association(history[P], history[k])
    if np.isfinite(r):
        note(
            f"{city} · {LABEL[period]} across {n} years. {strength} association (r = {r:.4f}, p = {p:.4f}). "
            + ("Significant at 5%." if p < 0.05 else "Not significant at 5%.")
        )
    else:
        note("Insufficient variation or fewer than three complete pairs.")
    st.caption(
        "Each point represents the same period in one year. Associations cannot establish cause. Yield contains production in its formula."
    )
    for i, v in enumerate([A, F] + ([] if k in [A, F] else [k])):
        if i % 2 == 0:
            cols = st.columns(2)
        with cols[i % 2]:
            st.markdown(f"#### Production vs. {v.lower()}")
            frame = history.reset_index().dropna(subset=[v, P])
            if len(frame):
                fig = px.scatter(
                    frame,
                    x=v,
                    y=P,
                    text="Year",
                    labels={P: "Production (MT)", v: v + " (" + UNITS[v] + ")"},
                )
                fig.update_traces(
                    textposition="top center",
                    marker=dict(
                        size=10, color=[COLORS[int(y == year)] for y in frame.Year]
                    ),
                )
                chart(fig)

    def result(frame, variable):
        coef, prob, nobs, label = association(frame[P], frame[variable])
        return [coef, coef**2, prob, nobs, label]

    headers = ["r", "r²", "p-value", "Pairs", "Strength"]
    table(
        pd.DataFrame(
            [[v] + result(history, v) for v in METRICS[1:]],
            columns=["Variable"] + headers,
        ).round(4),
        "relationships",
    )
    st.markdown("#### Municipal production vs. " + k.lower())
    subset = d[(d.Period == period) & (d.Locality != PROV)]
    table(
        pd.DataFrame(
            [[c] + result(g, k) for c, g in subset.groupby("Locality")],
            columns=["Municipality / city"] + headers,
        ).round(4),
        "municipal_correlations",
    )
    st.markdown("#### Within-year comparison across localities")
    rows = [
        [y, association(g[P], g[A])[0], association(g[P], g[Y])[0]]
        for y, g in subset.groupby("Year")
    ]
    table(
        pd.DataFrame(rows, columns=["Year", "Area r", "Yield r"]).round(4),
        "within_year",
    )
    st.caption(
        "These rows compare localities within each year. Provincial prices and weather do not vary by locality. Tests are exploratory and unadjusted for multiple comparisons."
    )


def model(annual, page, end):
    st.caption(
        "Provincial annual models only · The forecast assumes continuation of the fitted trend."
    )
    m = st.selectbox("Indicator", METRICS[:4])
    n = len(annual)
    x = np.arange(1, n + 1)
    future = np.arange(n + 1, n + 6)
    forecast = pd.DataFrame({"Year": np.arange(end + 1, end + 6)})
    metrics, tests, bounds = [], [], []
    for k in METRICS[:4]:
        y = annual[k].to_numpy(float)
        if not np.isfinite(y).all():
            st.info(f"{k} omitted because annual values are missing.")
            continue
        a, b, r2, mae, rmse = regression(y)
        forecast[k] = a + b * future
        metrics.append([k + " (" + UNITS[k] + ")", b, r2, mae, rmse])
        h, e, loo = validation(y)
        tests.append([k, y[-1], h, e, abs(e), loo])
        half = (
            t.ppf(0.975, n - 2)
            * rmse
            * np.sqrt(
                n
                / (n - 2)
                * (
                    1
                    + 1 / n
                    + (future[-1] - x.mean()) ** 2 / np.sum((x - x.mean()) ** 2)
                )
            )
        )
        point = a + b * future[-1]
        bounds.append([k + " (" + UNITS[k] + ")", point - half, point, point + half])
    if m not in forecast:
        return
    a, b, r2, mae, rmse = regression(annual[m])
    if page == "Forecasts":
        st.markdown("### Linear trend model · Ordinary least squares")
        st.latex(r"Y_t=a+bt")
        note(
            f"{m} · Ŷ = {a:,.4f} {('+' if b>=0 else '−')} {abs(b):,.4f} × t. The first year ({int(annual.index[0])}) is t = 1. The {end+5} projection is {value(m,forecast[m].iloc[-1])}."
        )
        fig = px.line(
            annual.reset_index(),
            x="Year",
            y=m,
            markers=True,
            color_discrete_sequence=COLORS,
        )
        fig.add_scatter(
            x=[end] + forecast.Year.tolist(),
            y=[annual[m].iloc[-1]] + forecast[m].tolist(),
            mode="lines+markers",
            name="Forecast",
            line=dict(dash="dash", color=COLORS[1]),
        )
        fig.update_xaxes(dtick=1)
        fig.update_yaxes(title_text=f"{m} ({UNITS[m]})")
        chart(fig)
        table(forecast.round(2), "five_year_forecast")
        st.markdown("#### Production scenarios · MT")
        if P in forecast:
            table(
                pd.DataFrame(
                    {
                        "Year": forecast.Year,
                        "−5%": forecast[P] * 0.95,
                        "Baseline": forecast[P],
                        "+5%": forecast[P] * 1.05,
                    }
                ).round(2),
                "scenarios",
            )
        st.markdown(f"#### Approximate 95% prediction intervals · {end+5}")
        table(
            pd.DataFrame(
                bounds, columns=["Indicator", "Lower", "Estimate", "Upper"]
            ).round(2),
            "intervals",
        )
        st.caption(
            "Intervals assume independent normal errors with constant variance. Negative bounds are not physically meaningful. Each indicator has its own model."
        )
    else:
        st.markdown("### Model evaluation · Simple linear regression (OLS)")
        st.latex(r"R^2=1-\frac{SS_{res}}{SS_{tot}}")
        st.latex(r"MAE=\frac{1}{n}\sum_{i=1}^n|y_i-\hat y_i|")
        st.latex(r"RMSE=\sqrt{\frac{1}{n}\sum_{i=1}^n(y_i-\hat y_i)^2}")
        st.markdown(f"#### Historical fit · {n} years")
        table(
            pd.DataFrame(
                metrics, columns=["Indicator", "Slope / year", "R²", "MAE", "RMSE"]
            ).round(4),
            "historical_fit",
        )
        if np.isfinite(r2):
            note(
                f"The fitted trend explains {r2:.2%} of annual {m.lower()} variation. MAE was {value(m,mae)}. R² measures historical fit, not forecast accuracy."
            )
        st.markdown(f"#### Validation · {end} held out")
        st.latex(
            r"\mathrm{Signed\ error}=\frac{\mathrm{Forecast}-\mathrm{Actual}}{\mathrm{Actual}}\times100\%"
        )
        st.latex(
            r"\mathrm{LOO\ MAPE}=\frac{100\%}{n}\sum_i\left|\frac{y_i-\hat y_{(-i)}}{y_i}\right|"
        )
        table(
            pd.DataFrame(
                tests,
                columns=[
                    "Indicator",
                    "Actual",
                    "Predicted",
                    "Signed error %",
                    "Absolute error %",
                    "LOO MAPE %",
                ],
            ).round(4),
            "validation",
        )
        h, e, loo = validation(annual[m])
        if np.isfinite(e):
            note(
                f"Training through {end-1} predicted {value(m,h)} for {end}. Actual {m.lower()} was {value(m,annual[m].iloc[-1])}. Absolute error was {abs(e):.2f}%."
            )
        st.caption(
            "One holdout year gives limited evidence. Leave-one-out fits may include observations later than the omitted year."
        )
        table(
            pd.DataFrame(
                {
                    "Year": annual.index,
                    "Actual": annual[m].values,
                    "Fitted": a + b * x,
                    "Residual": annual[m].values - a - b * x,
                }
            ).round(4),
            "annual_fit",
        )


if __name__ == "__main__":
    main()
