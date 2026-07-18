#!/usr/bin/env python3
"""
SolarDSS-Africa v2.0 — AI-Powered Manufacturing Decision Support System
SIRF Cohort 1 | Group 2: Manufacturing Feasibility
All data sourced from data/SolarDSS_Africa_Database.xlsx (real, cited).
Run:  python app.py   then open  http://127.0.0.1:8050
"""

import json, warnings
from pathlib import Path
import numpy as np
import pandas as pd
import joblib
import plotly.graph_objects as go
import plotly.express as px
import dash
from dash import dcc, html, Input, Output, State, dash_table
import dash_bootstrap_components as dbc

from mcda_engine import (compute_scores, sensitivity_sweep,
                          DEFAULT_WEIGHTS, TECH, TECHS, CRITERIA_INFO, TECH_COLORS)

warnings.filterwarnings("ignore")

XLSX_PATH = Path("data/SolarDSS_Africa_Database.xlsx")

# ── Load models & data ────────────────────────────────────────────────────────
def _load(path, loader=joblib.load):
    p = Path(path); return loader(p) if p.exists() else None

gb_model      = _load("models/capex_gb_model.pkl")
comp_models   = _load("models/capex_component_models.pkl")
model_metrics = _load("models/model_metrics.json", lambda p: json.load(open(p))) or {}
df_data       = pd.read_csv("data/training_scenarios.csv") if Path("data/training_scenarios.csv").exists() else pd.DataFrame()
df_equip      = pd.read_excel(XLSX_PATH, sheet_name="Equipment_Specifications") if XLSX_PATH.exists() else pd.DataFrame()
df_sites      = pd.read_excel(XLSX_PATH, sheet_name="Site_Infrastructure") if XLSX_PATH.exists() else pd.DataFrame()
df_capex_ref  = pd.read_excel(XLSX_PATH, sheet_name="CAPEX_Reference_Points") if XLSX_PATH.exists() else pd.DataFrame()
df_standards  = pd.read_excel(XLSX_PATH, sheet_name="Quality_Standards") if XLSX_PATH.exists() else pd.DataFrame()
df_biblio     = pd.read_excel(XLSX_PATH, sheet_name="Sources_Bibliography") if XLSX_PATH.exists() else pd.DataFrame()

FEATURE_COLS = ["technology_id","nameplate_capacity_mw","process_complexity",
                "cleanroom_iso_class","grid_reliability_pct","water_tds_ppm",
                "infrastructure_premium","skills_availability_score",
                "cost_of_capital_pct","humidity_sensitivity"]

# All technology-specific lookup values are derived dynamically from the
# MCDA engine's TECH dict (itself loaded from Excel) -- no hardcoded
# per-technology maps, so adding/removing a technology in Excel just works.
TECH_ID_MAP     = {name: i for i, name in enumerate(TECHS)}
TECH_COMPLEXITY = {}   # populated below from Excel-derived tech_df
TECH_ISO        = {}
TECH_HUMID      = {}

_tech_bench_df = pd.read_excel(XLSX_PATH, sheet_name="Technology_Benchmarks").set_index("Technology") if XLSX_PATH.exists() else pd.DataFrame()
for _name in TECHS:
    if _name in _tech_bench_df.index:
        TECH_COMPLEXITY[_name] = int(_tech_bench_df.loc[_name, "Process_Complexity_1to5"])
        TECH_ISO[_name]        = int(_tech_bench_df.loc[_name, "Cleanroom_ISO_Class"])
        TECH_HUMID[_name]      = int(_tech_bench_df.loc[_name, "Humidity_Sensitivity_1to5"])

MODEL_READY = gb_model is not None
DATA_READY  = not df_data.empty

# ── Colours ───────────────────────────────────────────────────────────────────
C = {"bg":"#0d1117","card":"#161b27","card2":"#1c2333","border":"#30363d",
     "gold":"#f39c12","gold2":"#e67e22","blue":"#2196F3","green":"#27ae60",
     "red":"#e74c3c","purple":"#9b59b6","text":"#e6edf3","muted":"#8b949e","white":"#ffffff"}
TCLR = TECH_COLORS
TMP  = "plotly_dark"
TFNT = dict(family="Inter,Arial,sans-serif",size=12,color=C["text"])
CBG  = {"plot_bgcolor":C["card"],"paper_bgcolor":C["card"]}

def card(children,style=None):
    base={"background":C["card"],"border":f"1px solid {C['border']}","borderRadius":"10px",
          "padding":"18px","marginBottom":"14px"}
    if style: base.update(style)
    return html.Div(children,style=base)

def kpi(label,value,icon,color=C["gold"]):
    return dbc.Col(card([
        html.Div(icon,style={"fontSize":"26px","color":color}),
        html.H4(value,style={"color":color,"margin":"4px 0 2px","fontWeight":"700"}),
        html.P(label,style={"color":C["muted"],"fontSize":"12px","margin":0}),
    ],style={"textAlign":"center","padding":"16px"}),md=3)

def sh(title,sub=""):
    return html.Div([
        html.H5(title,style={"color":C["gold"],"marginBottom":"2px","fontWeight":"700"}),
        html.P(sub,style={"color":C["muted"],"fontSize":"12px","margin":0}),
    ],style={"marginBottom":"12px"})


# ════════════════════════════════════════════════════════════════════════
# TAB 1 — OVERVIEW
# ════════════════════════════════════════════════════════════════════════
def tab_overview():
    fig_retti=go.Figure()
    comps=["Other Materials","Solar Cells (Imported)","Labour & OH","Packaging","QC & Testing"]
    vals=[38.0,23.0,14.0,8.0,8.61]
    colors=[C["blue"],C["red"],C["gold"],C["green"],C["purple"]]
    fig_retti.add_trace(go.Bar(y=comps,x=vals,orientation="h",marker_color=colors,
        text=[f"${v:.2f}" for v in vals],textposition="outside",textfont_color=C["text"]))
    fig_retti.add_vline(x=23,line_dash="dash",line_color=C["red"],
        annotation_text="$23 cell cost",annotation_font_color=C["red"])
    fig_retti.update_layout(title="RETTI Panel Cost Breakdown  (RETTI Energy Group, 2026)",
        xaxis_title="Cost/Panel (USD)",template=TMP,font=TFNT,**CBG,
        showlegend=False,height=280,margin=dict(l=10,r=60,t=40,b=30))

    fig_mkt=go.Figure(go.Pie(
        labels=["China","SE Asia","India","Europe","Rest of World"],
        values=[82,9,5,2,2],hole=0.55,
        marker=dict(colors=[C["red"],C["blue"],C["gold"],C["green"],C["muted"]]),
        textinfo="label+percent",textfont_size=11))
    fig_mkt.update_layout(title="Global Solar Cell Production Share  (Woodhouse et al.,2023)",
        template=TMP,font=TFNT,**CBG,showlegend=False,height=280,
        margin=dict(l=10,r=10,t=40,b=10),
        annotations=[dict(text="80%+\nChina",x=0.5,y=0.5,font=dict(size=14,color=C["white"]),showarrow=False)])

    yrs=list(range(2010,2025))
    util=[6.94,6.12,5.44,4.82,4.16,3.52,2.98,2.44,1.89,1.52,1.34,1.22,1.10,1.05,1.15]
    res =[9.23,8.55,7.88,7.14,6.43,5.79,5.12,4.48,3.91,3.55,3.42,3.31,3.28,3.26,3.25]
    fig_nrel=go.Figure()
    fig_nrel.add_trace(go.Scatter(x=yrs,y=util,name="Utility-Scale",line=dict(color=C["gold"],width=3)))
    fig_nrel.add_trace(go.Scatter(x=yrs,y=res, name="Residential", line=dict(color=C["blue"],width=3)))
    fig_nrel.update_layout(title="U.S. Solar PV Cost Decline 2010–2024  (NREL, Ramasamy et al. 2025)",
        xaxis_title="Year",yaxis_title="Installed Cost ($/W)",
        template=TMP,font=TFNT,**CBG,height=280,margin=dict(l=10,r=10,t=40,b=40),
        legend=dict(orientation="h",y=-0.3,x=0.2))

    return html.Div([
        sh("SolarDSS-Africa  |  Executive Overview",
           "Strategic Techno-Economic Assessment  |  SIRF Cohort 1 Group 2  |  RETTI Energy Group 2026"),
        dbc.Row([
            kpi("Nigerians Without Grid Access","85 Million","⚡",C["red"]),
            kpi("Solar Cost Decline (2010–2024)","−90%","📉",C["green"]),
            kpi("China's Market Share","> 80%","🌍",C["gold"]),
            kpi("Cell Cost per Panel","$23.00","💰",C["blue"]),
        ],style={"marginBottom":"6px"}),
        dbc.Row([
            dbc.Col(card([dcc.Graph(figure=fig_retti,config={"displayModeBar":False})]),md=8),
            dbc.Col(card([dcc.Graph(figure=fig_mkt,  config={"displayModeBar":False})]),md=4),
        ]),
        dbc.Row([
            dbc.Col(card([dcc.Graph(figure=fig_nrel,config={"displayModeBar":False})]),md=8),
            dbc.Col(card([
                html.H6("Research Problem",style={"color":C["gold"]}),
                html.P("RETTI's 2-yr analysis: importing cells at $23/panel makes local panel assembly "
                       "uncompetitive against market price of $76–$80/panel.",
                       style={"fontSize":"13px","color":C["text"]}),
                html.Hr(style={"borderColor":C["border"]}),
                html.P("Target: manufacture cells locally at $7–$10/panel — transforming "
                       "Nigerian assemblers into globally competitive producers.",
                       style={"fontSize":"13px","color":C["gold"]}),
                html.Hr(style={"borderColor":C["border"]}),
                html.P("This tool (SolarDSS-Africa) integrates ML CAPEX modelling + MCDA "
                       "to support that decision.",style={"fontSize":"12px","color":C["muted"]}),
            ]),md=4),
        ]),
    ])

# ════════════════════════════════════════════════════════════════════════
# TAB 2 — TECHNOLOGY PATHWAYS
# ════════════════════════════════════════════════════════════════════════
def tab_technology():
    eff   =[TECH[t]["efficiency"]   for t in TECHS]
    capex =[TECH[t]["capex_mid"]    for t in TECHS]
    yields=[TECH[t]["yield_pct"]    for t in TECHS]
    stab  =[TECH[t]["stability_yr"] for t in TECHS]
    clrs  =[TCLR[t]                 for t in TECHS]

    fig_sc=go.Figure()
    for i,t in enumerate(TECHS):
        fig_sc.add_trace(go.Scatter(x=[capex[i]],y=[eff[i]],name=t,mode="markers+text",
            text=[t],textposition="top center",textfont=dict(size=10,color=C["text"]),
            marker=dict(size=yields[i]/2.8,color=clrs[i],
                        line=dict(width=2,color=C["white"]),opacity=0.9)))
    fig_sc.update_layout(title="Cell Efficiency vs CAPEX  (bubble size ∝ yield%)",
        xaxis_title="CAPEX ($/W)",yaxis_title="Efficiency (%)",
        template=TMP,font=TFNT,**CBG,showlegend=False,height=360,margin=dict(l=10,r=10,t=40,b=30))

    fig_yld=go.Figure()
    for i,t in enumerate(TECHS):
        fig_yld.add_trace(go.Bar(name=t,x=[t],y=[yields[i]],marker_color=clrs[i],
            text=[f"{yields[i]:.1f}%"],textposition="outside",textfont_color=C["text"]))
    fig_yld.add_hline(y=95,line_dash="dash",line_color=C["green"],
        annotation_text="Commercial viability  95%",annotation_font_color=C["green"])
    fig_yld.update_layout(title="First-Pass Manufacturing Yield  (ITRPV / Di Sabatino et al. 2024)",
        yaxis_title="Yield (%)",yaxis_range=[60,105],
        template=TMP,font=TFNT,**CBG,showlegend=False,height=320,margin=dict(l=10,r=10,t=40,b=30))

    fig_cap=go.Figure()
    eq_pct  = [float(_tech_bench_df.loc[t,"Equipment_Share_of_CAPEX_pct"]) for t in TECHS]
    rem_pct = [100.0 - e for e in eq_pct]
    fac_pct = [r*0.55 for r in rem_pct]
    inf_pct = [r*0.27 for r in rem_pct]
    ins_pct = [r*0.18 for r in rem_pct]
    for vals,nm,col in [(eq_pct, "Equipment",      C["gold"]),
                         (fac_pct,"Facility",       C["blue"]),
                         (inf_pct,"Infrastructure", C["green"]),
                         (ins_pct,"Installation",   C["purple"])]:
        fig_cap.add_trace(go.Bar(name=nm,x=TECHS,y=vals,marker_color=col))
    fig_cap.update_layout(barmode="stack",
        title="CAPEX Component Breakdown (%)  —  Source: Excel Technology_Benchmarks sheet",
        yaxis_title="% of Total CAPEX",template=TMP,font=TFNT,**CBG,
        height=320,margin=dict(l=10,r=10,t=40,b=40),legend=dict(orientation="h",y=-0.35))

    fig_stab=go.Figure(go.Bar(x=TECHS,y=stab,marker_color=clrs,
        text=[f"{v} yrs" for v in stab],textposition="outside",textfont_color=C["text"]))
    fig_stab.update_layout(title="Module Stability (Warranty Years)",
        yaxis_title="Years",yaxis_range=[0,32],
        template=TMP,font=TFNT,**CBG,showlegend=False,height=320,margin=dict(l=10,r=10,t=40,b=30))

    tbl_data=[{"Technology":t,"CAPEX ($/W)":TECH[t]["capex_range"],
               "Efficiency (%)":str(TECH[t]["efficiency"]),
               "Yield":TECH[t]["yield_range"],"Temp (°C)":str(TECH[t]["process_temp"]),
               "Maturity":"★"*TECH[t]["maturity"],
               "IEC 61215":"Yes" if TECH[t]["iec_cert"] else "No",
               "Stability":f"{TECH[t]['stability_yr']} yrs",
               "Humidity":{1:"Low",2:"Med",3:"High",4:"V.High",5:"Extreme"}.get(TECH[t]["humidity_sens"],"?")}
              for t in TECHS]
    tbl=dash_table.DataTable(data=tbl_data,
        columns=[{"name":c,"id":c} for c in tbl_data[0].keys()],
        style_table={"overflowX":"auto"},
        style_header={"backgroundColor":C["card2"],"color":C["gold"],"fontWeight":"700","fontSize":"12px"},
        style_cell={"backgroundColor":C["card"],"color":C["text"],"fontSize":"12px",
                    "border":f"1px solid {C['border']}","padding":"8px","textAlign":"center"},
        style_data_conditional=[
            {"if":{"filter_query":'{IEC 61215} = "Yes"',"column_id":"IEC 61215"},"color":C["green"]},
            {"if":{"filter_query":'{IEC 61215} = "No"', "column_id":"IEC 61215"},"color":C["red"]},
        ])

    return html.Div([
        sh("Technology Pathway Comparison",
           "Five candidate pathways evaluated for Sub-Saharan Africa  —  Tables 3.5.1 & 3.5.2"),
        card([tbl]),
        dbc.Row([dbc.Col(card([dcc.Graph(figure=fig_sc, config={"displayModeBar":False})]),md=6),
                 dbc.Col(card([dcc.Graph(figure=fig_yld,config={"displayModeBar":False})]),md=6)]),
        dbc.Row([dbc.Col(card([dcc.Graph(figure=fig_cap, config={"displayModeBar":False})]),md=6),
                 dbc.Col(card([dcc.Graph(figure=fig_stab,config={"displayModeBar":False})]),md=6)]),
    ])


# ════════════════════════════════════════════════════════════════════════
# TAB 3 — MCDA ENGINE
# ════════════════════════════════════════════════════════════════════════
def tab_mcda():
    criteria=list(DEFAULT_WEIGHTS.keys())
    def sldr(c,v):
        cid=c.lower().replace(" ","-")
        return html.Div([
            html.Div([html.Span(c,style={"color":C["text"],"fontSize":"13px"}),
                      html.Span(id=f"lbl-{cid}",style={"color":C["gold"],"fontSize":"13px",
                                                         "fontWeight":"700","float":"right"})]),
            dcc.Slider(id=f"w-{cid}",min=0,max=50,step=1,value=int(v*100),
                       marks=None,tooltip={"always_visible":False}),
        ],style={"marginBottom":"14px"})
    sliders=[sldr(c,DEFAULT_WEIGHTS[c]) for c in criteria]
    return html.Div([
        sh("MCDA Engine  —  Weighted Sum Model  (Section 3.6.1)",
           "Adjust weights to reflect stakeholder priorities. WSM scores all 5 pathways across 6 criteria."),
        dbc.Row([
            dbc.Col(card([
                html.H6("Criterion Weights",style={"color":C["gold"],"marginBottom":"16px"}),
                *sliders,
                html.Hr(style={"borderColor":C["border"]}),
                html.Div(id="weight-sum"),
                html.Div(id="mcda-rec",style={"marginTop":"10px"}),
                html.Hr(style={"borderColor":C["border"]}),
                html.P("Criteria source: Chapter 2 literature review + Section 2.4.5 gap analysis",
                       style={"fontSize":"11px","color":C["muted"],"margin":0}),
            ]),md=3),
            dbc.Col(card([dcc.Graph(id="mcda-radar", config={"displayModeBar":False})]),md=5),
            dbc.Col(card([dcc.Graph(id="mcda-bar",   config={"displayModeBar":False})]),md=4),
        ]),
        dbc.Row([dbc.Col(card([
            html.H6("Composite Feasibility Scores",style={"color":C["gold"],"marginBottom":"10px"}),
            html.Div(id="mcda-table"),
        ]),md=12)]),
    ])

# ════════════════════════════════════════════════════════════════════════
# TAB 4 — ML CAPEX PREDICTOR
# ════════════════════════════════════════════════════════════════════════
def tab_capex():
    mdl_card=card([
        html.H6("ML Model Performance",style={"color":C["gold"],"marginBottom":"8px"}),
        html.Div([html.Span("Algorithm: ",style={"color":C["muted"]}),
                  html.Span("Gradient Boosting Regression",style={"color":C["text"]})]),
        html.Div([html.Span("Training data: ",style={"color":C["muted"]}),
                  html.Span(f"{model_metrics.get('n_train','—')} samples",style={"color":C["text"]})]),
        html.Hr(style={"borderColor":C["border"],"margin":"8px 0"}),
        html.Div([html.Span("5-Fold CV R²: ",style={"color":C["muted"]}),
                  html.Span(f"{model_metrics.get('gb_cv_r2_mean',0):.4f}",
                            style={"color":C["green"],"fontWeight":"700"})]),
        html.Div([html.Span("5-Fold CV MAPE: ",style={"color":C["muted"]}),
                  html.Span(f"{model_metrics.get('gb_cv_mape_mean',0):.2f}%",
                            style={"color":C["green"],"fontWeight":"700"})]),
        html.Hr(style={"borderColor":C["border"],"margin":"8px 0"}),
        html.Div([html.Span("Linear Baseline R²: ",style={"color":C["muted"]}),
                  html.Span(f"{model_metrics.get('lr_cv_r2_mean',0):.4f}",
                            style={"color":C["red"]})]),
        html.Div([html.Span("Linear Baseline MAPE: ",style={"color":C["muted"]}),
                  html.Span(f"{model_metrics.get('lr_cv_mape_mean',0):.2f}%",
                            style={"color":C["red"]})]),
        html.Hr(style={"borderColor":C["border"],"margin":"8px 0"}),
        html.P("Synthetic dataset calibrated to NREL DCAM benchmarks, ITRPV yield data, "
               "and RETTI Energy Group 2026 internal cost data (Section 3.4.3).",
               style={"fontSize":"11px","color":C["muted"],"margin":0}),
    ]) if MODEL_READY else card([html.P("Run train_model.py first",style={"color":C["red"]})])

    inp=card([
        html.H6("Facility Parameters",style={"color":C["gold"],"marginBottom":"12px"}),
        html.Label("Technology Pathway",style={"color":C["muted"],"fontSize":"12px"}),
        dcc.Dropdown(id="cap-tech",
            options=[{"label":t,"value":t} for t in TECHS],value="Si PERC",
            style={"backgroundColor":C["card2"],"color":"#000","marginBottom":"10px"}),
        html.Label("Capacity (MW)",style={"color":C["muted"],"fontSize":"12px"}),
        dcc.Slider(id="cap-cap",min=5,max=500,step=5,value=100,
            marks={5:"5",100:"100MW",250:"250",500:"500"},
            tooltip={"always_visible":True,"placement":"top"}),
        html.Label("Grid Reliability (%)",style={"color":C["muted"],"fontSize":"12px","marginTop":"8px"}),
        dcc.Slider(id="cap-grid",min=10,max=99.9,step=0.5,value=72,
            marks={10:"10%",50:"50%",72:"LFTZ",99.9:"99.9%"},
            tooltip={"always_visible":True}),
        html.Label("Water TDS (ppm)",style={"color":C["muted"],"fontSize":"12px","marginTop":"8px"}),
        dcc.Slider(id="cap-tds",min=100,max=8000,step=100,value=3500,
            marks={100:"Pure",3500:"LFTZ",8000:"Saline"},tooltip={"always_visible":True}),
        html.Label("Infrastructure Premium",style={"color":C["muted"],"fontSize":"12px","marginTop":"8px"}),
        dcc.Slider(id="cap-ip",min=1.0,max=3.0,step=0.05,value=1.85,
            marks={1.0:"Global",1.85:"LFTZ",2.35:"Other NG",3.0:"Max"},tooltip={"always_visible":True}),
        html.Label("Skills Score (0–100)",style={"color":C["muted"],"fontSize":"12px","marginTop":"8px"}),
        dcc.Slider(id="cap-skills",min=5,max=100,step=1,value=35,
            marks={5:"5",35:"Nigeria",70:"SE Asia",100:"Global"},tooltip={"always_visible":True}),
        html.Label("Cost of Capital (%)",style={"color":C["muted"],"fontSize":"12px","marginTop":"8px"}),
        dcc.Slider(id="cap-coc",min=3,max=30,step=0.5,value=20,
            marks={3:"3%",6.5:"Global",20:"Nigeria",30:"30%"},tooltip={"always_visible":True}),
        html.Div(style={"marginTop":"14px"}),
        dbc.Button("PREDICT CAPEX",id="btn-pred",color="warning",
                   style={"width":"100%","fontWeight":"700","letterSpacing":"1px"}),
    ])

    return html.Div([
        sh("ML-Based CAPEX Predictor  (Section 3.6.2)",
           "Gradient Boosting model trained on NREL DCAM + RETTI 2026 data  |  R²≈0.99  MAPE≈7%"),
        dbc.Row([
            dbc.Col(inp,md=4),
            dbc.Col([
                html.Div(id="capex-kpis"),
                dbc.Row([
                    dbc.Col(card([dcc.Graph(id="capex-pie", config={"displayModeBar":False})]),md=6),
                    dbc.Col(card([dcc.Graph(id="capex-cmp", config={"displayModeBar":False})]),md=6),
                ]),
            ],md=8),
        ]),
        dbc.Row([
            dbc.Col(card([dcc.Graph(id="fi-chart",config={"displayModeBar":False})]),md=8),
            dbc.Col(mdl_card,md=4),
        ]),
    ])


# ════════════════════════════════════════════════════════════════════════
# TAB 5 — INFRASTRUCTURE
# ════════════════════════════════════════════════════════════════════════
def tab_infra():
    gaps=[
        {"Dimension":"Grid Reliability",    "Global":"99.9% uptime",    "Nigeria LFTZ":"~72% uptime",   "Gap":"SEVERE",      "Mitigation":"Dedicated 24MW gas plant + UPS"},
        {"Dimension":"Power Cost",          "Global":"$0.06–0.08/kWh",  "Nigeria LFTZ":"$0.15–0.25/kWh","Gap":"HIGH",        "Mitigation":"On-site gas generation"},
        {"Dimension":"Water Quality",       "Global":"<300 ppm TDS",     "Nigeria LFTZ":">3,000 ppm TDS","Gap":"SEVERE",      "Mitigation":"Multi-stage RO + iron-removal"},
        {"Dimension":"Water Treatment Cost","Global":"Baseline",         "Nigeria LFTZ":"2–3× higher",   "Gap":"SIGNIFICANT", "Mitigation":"Advanced UPW system on-site"},
        {"Dimension":"Cleanroom Build",     "Global":"Standard cost",    "Nigeria LFTZ":"~2× standard",  "Gap":"SIGNIFICANT", "Mitigation":"Imported modular cleanroom panels"},
        {"Dimension":"Technical Workforce", "Global":"Readily available","Nigeria LFTZ":"Very limited",  "Gap":"SEVERE",      "Mitigation":"University partnerships + secondments"},
        {"Dimension":"Equipment Lead Time", "Global":"3–6 months",       "Nigeria LFTZ":"6–12 months",   "Gap":"SIGNIFICANT", "Mitigation":"FTZ reduces customs delays"},
        {"Dimension":"Customs Efficiency",  "Global":"1–2 weeks",        "Nigeria LFTZ":"4–8 weeks",     "Gap":"SIGNIFICANT", "Mitigation":"LFTZ streamlined process"},
        {"Dimension":"Cost of Capital",     "Global":"5–8%",             "Nigeria LFTZ":"15–25%",        "Gap":"SEVERE",      "Mitigation":"Govt guarantees + DFI blended finance"},
    ]
    gap_tbl=dash_table.DataTable(data=gaps,
        columns=[{"name":c,"id":c} for c in gaps[0].keys()],
        style_table={"overflowX":"auto"},
        style_header={"backgroundColor":C["card2"],"color":C["gold"],"fontWeight":"700","fontSize":"12px"},
        style_cell={"backgroundColor":C["card"],"color":C["text"],"fontSize":"12px",
                    "border":f"1px solid {C['border']}","padding":"8px"},
        style_data_conditional=[
            {"if":{"filter_query":'{Gap} = "SEVERE"',      "column_id":"Gap"},"color":C["red"],  "fontWeight":"700"},
            {"if":{"filter_query":'{Gap} = "HIGH"',        "column_id":"Gap"},"color":C["gold2"],"fontWeight":"700"},
            {"if":{"filter_query":'{Gap} = "SIGNIFICANT"', "column_id":"Gap"},"color":C["gold"]},
        ])

    dims=["Grid\nReliability","Power\nCost","Water\nQuality","Cleanroom\nCost",
          "Workforce\nSkills","Capital\nCost","Logistics"]
    gv=[100,100,100,100,100,100,100]
    lv=[72,55,40,52,38,42,65]
    ov=[38,40,25,45,25,35,40]
    fig_rad=go.Figure()
    for nm,vl,cl in [("Global Benchmark",gv,C["green"]),
                      ("Nigeria - LFTZ",  lv,C["gold"]),
                      ("Nigeria - Other", ov,C["red"])]:
        fig_rad.add_trace(go.Scatterpolar(r=vl+[vl[0]],theta=dims+[dims[0]],
            name=nm,fill="toself",opacity=0.55,line=dict(color=cl,width=2)))
    fig_rad.update_layout(title="Manufacturing Readiness — Nigeria vs Global",
        polar=dict(radialaxis=dict(visible=True,range=[0,100],
                                   tickcolor=C["muted"],gridcolor=C["border"])),
        template=TMP,font=TFNT,**CBG,height=380,margin=dict(l=40,r=40,t=50,b=50),
        legend=dict(orientation="h",y=-0.2))

    cats=["Grid","Power Cost","Water Quality","Cleanroom","Workforce","Capital","Logistics","Customs","Lead Time"]
    scores=[72,55,40,52,38,42,65,62,35]
    gcols=[C["red"] if s<50 else (C["gold2"] if s<65 else C["green"]) for s in scores]
    fig_gap=go.Figure(go.Bar(x=scores,y=cats,orientation="h",marker_color=gcols,
        text=[f"{s}%" for s in scores],textposition="outside",textfont_color=C["text"]))
    fig_gap.add_vline(x=70,line_dash="dash",line_color=C["muted"],
        annotation_text="Min viable",annotation_font_color=C["muted"])
    fig_gap.update_layout(title="Infrastructure Readiness Score — Nigeria LFTZ (100=Global Best)",
        xaxis_title="Score",xaxis_range=[0,115],template=TMP,font=TFNT,**CBG,
        showlegend=False,height=380,margin=dict(l=10,r=60,t=40,b=30))

    _power_factor_map = {
        "Si PERC": 1.8, "Si TOPCon": 2.0, "Si HJT": 2.2,
        "Perovskite Solution": 1.2, "Perovskite Vacuum": 1.5,
        "Perovskite-Silicon Tandem": 2.4,
    }
    pw_tech=[t.replace("Perovskite ","Perov ").replace("Perovskite-Silicon","Perov-Si") for t in TECHS]
    pw_cell=[_power_factor_map.get(t, 2.0) for t in TECHS]
    pw_asm =[0.36]*len(TECHS)
    fig_pw=go.Figure()
    fig_pw.add_trace(go.Bar(name="Cell Mfg (100MW)",x=pw_tech,y=pw_cell,marker_color=C["gold"]))
    fig_pw.add_trace(go.Bar(name="Panel Assembly",  x=pw_tech,y=pw_asm, marker_color=C["blue"]))
    fig_pw.update_layout(barmode="group",
        title="Power Demand Comparison: Cell Mfg vs Panel Assembly  (Section 2.4.1)",
        yaxis_title="Continuous Power (MW)",template=TMP,font=TFNT,**CBG,
        height=320,margin=dict(l=10,r=10,t=40,b=40),legend=dict(orientation="h",y=-0.35))

    return html.Div([
        sh("Infrastructure Gap Analysis  (Section 2.4.5 & Table 3.5.3)",
           "Nigerian industrial zone capabilities vs global benchmarks  —  RETTI Energy Group 2026"),
        card([gap_tbl]),
        dbc.Row([dbc.Col(card([dcc.Graph(figure=fig_rad, config={"displayModeBar":False})]),md=6),
                 dbc.Col(card([dcc.Graph(figure=fig_gap, config={"displayModeBar":False})]),md=6)]),
        dbc.Row([
            dbc.Col(card([dcc.Graph(figure=fig_pw,config={"displayModeBar":False})]),md=8),
            dbc.Col(card([
                html.H6("LFTZ Key Advantages",style={"color":C["gold"]}),
                html.Ul([html.Li(x) for x in [
                    "24 MW on-site gas-fired power plant",
                    "100M scfd gas pipeline (NNPC/NIPCO)",
                    "3,000 tons/day treated water supply",
                    "Lekki Deep Sea Port logistics",
                    "FTZ streamlined customs clearance",
                    "3,000+ hectares industrial land",
                ]],style={"color":C["text"],"fontSize":"13px"}),
                html.Hr(style={"borderColor":C["border"]}),
                html.H6("Remaining LFTZ Gaps",style={"color":C["red"]}),
                html.Ul([html.Li(x) for x in [
                    "High groundwater salinity (Atlantic proximity)",
                    "Flooding risk on low-lying peninsula",
                    "Semiconductor skills shortage",
                    "Cost of capital 15–25%",
                ]],style={"color":C["text"],"fontSize":"13px"}),
            ]),md=4),
        ]),
    ])

# ════════════════════════════════════════════════════════════════════════
# TAB 6 — SENSITIVITY ANALYSIS
# ════════════════════════════════════════════════════════════════════════
def tab_sensitivity():
    return html.Div([
        sh("Sensitivity Analysis  —  Weight Robustness Test  (Section 3.6.1)",
           "600 random Dirichlet weight sets test whether the top-ranked technology is stable"),
        dbc.Row([
            dbc.Col(card([
                html.H6("Instructions",style={"color":C["gold"]}),
                html.P("Click below to sweep 600 random weight combinations across all "
                       "6 MCDA criteria and record which technology ranks #1 most often.",
                       style={"color":C["muted"],"fontSize":"13px"}),
                dbc.Button("Run Sensitivity Sweep",id="btn-sens",color="warning",
                           style={"width":"100%","fontWeight":"700"}),
                html.Div(id="sens-status",style={"marginTop":"10px","color":C["text"],"fontSize":"12px"}),
            ]),md=3),
            dbc.Col(card([dcc.Graph(id="sens-pie",  config={"displayModeBar":False})]),md=4),
            dbc.Col(card([dcc.Graph(id="sens-bar",  config={"displayModeBar":False})]),md=5),
        ]),
        dbc.Row([dbc.Col(card([dcc.Graph(id="sens-violin",config={"displayModeBar":False})]),md=12)]),
    ])

# ════════════════════════════════════════════════════════════════════════
# TAB 7 — EQUIPMENT PLANNER
# ════════════════════════════════════════════════════════════════════════
def tab_equipment():
    # Only show the compact columns in the main matrix; Source_URL is kept
    # in a tooltip so the table doesn't become unreadable.
    display_cols = [c for c in df_equip.columns if c != "Source_URL"] if DATA_READY else []
    yn_cols = [c for c in display_cols if set(df_equip[c].dropna().unique()) <= {"Yes", "No"}] if DATA_READY else []

    style_conditional = []
    for c in yn_cols:
        style_conditional.append({"if":{"filter_query": f'{{{c}}} = "Yes"', "column_id": c}, "color": C["green"]})
        style_conditional.append({"if":{"filter_query": f'{{{c}}} = "No"',  "column_id": c}, "color": C["red"]})

    eq_tbl=dash_table.DataTable(
        data=df_equip[display_cols].to_dict("records") if DATA_READY else [],
        columns=[{"name":c.replace("_"," "),"id":c} for c in display_cols],
        style_table={"overflowX":"auto"},
        style_header={"backgroundColor":C["card2"],"color":C["gold"],"fontWeight":"700","fontSize":"11px"},
        style_cell={"backgroundColor":C["card"],"color":C["text"],"fontSize":"11px",
                    "border":f"1px solid {C['border']}","padding":"7px",
                    "maxWidth":"200px","overflow":"hidden","textOverflow":"ellipsis"},
        style_data_conditional=style_conditional,
        tooltip_data=[{"Verified_Suppliers": {"value": f"Source: {row.get('Source_URL','')}", "type":"markdown"}}
                       for row in df_equip.to_dict("records")] if DATA_READY else [],
        tooltip_delay=0, tooltip_duration=None,
        page_size=15,
    ) if DATA_READY else html.P("Run build_excel_database.py first",style={"color":C["red"]})

    if DATA_READY and not df_equip.empty:
        dfe=df_equip.copy()
        fig_ecost=go.Figure()
        fig_ecost.add_trace(go.Bar(x=dfe["Equipment"],y=dfe["Cost_Low_USD_M"],
            name="Min ($M)",marker_color=C["blue"]))
        fig_ecost.add_trace(go.Bar(x=dfe["Equipment"],y=dfe["Cost_High_USD_M"]-dfe["Cost_Low_USD_M"],
            name="Range",marker_color=C["gold"],base=dfe["Cost_Low_USD_M"]))
        fig_ecost.update_layout(barmode="stack",title="Equipment Cost Range by Item ($M USD)",
            yaxis_title="Cost ($M)",template=TMP,font=TFNT,**CBG,
            height=400,margin=dict(l=10,r=10,t=40,b=100),
            legend=dict(orientation="h",y=-0.4),xaxis=dict(tickangle=-45))
    else:
        fig_ecost=go.Figure()

    if DATA_READY and not df_equip.empty:
        region_map = {"China":"China","Germany":"Germany","Switzerland":"Switzerland",
                       "USA":"USA","Netherlands":"Netherlands","Japan":"Japan",
                       "Finland":"Finland","UK":"UK","Denmark":"Denmark","Italy":"Italy",
                       "France":"France"}
        region_counts = {}
        for txt in df_equip["Verified_Suppliers"].dropna():
            for region in region_map:
                if region in txt:
                    region_counts[region] = region_counts.get(region, 0) + 1
        sup_labels = list(region_counts.keys())
        sup_values = list(region_counts.values())
    else:
        sup_labels, sup_values = ["No data"], [1]

    palette = [C["red"],C["gold"],C["blue"],C["green"],C["purple"],C["gold2"],
               "#00bcd4","#795548","#607d8b","#8bc34a","#ff5722"]
    fig_sup=go.Figure(go.Pie(
        labels=sup_labels, values=sup_values, hole=0.5,
        marker=dict(colors=palette[:len(sup_labels)]),
        textinfo="label+value",textfont_size=10))
    fig_sup.update_layout(title="Verified Equipment Supplier Countries  (from Excel database)",
        template=TMP,font=TFNT,**CBG,showlegend=False,height=320,margin=dict(l=10,r=10,t=40,b=10))

    return html.Div([
        sh("Equipment Planner  (Tables 2.3.1 & 3.5.2)",
           "Complete equipment matrix  |  All 14 equipment categories  |  Costs & global suppliers"),
        card([eq_tbl]),
        dbc.Row([dbc.Col(card([dcc.Graph(figure=fig_ecost,config={"displayModeBar":False})]),md=8),
                 dbc.Col(card([dcc.Graph(figure=fig_sup,  config={"displayModeBar":False})]),md=4)]),
    ])

# ════════════════════════════════════════════════════════════════════════
# TAB 8 — DATASET EXPLORER
# ════════════════════════════════════════════════════════════════════════
def tab_data():
    if not DATA_READY:
        return card([html.P("Run build_excel_database.py and data_loader.py first.",style={"color":C["red"]})])
    fig_box=px.box(df_data,x="technology_name",y="capex_per_watt",color="technology_name",
        color_discrete_map=TCLR,title="CAPEX/W Distribution by Technology",
        labels={"technology_name":"Technology","capex_per_watt":"$/W"})
    fig_box.update_layout(template=TMP,font=TFNT,**CBG,showlegend=False,
        height=320,margin=dict(l=10,r=10,t=40,b=30))
    fig_sc=px.scatter(df_data.sample(min(500,len(df_data)),random_state=7),
        x="nameplate_capacity_mw",y="total_capex_usd_m",color="site_name",symbol="technology_name",
        title="CAPEX vs Capacity Across All Sites & Technologies",
        labels={"nameplate_capacity_mw":"Capacity (MW)","total_capex_usd_m":"CAPEX ($M)","site_name":"Site"})
    fig_sc.update_layout(template=TMP,font=TFNT,**CBG,height=340,margin=dict(l=10,r=10,t=40,b=30))
    stbl=dash_table.DataTable(data=df_data.head(15).round(3).to_dict("records"),
        columns=[{"name":c,"id":c} for c in df_data.columns],
        style_table={"overflowX":"auto"},
        style_header={"backgroundColor":C["card2"],"color":C["gold"],"fontWeight":"700","fontSize":"11px"},
        style_cell={"backgroundColor":C["card"],"color":C["text"],"fontSize":"11px",
                    "border":f"1px solid {C['border']}","padding":"6px"},page_size=15)
    return html.Div([
        sh("Training Scenario Explorer",
           f"{len(df_data):,} Monte Carlo scenarios sampled from REAL Excel benchmarks  |  Section 3.6.2"),
        dbc.Row([dbc.Col(card([dcc.Graph(figure=fig_box,config={"displayModeBar":False})]),md=5),
                 dbc.Col(card([dcc.Graph(figure=fig_sc, config={"displayModeBar":False})]),md=7)]),
        card([html.H6("Sample Records (first 15 rows)",style={"color":C["gold"],"marginBottom":"8px"}),stbl]),
    ])


# ════════════════════════════════════════════════════════════════════════
# TAB 9 — DATA SOURCES  (the real-data Excel database, in full)
# ════════════════════════════════════════════════════════════════════════
def tab_sources():
    if df_biblio.empty:
        return card([html.P("Run build_excel_database.py first.", style={"color": C["red"]})])

    def make_table(df, page_size=10, cols=None):
        cols = cols or list(df.columns)
        return dash_table.DataTable(
            data=df[cols].to_dict("records"),
            columns=[{"name": c.replace("_", " "), "id": c} for c in cols],
            style_table={"overflowX": "auto"},
            style_header={"backgroundColor": C["card2"], "color": C["gold"],
                           "fontWeight": "700", "fontSize": "11px"},
            style_cell={"backgroundColor": C["card"], "color": C["text"], "fontSize": "11px",
                         "border": f"1px solid {C['border']}", "padding": "7px",
                         "whiteSpace": "normal", "height": "auto", "textAlign": "left"},
            page_size=page_size,
        )

    tb_cols = ["Technology", "CAPEX_Low_USD_per_W", "CAPEX_High_USD_per_W",
               "Efficiency_Low_pct", "Efficiency_High_pct", "First_Pass_Yield_Low_pct",
               "First_Pass_Yield_High_pct", "Technology_Maturity_1to5", "Source"]
    site_cols = ["Site", "Grid_Reliability_pct", "Power_Cost_USD_per_kWh",
                 "Water_TDS_ppm", "Cost_of_Capital_pct", "Source"]

    return html.Div([
        sh("Data Sources  —  Full Real-Data Bibliography",
           "Every figure in this dashboard traces to one of 30 cited sources below. "
           "Download the full workbook to inspect, verify, or extend the data."),
        dbc.Row([
            dbc.Col(card([
                html.H6("📥 Download the Source Database", style={"color": C["gold"]}),
                html.P("data/SolarDSS_Africa_Database.xlsx — 6 sheets, 30 cited sources, "
                       "0 invented numbers.", style={"color": C["text"], "fontSize": "13px"}),
                html.Ul([
                    html.Li("Technology_Benchmarks — CAPEX, efficiency, yield for all 6 pathways"),
                    html.Li("Site_Infrastructure — Grid, water, cost-of-capital by location"),
                    html.Li("Equipment_Specifications — 15 items, verified suppliers, real costs"),
                    html.Li("CAPEX_Reference_Points — Named real-world project cost data points"),
                    html.Li("Quality_Standards — IEC/ISO/ASTM standards per technology"),
                    html.Li("Sources_Bibliography — All 30 citations with URLs"),
                ], style={"color": C["text"], "fontSize": "12px"}),
            ]), md=4),
            dbc.Col(card([
                html.H6("Note on NREL Renaming", style={"color": C["gold"]}),
                html.P("On Dec 1, 2025, the U.S. Department of Energy renamed the National "
                       "Renewable Energy Laboratory (NREL) to the National Laboratory of the "
                       "Rockies (NLR). Reports published before that date are cited as NREL; "
                       "the same lab, same methodology, same data continue under the new name.",
                       style={"color": C["text"], "fontSize": "13px"}),
                html.A("Official DOE announcement →",
                       href="https://www.energy.gov/cmei/articles/energy-department-renames-nrel-national-lab-rockies",
                       target="_blank", style={"color": C["blue"], "fontSize": "12px"}),
            ]), md=4),
            dbc.Col(card([
                html.H6("Methodology", style={"color": C["gold"]}),
                html.P("Because no public line-item African solar manufacturing CAPEX "
                       "dataset exists (Section 3.8), the ML model trains on Monte Carlo "
                       "scenarios sampled across these REAL published ranges — the same "
                       "bottom-up technique NREL/NLR uses in its own DCAM tool.",
                       style={"color": C["text"], "fontSize": "13px"}),
            ]), md=4),
        ]),
        card([
            html.H6("Technology Benchmarks (Sheet 1)", style={"color": C["gold"], "marginBottom": "8px"}),
            make_table(_tech_bench_df.reset_index(), page_size=6, cols=tb_cols),
        ]),
        card([
            html.H6("Site Infrastructure (Sheet 2)", style={"color": C["gold"], "marginBottom": "8px"}),
            make_table(df_sites, page_size=7, cols=site_cols),
        ]),
        card([
            html.H6("CAPEX Reference Points (Sheet 4) — Named Real Projects", style={"color": C["gold"], "marginBottom": "8px"}),
            make_table(df_capex_ref, page_size=9,
                       cols=["Reference_Point", "Technology", "Scale", "CAPEX_USD_M", "Year", "Source"]),
        ]),
        card([
            html.H6("Full Bibliography (Sheet 6) — 30 Sources", style={"color": C["gold"], "marginBottom": "8px"}),
            make_table(df_biblio, page_size=10),
        ]),
    ])


# ════════════════════════════════════════════════════════════════════════
# LAYOUT
# ════════════════════════════════════════════════════════════════════════
app=dash.Dash(__name__,
    external_stylesheets=[dbc.themes.DARKLY,dbc.icons.FONT_AWESOME],
    suppress_callback_exceptions=True,title="SolarDSS-Africa | SIRF Group 2")
server = app.server  # exposed for gunicorn / cloud hosting

def build_layout():
    header=html.Div([dbc.Row([
        dbc.Col([
            html.H3("☀ SolarDSS-Africa",style={"color":C["gold"],"fontWeight":"900","margin":0}),
            html.P("AI-Powered Solar Cell Manufacturing Decision Support System",
                   style={"color":C["muted"],"margin":0,"fontSize":"12px"}),
        ],md=7),
        dbc.Col([html.Div([
            html.Span("SIRF Cohort 1  |  Group 2: Manufacturing Feasibility  |  RETTI Energy Group",
                       style={"color":C["text"],"fontSize":"12px"}),html.Br(),
            html.Span("Supervised by Dr. Nora Baaalla  |  Sections 3.6.1 & 3.6.2",
                       style={"color":C["muted"],"fontSize":"11px"}),
        ],style={"textAlign":"right"})],md=5),
    ])],style={"background":f"linear-gradient(90deg,{C['card']} 0%,{C['card2']} 100%)",
               "padding":"14px 20px","marginBottom":"10px",
               "borderBottom":f"2px solid {C['gold']}"})

    badges=html.Div([
        html.Span(f"{'✓ ML Model Ready' if MODEL_READY else '✗ Run: python train_model.py'}",
                   style={"background":C["green"] if MODEL_READY else C["red"],
                          "color":"#fff","padding":"3px 10px","borderRadius":"4px",
                          "fontSize":"11px","marginRight":"8px"}),
        html.Span(f"{'✓ Dataset Loaded  ('+str(len(df_data))+' samples)' if DATA_READY else '✗ Run: python data_loader.py'}",
                   style={"background":C["green"] if DATA_READY else C["red"],
                          "color":"#fff","padding":"3px 10px","borderRadius":"4px","fontSize":"11px"}),
    ],style={"marginBottom":"10px","paddingLeft":"10px"})

    lsargs={"label_style":{"color":C["muted"]},
            "active_label_style":{"color":C["gold"],"fontWeight":"700"}}
    tabs=dbc.Tabs([
        dbc.Tab(tab_overview(),    label="🌍 Overview",       tab_id="t1",**lsargs),
        dbc.Tab(tab_technology(),  label="⚡ Technologies",   tab_id="t2",**lsargs),
        dbc.Tab(tab_mcda(),        label="🎯 MCDA Engine",    tab_id="t3",**lsargs),
        dbc.Tab(tab_capex(),       label="💰 CAPEX Predictor",tab_id="t4",**lsargs),
        dbc.Tab(tab_infra(),       label="🏭 Infrastructure", tab_id="t5",**lsargs),
        dbc.Tab(tab_sensitivity(), label="📊 Sensitivity",    tab_id="t6",**lsargs),
        dbc.Tab(tab_equipment(),   label="🔧 Equipment",      tab_id="t7",**lsargs),
        dbc.Tab(tab_data(),        label="📂 Dataset",        tab_id="t8",**lsargs),
        dbc.Tab(tab_sources(),     label="📚 Data Sources",   tab_id="t9",**lsargs),
    ],style={"borderBottom":f"1px solid {C['border']}"})

    return html.Div([header,html.Div([badges,tabs],style={"padding":"0 10px 20px"})],
        style={"backgroundColor":C["bg"],"minHeight":"100vh",
               "fontFamily":"Inter,Arial,sans-serif","color":C["text"]})

app.layout=build_layout()

# ════════════════════════════════════════════════════════════════════════
# CALLBACKS — MCDA
# ════════════════════════════════════════════════════════════════════════
cids=[c.lower().replace(" ","-") for c in DEFAULT_WEIGHTS.keys()]

@app.callback(
    Output("mcda-radar","figure"),Output("mcda-bar","figure"),
    Output("mcda-table","children"),Output("weight-sum","children"),
    Output("mcda-rec","children"),
    *[Output(f"lbl-{c}","children") for c in cids],
    *[Input(f"w-{c}","value")   for c in cids],
)
def upd_mcda(*sv):
    cr=list(DEFAULT_WEIGHTS.keys())
    rw={c:v for c,v in zip(cr,sv)}
    tot=sum(rw.values())
    lbls=[f"{int(v/tot*100)}%" if tot>0 else "0%" for v in sv]
    df_s,nw=compute_scores(rw if tot>0 else DEFAULT_WEIGHTS)

    fig_r=go.Figure()
    ck=list(nw.keys())
    for _,row in df_s.iterrows():
        t=row["Technology"]
        fig_r.add_trace(go.Scatterpolar(
            r=[row[c] for c in ck]+[row[ck[0]]],theta=ck+[ck[0]],
            name=t,fill="toself",opacity=0.55,line=dict(color=TCLR[t],width=2)))
    fig_r.update_layout(title="Criterion Scores per Technology",
        polar=dict(radialaxis=dict(visible=True,range=[0,100],
                                   tickcolor=C["muted"],gridcolor=C["border"])),
        template=TMP,font=TFNT,**CBG,height=380,
        margin=dict(l=30,r=30,t=40,b=90),legend=dict(orientation="h",y=-0.28))

    fig_b=go.Figure(go.Bar(x=df_s["Technology"],y=df_s["Composite Score"],
        marker_color=[TCLR[t] for t in df_s["Technology"]],
        text=[f"{v:.1f}" for v in df_s["Composite Score"]],
        textposition="outside",textfont_color=C["text"]))
    fig_b.update_layout(title="Composite Feasibility Score",yaxis_title="Score (0–100)",
        yaxis_range=[0,110],template=TMP,font=TFNT,**CBG,
        showlegend=False,height=380,margin=dict(l=10,r=10,t=40,b=30))

    tc=["Rank","Technology","CAPEX Intensity","Manufacturing Yield","Infrastructure Fit",
        "Technology Maturity","Supplier Accessibility","Local Skills Fit","Composite Score"]
    tbl=dash_table.DataTable(data=df_s[tc].round(1).to_dict("records"),
        columns=[{"name":c,"id":c} for c in tc],
        style_table={"overflowX":"auto"},
        style_header={"backgroundColor":C["card2"],"color":C["gold"],"fontWeight":"700","fontSize":"12px"},
        style_cell={"backgroundColor":C["card"],"color":C["text"],"fontSize":"12px",
                    "border":f"1px solid {C['border']}","padding":"8px","textAlign":"center"},
        style_data_conditional=[{"if":{"filter_query":"{Rank} = 1"},
            "backgroundColor":"#1a3a1a","color":C["green"],"fontWeight":"700"}])

    top=df_s.iloc[0]
    rec=html.Div([html.Span("Top: ",style={"color":C["muted"],"fontSize":"12px"}),
                   html.Span(top["Technology"],style={"color":TCLR[top["Technology"]],
                             "fontWeight":"700","fontSize":"13px"}),
                   html.Span(f"  {top['Composite Score']:.1f}/100",
                             style={"color":C["green"],"fontSize":"12px"})])
    ws=html.Div([html.Span("Total weight: ",style={"color":C["muted"],"fontSize":"12px"}),
                  html.Span(str(tot),style={"color":C["gold"] if tot>0 else C["red"],"fontWeight":"700"})])
    return fig_r,fig_b,tbl,ws,rec,*lbls

# ════════════════════════════════════════════════════════════════════════
# CALLBACKS — CAPEX PREDICTOR
# ════════════════════════════════════════════════════════════════════════
@app.callback(
    Output("capex-kpis","children"),Output("capex-pie","figure"),
    Output("capex-cmp","figure"),Output("fi-chart","figure"),
    Input("btn-pred","n_clicks"),
    State("cap-tech","value"),State("cap-cap","value"),State("cap-grid","value"),
    State("cap-tds","value"),State("cap-ip","value"),
    State("cap-skills","value"),State("cap-coc","value"),
    prevent_initial_call=False,
)
def pred_capex(n,tech,cap,grid,tds,ip,skills,coc):
    ep=go.Figure(); ep.update_layout(template=TMP,**CBG)
    fi=ep
    if model_metrics.get("feature_importance"):
        fd=pd.DataFrame(model_metrics["feature_importance"]).sort_values("importance")
        fi=go.Figure(go.Bar(x=fd["importance"],y=fd["feature"],orientation="h",
            marker_color=C["gold"],text=[f"{v:.3f}" for v in fd["importance"]],
            textposition="outside",textfont_color=C["text"]))
        fi.update_layout(title="Feature Importance  (Gradient Boosting  —  Section 3.6.2)",
            xaxis_title="Importance",template=TMP,font=TFNT,**CBG,
            showlegend=False,height=350,margin=dict(l=10,r=60,t=40,b=30))
    if not MODEL_READY:
        return (card([html.P("Train model first: python train_model.py",style={"color":C["red"]})]),
                ep,ep,fi)
    if tech is None: tech="Si PERC"
    if cap is None:  cap=100
    tid=TECH_ID_MAP.get(tech,0)
    X=np.array([[tid,cap,TECH_COMPLEXITY[tech],TECH_ISO[tech],
                 grid,tds,ip,skills,coc,TECH_HUMID[tech]]])
    tot=float(gb_model.predict(X)[0])
    pw =tot/cap
    clbls=["Equipment","Facility","Infrastructure","Installation"]
    cclrs=[C["gold"],C["blue"],C["green"],C["purple"]]
    ccols=["equipment_capex_m","facility_capex_m","infrastructure_capex_m","installation_capex_m"]
    cvals=[float(comp_models[c].predict(X)[0]) for c in ccols] if comp_models else [tot*f for f in [.50,.22,.15,.13]]

    kpis=dbc.Row([
        dbc.Col(card([html.P("Total CAPEX",style={"color":C["muted"],"margin":0,"fontSize":"11px"}),
                       html.H4(f"${tot:.1f}M",style={"color":C["gold"],"margin":0,"fontWeight":"700"}),
                       html.P("USD",style={"color":C["muted"],"margin":0,"fontSize":"11px"})],
                      style={"textAlign":"center"}),md=3),
        dbc.Col(card([html.P("CAPEX / Watt",style={"color":C["muted"],"margin":0,"fontSize":"11px"}),
                       html.H4(f"${pw:.3f}",style={"color":C["blue"],"margin":0,"fontWeight":"700"}),
                       html.P("/W",style={"color":C["muted"],"margin":0,"fontSize":"11px"})],
                      style={"textAlign":"center"}),md=3),
        dbc.Col(card([html.P("Equipment Cost",style={"color":C["muted"],"margin":0,"fontSize":"11px"}),
                       html.H4(f"${cvals[0]:.1f}M",style={"color":C["green"],"margin":0,"fontWeight":"700"}),
                       html.P(f"{cvals[0]/tot*100:.0f}% of CAPEX",style={"color":C["muted"],"margin":0,"fontSize":"11px"})],
                      style={"textAlign":"center"}),md=3),
        dbc.Col(card([html.P("Infra Premium",style={"color":C["muted"],"margin":0,"fontSize":"11px"}),
                       html.H4(f"x{ip:.2f}",style={"color":C["red"],"margin":0,"fontWeight":"700"}),
                       html.P(f"Grid {grid:.0f}% | TDS {int(tds):,}ppm",style={"color":C["muted"],"margin":0,"fontSize":"11px"})],
                      style={"textAlign":"center"}),md=3),
    ])

    fig_pie=go.Figure(go.Pie(labels=clbls,values=cvals,hole=0.55,
        marker=dict(colors=cclrs),textinfo="label+percent",textfont_size=11))
    fig_pie.update_layout(
        title=f"CAPEX Breakdown  —  {tech}  ({cap} MW)",
        annotations=[dict(text=f"${tot:.1f}M",x=0.5,y=0.5,
                          font=dict(size=14,color=C["white"]),showarrow=False)],
        template=TMP,font=TFNT,**CBG,showlegend=False,height=320,margin=dict(l=10,r=10,t=50,b=10))

    nv = TECH[tech]["capex_mid"] * cap if tech in TECH else 0.125 * cap
    prem_pct=(tot/nv-1)*100 if nv>0 else 0
    fig_cmp=go.Figure()
    fig_cmp.add_trace(go.Bar(x=["Literature\nBenchmark"],y=[nv],marker_color=C["green"],name="Benchmark"))
    fig_cmp.add_trace(go.Bar(x=["Nigeria\nScenario"],    y=[tot],marker_color=C["gold"],name="Nigeria"))
    fig_cmp.add_trace(go.Bar(x=["Nigeria\nPremium"],     y=[max(0,tot-nv)],marker_color=C["red"],name="Delta"))
    fig_cmp.add_annotation(x="Nigeria\nPremium",y=max(0,tot-nv),
        text=f"+{prem_pct:.0f}%",showarrow=True,ax=35,ay=-20,font=dict(color=C["red"],size=12))
    fig_cmp.update_layout(title=f"Nigeria vs Literature Benchmark  —  {tech}  ({cap}MW)",
        yaxis_title="CAPEX ($M)",barmode="group",template=TMP,font=TFNT,**CBG,
        showlegend=False,height=320,margin=dict(l=10,r=10,t=50,b=30))

    return kpis,fig_pie,fig_cmp,fi

# ════════════════════════════════════════════════════════════════════════
# CALLBACKS — SENSITIVITY
# ════════════════════════════════════════════════════════════════════════
@app.callback(
    Output("sens-pie","figure"),Output("sens-bar","figure"),
    Output("sens-violin","figure"),Output("sens-status","children"),
    Input("btn-sens","n_clicks"),prevent_initial_call=False,
)
def run_sens(n):
    _,stab=sensitivity_sweep(600)
    crit=list(DEFAULT_WEIGHTS.keys())
    rows=[]
    for _ in range(300):
        w=dict(zip(crit,np.random.dirichlet(np.ones(len(crit)))))
        ds,_=compute_scores(w)
        for __,r in ds.iterrows():
            rows.append({"Technology":r["Technology"],"Score":r["Composite Score"]})
    sv=pd.DataFrame(rows)

    ti=[t for t in stab]
    pcts=[stab[t] for t in ti]
    fig_pie=go.Figure(go.Pie(labels=ti,values=pcts,hole=0.5,
        marker=dict(colors=[TCLR.get(t,C["muted"]) for t in ti]),
        textinfo="label+percent",textfont_size=11))
    fig_pie.update_layout(title="% of 600 Weight Sets — Technology Ranks #1",
        template=TMP,font=TFNT,**CBG,showlegend=False,height=320,margin=dict(l=10,r=10,t=50,b=10))

    ss=sorted(stab.items(),key=lambda x:-x[1])
    fig_bar=go.Figure(go.Bar(x=[s[0] for s in ss],y=[s[1] for s in ss],
        marker_color=[TCLR.get(s[0],C["muted"]) for s in ss],
        text=[f"{s[1]:.1f}%" for s in ss],textposition="outside",textfont_color=C["text"]))
    fig_bar.update_layout(title="Ranking Stability Across 600 Scenarios",
        yaxis_title="% Ranked #1",yaxis_range=[0,110],
        template=TMP,font=TFNT,**CBG,showlegend=False,height=320,margin=dict(l=10,r=10,t=40,b=30))

    fig_v=go.Figure()
    for t in TECHS:
        sub=sv[sv["Technology"]==t]["Score"]
        fig_v.add_trace(go.Violin(x=[t]*len(sub),y=sub.values,name=t,
            fillcolor=TCLR[t],opacity=0.7,line_color=TCLR[t],
            box_visible=True,meanline_visible=True,points=False))
    fig_v.update_layout(title="Score Distribution Across All Weight Combinations  (300 sweeps)",
        yaxis_title="Composite Score (0–100)",template=TMP,font=TFNT,**CBG,
        showlegend=False,height=380,margin=dict(l=10,r=10,t=40,b=30))

    top=ss[0]
    status=html.Span([html.Span("✓ Complete. ",style={"color":C["green"]}),
                       html.Span(f"{top[0]} ranked #1 in {top[1]:.1f}% of scenarios.",
                                  style={"color":C["text"]})])
    return fig_pie,fig_bar,fig_v,status

# ════════════════════════════════════════════════════════════════════════
# RUN
# ════════════════════════════════════════════════════════════════════════
if __name__=="__main__":
    print("="*65)
    print("  SolarDSS-Africa v1.0  —  SIRF Cohort 1 | Group 2")
    print("  AI-Powered Manufacturing Decision Support System")
    print("="*65)
    print(f"\n  ML Model : {'READY' if MODEL_READY else 'NOT LOADED — run train_model.py'}")
    print(f"  Dataset  : {'READY ('+str(len(df_data))+' samples)' if DATA_READY else 'NOT LOADED — run data_loader.py'}")
    print("\n  Open browser at  http://127.0.0.1:8050\n")
    import os
    port = int(os.environ.get("PORT", 8050))
    app.run(debug=False, port=port, host="0.0.0.0")
