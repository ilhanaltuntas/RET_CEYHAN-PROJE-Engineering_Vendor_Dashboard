#!/usr/bin/env python3
"""Standalone STQ & TQ dashboard generator.

Put TQ LOG.xlsx next to this script and run with Python 3.
Does not require third-party Python modules; regenerates the offline HTML dashboard.
"""
from __future__ import annotations

from collections import Counter
from datetime import date, timedelta
from pathlib import Path
from zipfile import ZipFile
import json
import re
import xml.etree.ElementTree as ET
import os
import subprocess
import time
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import webbrowser
import sys

ROOT = Path(__file__).resolve().parent
SOURCE = ROOT / 'TQ LOG.xlsx'
OUTPUT = ROOT / 'STQ_TQ_Dashboard.html'
XNS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'


def col_num(ref):
    result = 0
    for character in re.match(r'[A-Z]+', ref).group():
        result = result * 26 + ord(character) - 64
    return result - 1


def iso_date(value):
    if not value:
        return ''
    try:
        return (date(1899, 12, 30) + timedelta(days=float(value))).isoformat()
    except (ValueError, TypeError, OverflowError):
        return str(value)


def records_from_excel(path):
    records = []
    with ZipFile(path) as archive:
        strings_root = ET.fromstring(archive.read('xl/sharedStrings.xml'))
        strings = [''.join(item.itertext()) for item in strings_root.findall(XNS + 'si')]
        for row_type, name, header_row in [
            ('STQ', 'xl/worksheets/sheet1.xml', 8),
            ('TQ', 'xl/worksheets/sheet3.xml', 9),
        ]:
            root = ET.fromstring(archive.read(name))
            for row in root.find(XNS + 'sheetData'):
                if int(row.attrib.get('r', '0')) <= header_row:
                    continue
                columns = [''] * 13
                for cell in row:
                    idx = col_num(cell.attrib['r'])
                    if idx >= len(columns):
                        continue
                    cell_type = cell.attrib.get('t', '')
                    v = cell.find(XNS + 'v')
                    inline = cell.find(XNS + 'is')
                    text = v.text if v is not None and v.text is not None else ''
                    if cell_type == 's' and text:
                        text = strings[int(text)]
                    elif cell_type == 'inlineStr' and inline is not None:
                        text = ''.join(inline.itertext())
                    columns[idx] = text.strip()
                if not columns[3]:
                    continue
                records.append({
                    'type': row_type,
                    'from': columns[1],
                    'to': columns[2],
                    'number': columns[3],
                    'rev': columns[4],
                    'subject': columns[5],
                    'issued': iso_date(columns[6]),
                    'replied': iso_date(columns[7]),
                    'due': iso_date(columns[8]),
                    'status': columns[9],
                    'discipline': columns[11] or columns[10],
                    'project': columns[12],
                    'pending': columns[0],
                })
    return records


HTML_TEMPLATE = r'''<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Technical Query ve Site Technical Query DASHBOARD</title>
  <style>
    :root{--ink:#172b42;--slate:#5d6d82;--muted:#92a0b0;--bg:#f4f7fb;--panel:#fff;--navy:#122640;--blue:#2866d7;--line:#e5ebf3;--green:#119474;--amber:#d79b38;--red:#cb5573;--radius:15px}
    *{box-sizing:border-box}html{scroll-behavior:smooth}body{margin:0;background:var(--bg);color:var(--ink);font-family:Inter,'Segoe UI',Arial,sans-serif;font-size:13px;-webkit-font-smoothing:antialiased}
    .shell{max-width:1510px;margin:0 auto;padding:25px 29px 50px}
    .topbar{display:flex;justify-content:space-between;align-items:center;gap:22px;background:linear-gradient(108deg,#112541,#173b64 74%,#25618a);border-radius:19px;padding:26px 31px;color:white;overflow:hidden;position:relative}
    .topbar:after{content:'';position:absolute;right:-100px;top:-125px;width:340px;height:340px;border:1px solid #ffffff22;border-radius:50%;box-shadow:0 0 0 46px #ffffff08,0 0 0 110px #ffffff05;pointer-events:none}
    .brand{position:relative;z-index:1}.eyebrow{font-size:10px;font-weight:800;color:#9ac7ee;letter-spacing:2.1px;text-transform:uppercase}.topbar h1{font-size:27px;font-weight:750;letter-spacing:-.8px;margin:6px 0}.topbar p{margin:0;color:#d1dfed;font-size:12px}
    .source{position:relative;z-index:1;display:flex;align-items:center;gap:9px;padding:10px 14px;border:1px solid #ffffff36;border-radius:11px;background:#ffffff12;font-size:11px;font-weight:650;white-space:nowrap}.source b{background:#69d3a6;border-radius:50%;width:7px;height:7px;display:inline-block}
    .section-line{display:flex;align-items:center;justify-content:space-between;gap:10px;margin:23px 0 12px}.section-line h2{font-size:14px;font-weight:750;letter-spacing:-.2px;margin:0}.section-line span{font-size:11px;color:var(--slate)}
    .filters{background:var(--panel);border:1px solid var(--line);border-radius:var(--radius);padding:19px 20px 16px;box-shadow:0 5px 22px #233d6105}
    .filter-grid{display:grid;grid-template-columns:repeat(6,minmax(0,1fr));gap:13px}.field label{display:block;text-transform:uppercase;letter-spacing:.65px;font-size:10px;font-weight:800;color:#697c92;margin-bottom:8px}
    select,input{width:100%;height:38px;padding:0 11px;border:1px solid #dce5ee;border-radius:9px;background:#fafcff;color:#23374e;font:inherit;outline:0;min-width:0}select:focus,input:focus{border-color:#6b98ec;box-shadow:0 0 0 3px #3979e71a}select{cursor:pointer;white-space:nowrap;text-overflow:ellipsis}
    .filter-foot{display:flex;align-items:center;justify-content:space-between;gap:12px;margin-top:14px;padding-top:13px;border-top:1px solid #edf1f5;color:#77889a;font-size:11px}.btn{font:inherit;border:1px solid #dae4ef;border-radius:9px;background:#fff;color:#2e526f;padding:9px 13px;font-weight:750;cursor:pointer}.btn:hover{background:#eaf3ff}.btn.primary{border-color:#2866d7;background:#2866d7;color:#fff}.btn.primary:hover{background:#1754c3}
    .kpi-grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:14px}.kpi{display:flex;gap:15px;align-items:center;min-height:88px;padding:14px 18px;background:var(--panel);border:1px solid var(--line);border-radius:13px;box-shadow:0 5px 20px #183c6605}.kpi-icon{width:38px;height:38px;border-radius:11px;background:#eaf1fc;display:grid;place-items:center;flex-shrink:0;color:var(--blue);font-size:18px;font-weight:900}.kpi.stq .kpi-icon{background:#e6f5f0;color:#168f75}.kpi.tq .kpi-icon{background:#f0edfb;color:#7958bc}.kpi-label{font-size:10px;letter-spacing:1.1px;font-weight:800;color:#798aa0;text-transform:uppercase}.kpi-num{margin-top:3px;font-size:27px;line-height:1.1;font-weight:780;letter-spacing:-.6px}.kpi-foot{font-size:10px;color:#96a3b2;margin-top:4px}
    .analysis-grid{display:grid;grid-template-columns:minmax(0,.93fr) minmax(0,1.07fr);gap:15px}.panel{background:#fff;border:1px solid var(--line);border-radius:var(--radius);padding:21px;box-shadow:0 5px 20px #193b6505;min-width:0}.panel-title{display:flex;align-items:baseline;justify-content:space-between;gap:9px;margin:0 0 16px}.panel-title h3{margin:0;font-size:14px;font-weight:750}.panel-title small{color:var(--muted);font-size:10px}
    .discipline-section{margin-top:15px;grid-template-columns:1fr}
    .status-body{display:flex;gap:26px;align-items:center;min-height:213px}.donut{width:172px;height:172px;flex:0 0 172px;border-radius:50%;display:grid;place-items:center;position:relative;background:#e8edf4}.donut:after{content:'';width:125px;height:125px;background:white;border-radius:50%;position:absolute;inset:0;margin:auto}.donut-center{z-index:1;text-align:center}.donut-center strong{display:block;font-size:24px;letter-spacing:-.6px}.donut-center small{color:var(--muted);font-size:10px}.legend{flex:1;min-width:0;display:grid;gap:12px}.legend-item{display:flex;align-items:center;gap:8px;font-size:11px;color:#617389}.dot{height:9px;width:9px;border-radius:3px;flex:0 0 auto}.legend-item .name{flex:1;min-width:0}.legend-item strong{font-size:12px;color:#2b4055}
    .bars{display:grid;gap:10px}.bar-title{display:flex;align-items:baseline;justify-content:space-between;gap:13px;margin:0 0 5px}.bar-title .name{font-size:11px;color:#40556d;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;max-width:85%}.bar-title .value{color:#607286;font-size:11px;font-weight:750}.track{height:7px;background:#edf2f8;border-radius:20px;overflow:hidden}.fill{height:100%;border-radius:20px;background:linear-gradient(90deg,#448be2,#2866d7);min-width:0;transition:width .25s ease}
    .project-block{display:grid;grid-template-columns:1fr 1fr;gap:19px}.project-row{min-width:0}.project-row .bar-title{gap:8px}.project-row .name{font-weight:600;white-space:normal!important}.project-row .track{height:8px}.project-row .fill{background:linear-gradient(90deg,#52abc8,#3274b7)}
    .table-top{display:flex;justify-content:space-between;align-items:center;gap:14px;flex-wrap:wrap;margin-bottom:14px}.table-top .left{display:flex;align-items:baseline;gap:10px}.table-top h3{margin:0;font-size:14px}.table-top small{color:#8a9aac}.table-tools{display:flex;gap:9px;align-items:center}.search{width:260px;background:#fbfcff}.table-wrap{width:100%;overflow-x:auto;border:1px solid #e8edf3;border-radius:10px}
    table{width:100%;border-collapse:collapse;min-width:1110px}thead{background:#f5f8fc}th{text-align:left;font-size:10px;letter-spacing:.5px;text-transform:uppercase;font-weight:800;color:#6e8093;padding:13px 13px;white-space:nowrap;border-bottom:1px solid #e6edf4;cursor:pointer;user-select:none}th:hover{color:var(--blue)}td{font-size:11px;color:#53657a;padding:12px 13px;border-bottom:1px solid #eff3f7;vertical-align:middle}tbody tr:hover{background:#fafcff}tbody tr:last-child td{border-bottom:0}.mono{font-family:Consolas,'SFMono-Regular',monospace;white-space:nowrap;font-size:10.5px;font-weight:700;color:#25548d}.subject{max-width:340px;min-width:235px;color:#273e55;font-weight:600}.project-text{max-width:185px;min-width:140px}.discipline-text{max-width:155px;min-width:125px}.clip{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.pill{display:inline-block;font-size:10px;font-weight:800;border-radius:7px;padding:5px 8px;white-space:nowrap}.pill.stq{background:#e8f6f0;color:#19856d}.pill.tq{background:#efedfa;color:#7050ae}.status-pill{display:inline-block;font-size:10px;font-weight:750;white-space:nowrap;padding:5px 8px;border-radius:7px;background:#e9f4ef;color:#22866b}.status-pill.late{background:#fff2e1;color:#b17a29}.status-pill.open{background:#fcebf0;color:#c14b68}.status-pill.unknown{background:#edf2f7;color:#677a8b}.route{white-space:nowrap;color:#4a6280;font-weight:650}.date{white-space:nowrap;color:#72879b}
    .pager{display:flex;align-items:center;justify-content:space-between;gap:15px;margin-top:14px;color:#8494a5;font-size:11px}.pager-actions{display:flex;align-items:center;gap:12px}.pager .btn{padding:7px 10px}.empty{text-align:center;color:#879bad;padding:40px;font-size:12px}.footer{color:#95a2b1;text-align:center;margin-top:22px;font-size:10px}
    @media(max-width:1180px){.filter-grid{grid-template-columns:repeat(3,minmax(0,1fr))}.status-body{gap:15px}.donut{width:143px;height:143px;flex-basis:143px}.donut:after{width:100px;height:100px}.donut-center strong{font-size:21px}}@media(max-width:820px){.shell{padding:13px}.topbar{padding:19px}.topbar h1{font-size:21px}.source{display:none}.filter-grid{grid-template-columns:repeat(2,minmax(0,1fr))}.analysis-grid{grid-template-columns:1fr}.kpi{padding:12px}.kpi-num{font-size:22px}.kpi-icon{display:none}.project-block{grid-template-columns:1fr}}@media(max-width:540px){.filter-grid{grid-template-columns:1fr 1fr;gap:9px}.filter-grid .field:nth-child(2),.filter-grid .field:nth-child(3){grid-column:span 2}.filter-grid select{font-size:12px}.kpi-grid{gap:7px}.kpi{min-height:75px;padding:10px}.kpi-num{font-size:20px}.kpi-label{font-size:9px}.kpi-foot{font-size:9px}.status-body{flex-direction:column;align-items:stretch}.donut{margin:auto}.legend{grid-template-columns:1fr 1fr}.search{width:100%}.table-tools{width:100%}.table-top .left{width:100%}}
    .ret-view{display:flex;align-items:center;gap:10px;margin:0 0 15px;font-size:12px;color:#617389}.ret-view select{border:1px solid #dbe4ee;border-radius:8px;padding:7px 10px;background:white;color:#263f58}
    h1,h2,h3,.kpi-label,.field label,th{font-family:Montserrat,Inter,'Segoe UI',Arial,sans-serif;font-weight:700}
    body,select,input,button,td,.kpi-num,.bar-title,.legend,.pager{font-family:Inter,'Segoe UI',Arial,sans-serif}

    .ret-charts-layout{display:grid;grid-template-columns:minmax(0,1.08fr) minmax(0,.92fr);gap:15px;align-items:stretch}
    .ret-status-stack{display:grid;grid-template-rows:1fr 1fr;gap:15px;min-width:0}
    .ret-status-stack .panel{padding:15px 18px}
    .ret-status-stack .panel-title{margin-bottom:9px}
    .ret-status-stack .panel-title h3{font-size:13px}
    .ret-status-stack .status-body{min-height:130px;gap:18px}
    .ret-status-stack .donut{width:112px;height:112px;flex:0 0 112px}
    .ret-status-stack .donut:after{width:79px;height:79px}
    .ret-status-stack .donut-center strong{font-size:20px}
    .ret-status-stack .legend{gap:7px}
    .ret-status-stack .legend-item{font-size:10px}
    .ret-discipline-column{min-width:0}
    .ret-discipline-column .panel{height:100%}
    @media(max-width:820px){.ret-charts-layout{grid-template-columns:1fr}.ret-status-stack{grid-template-rows:auto auto}}
    @media(max-width:540px){.ret-status-stack .status-body{flex-direction:row;align-items:center}.ret-status-stack .donut{margin:0}.ret-status-stack .legend{grid-template-columns:1fr}}

    /* Refined executive dashboard styling: visual only, no data changes */
    .kpi-grid{gap:16px;margin-bottom:5px}
    .kpi{position:relative;overflow:hidden;min-height:96px;padding:18px 22px;border:1px solid #e0e8f1;border-radius:17px;box-shadow:0 8px 25px rgba(27,56,93,.045);transition:box-shadow .2s ease,transform .2s ease}
    .kpi:before{content:'';position:absolute;left:0;top:19px;bottom:19px;width:3px;border-radius:0 3px 3px 0;background:#377bdc}
    .kpi.stq:before{background:#1da58c}.kpi.tq:before{background:#8569ce}
    .kpi-icon{width:42px;height:42px;border-radius:13px;font-size:18px}
    .kpi-label{font-size:10px;letter-spacing:1.25px;color:#60758f}
    .kpi-num{font-size:29px;letter-spacing:-.85px;color:#122c4b}
    .kpi-foot{font-size:10px;color:#7d91a7}
    .ret-charts-layout{grid-template-columns:minmax(0,1.05fr) minmax(0,.95fr);gap:16px}
    .ret-status-stack{gap:16px}
    .ret-status-stack .panel,.ret-discipline-column .panel{border:1px solid #e0e8f1;border-radius:17px;box-shadow:0 8px 25px rgba(27,56,93,.045);background:#fff}
    .ret-status-stack .panel{padding:19px 22px}
    .ret-status-stack .panel-title{align-items:center;margin-bottom:12px}
    .ret-status-stack .panel-title h3,.ret-discipline-column .panel-title h3{font-size:13px;letter-spacing:.1px;color:#163451}
    .ret-status-stack .panel-title small,.ret-discipline-column .panel-title small{font-size:10px;color:#8497ac}
    .ret-status-stack .status-body{min-height:134px;gap:24px}
    .ret-status-stack .donut{width:120px;height:120px;flex:0 0 120px}
    .ret-status-stack .donut:after{width:85px;height:85px}
    .ret-status-stack .donut-center strong{font-size:22px;color:#153451}
    .ret-status-stack .legend{gap:9px}
    .ret-status-stack .legend-item{font-size:10px;color:#597089}
    .ret-status-stack .legend-item strong{font-size:11px;font-weight:750;color:#193a5c}
    .ret-discipline-column .panel{padding:21px 22px}
    .ret-discipline-column .panel-title{margin-bottom:18px}
    .ret-discipline-column .bars{gap:11px}
    .ret-discipline-column .bar-title{margin-bottom:6px}
    .ret-discipline-column .track{border-radius:9px;overflow:hidden}
    .ret-discipline-column .fill{border-radius:9px}
    @media(max-width:820px){.ret-charts-layout{grid-template-columns:1fr}.ret-status-stack{grid-template-rows:auto auto}}
    @media(max-width:540px){.kpi{padding:12px}.kpi-num{font-size:23px}.ret-status-stack .status-body{flex-direction:column}.ret-status-stack .donut{margin:auto}.ret-status-stack .legend{grid-template-columns:1fr 1fr}}

    /* Compact, softly tinted KPI cards; all data logic unchanged */
    .topbar{padding:16px 24px;border-radius:15px;min-height:0}
    .topbar h1{font-size:22px;line-height:1.25;margin:3px 0}
    .kpi-grid{gap:12px;margin-bottom:0}
    .kpi{min-height:72px;padding:11px 15px;gap:11px;border-radius:13px;box-shadow:0 3px 12px rgba(27,56,93,.04);background:linear-gradient(110deg,#edf4ff 0%,#f6f9ff 100%)}
    .kpi.stq{background:linear-gradient(110deg,#e5f7f1 0%,#f3fbf8 100%)}
    .kpi.tq{background:linear-gradient(110deg,#f0ebff 0%,#faf7ff 100%)}
    .kpi:before{top:13px;bottom:13px}
    .kpi-icon{width:42px;height:36px;border-radius:9px;font-size:12px;letter-spacing:.2px;font-weight:850}
    .kpi-label{font-size:9px;letter-spacing:1px}
    .kpi-num{font-size:24px;margin-top:2px;line-height:1.05}
    .kpi-foot{font-size:9px;margin-top:2px}
    @media(max-width:820px){.kpi-icon{display:grid}.topbar h1{font-size:19px}}
    @media(max-width:540px){.kpi{padding:9px;gap:6px;min-height:66px}.kpi-icon{width:29px;height:29px;font-size:9px}.kpi-num{font-size:20px}.topbar{padding:13px 16px}}

    /* Compact, color-tinted analytics panels */
    .ret-charts-layout{gap:12px;grid-template-columns:minmax(0,1.04fr) minmax(0,.96fr)}
    .ret-status-stack{gap:12px;grid-template-rows:auto auto}
    .ret-status-stack .panel,.ret-discipline-column .panel{box-shadow:0 3px 12px rgba(24,60,102,.035);border-radius:13px}
    .ret-status-stack .panel{padding:12px 16px;background:linear-gradient(115deg,#eaf8f4 0%,#f8fcfb 85%)}
    .ret-status-stack .panel:nth-child(2){background:linear-gradient(115deg,#fff4e7 0%,#fffaf4 85%)}
    .ret-discipline-column .panel{padding:14px 17px;background:linear-gradient(115deg,#edf3ff 0%,#f8faff 85%)}
    .ret-status-stack .panel-title{margin-bottom:7px}
    .ret-status-stack .status-body{min-height:106px;gap:15px}
    .ret-status-stack .donut{width:98px;height:98px;flex:0 0 98px}
    .ret-status-stack .donut:after{width:69px;height:69px}
    .ret-status-stack .donut-center strong{font-size:18px}
    .ret-status-stack .donut-center small{font-size:9px}
    .ret-status-stack .legend{gap:5px}
    .ret-status-stack .legend-item{font-size:10px}
    .ret-discipline-column .panel-title{margin-bottom:11px}
    .ret-discipline-column .bars{gap:7px}
    .ret-discipline-column .bar-title{margin-bottom:3px}
    .ret-discipline-column .track{height:6px}
    @media(max-width:820px){.ret-charts-layout{grid-template-columns:1fr}}
    @media(max-width:540px){.ret-status-stack .status-body{flex-direction:row;align-items:center}.ret-status-stack .donut{margin:0}.ret-status-stack .legend{grid-template-columns:1fr}}
    /* Red share of each blue discipline bar represents unanswered records */
    .discipline-total{position:relative;overflow:hidden;display:block}
    .discipline-unanswered{position:absolute;right:0;top:0;bottom:0;background:#dc5269;border-radius:0 8px 8px 0}
    .unanswered-count{color:#c6425b;font-size:9px;font-weight:700;margin-left:5px;white-space:nowrap}
  .kpi-grid .kpi[role="button"]{cursor:pointer;transition:transform .15s,box-shadow .15s}.kpi-grid .kpi[role="button"]:hover{transform:translateY(-2px);box-shadow:0 5px 18px #20385820}.kpi-grid .kpi[role="button"]:focus-visible{outline:3px solid #2368e8;outline-offset:3px}
  .topbar{justify-content:center;text-align:center}.topbar .brand{width:100%;text-align:center}
  .project-block{align-items:stretch}.project-card{border:1px solid #e2eaf2;border-radius:13px;padding:15px;background:#fffaf4;min-width:0}.project-card h4{font-size:13px;margin:0 0 14px;color:#143451}.project-card .status-body{min-height:0;gap:16px}.project-card .donut{width:110px;height:110px;flex:0 0 110px}.project-card .donut:after{width:78px;height:78px}.project-card .donut-center strong{font-size:18px}.project-card .legend{gap:8px}.project-card .legend-item{font-size:10px}.project-card .legend-item strong{font-size:11px}
  .project-card:nth-child(odd){background:#eef8f3;border-color:#cce7dc}
  .project-card:nth-child(even){background:#edf5fc;border-color:#cbdff1}
  /* Compact project distribution without changing other panels */
  .panel:has(> #projectBars){padding:12px 14px}
  .panel:has(> #projectBars) .panel-title{margin-bottom:9px!important}
  #projectBars{gap:12px}
  #projectBars .project-card{padding:10px 12px;border-radius:11px}
  #projectBars .project-card h4{margin:0 0 7px;font-size:12px}
  #projectBars .status-body{gap:12px}
  #projectBars .donut{width:86px;height:86px;flex:0 0 86px}
  #projectBars .donut:after{width:61px;height:61px}
  #projectBars .donut-center strong{font-size:15px}
  #projectBars .legend{gap:5px}
  #projectBars .legend-item{font-size:10px}
  @media(max-width:540px){.project-card .status-body{flex-direction:row;align-items:center}.project-card .donut{margin:0}.project-card .legend{grid-template-columns:1fr}}
  /* Smaller chart panels, without changing chart data or filtering */
  .analysis-grid{gap:11px}
  .analysis-grid .panel,.discipline-section .panel{padding:12px 14px}
  .analysis-grid .panel-title,.discipline-section .panel-title{margin-bottom:8px}
  .ret-charts-layout{gap:10px}
  .ret-status-stack .panel,.ret-discipline-column .panel{padding:10px 12px}
  .ret-status-stack .status-body{min-height:88px;gap:10px}
  .ret-status-stack .donut{width:80px;height:80px;flex:0 0 80px}
  .ret-status-stack .donut:after{width:57px;height:57px}
  .ret-status-stack .donut-center strong{font-size:15px}
  .ret-status-stack .legend{gap:3px}
  .ret-discipline-column .bars{gap:5px}
  .ret-discipline-column .bar-title{margin-bottom:2px}
  .ret-discipline-column .track{height:5px}
  #projectBars .project-card{padding:8px 10px}
  #projectBars .donut{width:76px;height:76px;flex:0 0 76px}
  #projectBars .donut:after{width:54px;height:54px}
  #projectBars .donut-center strong{font-size:14px}
  #projectBars .status-body{min-height:0;gap:10px}
  #projectBars .legend{gap:3px}
  #projectBars .project-card h4{margin-bottom:6px}
  .filter-heading-actions{display:flex;align-items:center;gap:12px;flex-wrap:wrap}
  #toggleFilters{padding:7px 12px;font-size:11px;cursor:pointer}
  #filterPanel[hidden]{display:none!important}
  </style>
</head>
<body>
<div class="shell">
  <div class="section-line"><h2>Filters <span style="color:#9aa8b7;font-weight:400;font-size:11px"> / FILTERS</span></h2><div class="filter-heading-actions"><span id="activeFilters">All records displayed</span><button id="toggleFilters" class="btn" type="button" aria-controls="filterPanel" aria-expanded="true">Hide filters ▲</button></div></div>
  <section class="filters" id="filterPanel"><div class="filter-grid">
      <div class="field"><label for="project">Project</label><select id="project"><option value="">All projects</option></select></div>
      <div class="field"><label for="discipline">Discipline</label><select id="discipline"><option value="">All disciplines</option></select></div>
      <div class="field"><label for="status">Status</label><select id="status"><option value="">All statuses</option></select></div>
      <div class="field"><label for="from">FROM · Sender</label><select id="from"><option value="">All senders</option></select></div>
      <div class="field"><label for="to">TO · Recipient</label><select id="to"><option value="">All receivers</option></select></div>
      <div class="field"><label for="type">Type</label><select id="type"><option value="">STQ &amp; TQ</option></select></div>
    </div><div class="filter-foot"><span id="filterNotice">Filters apply to all charts and KPIs.</span><button id="reset" class="btn" type="button">↻ &nbsp;Clear filters</button></div></section>
  <div id="homeView">
  <header class="topbar"><div class="brand"><h1>TECNICAL QUERY (STQ/TQ) DASHBOARD</h1></div></header>
  <div class="section-line"><h2>Overview <span style="color:#9aa8b7;font-weight:400;font-size:11px"> / KPIs</span></h2><div class="kpi-view-control"><label for="kpiScope">KPI Scope</label><select id="kpiScope" aria-label="KPI scope"><option value="all">All Log Records</option><option value="ret">RET Only</option></select></div></div>
  <section class="kpi-grid" aria-label="KPI summary"><div class="kpi"><div class="kpi-icon">≡</div><div><div class="kpi-label">Total Records</div><div class="kpi-num" id="totalKpi">—</div><div class="kpi-foot">Total records</div></div></div><div class="kpi stq"><div class="kpi-icon">STQ</div><div><div class="kpi-label">STQ</div><div class="kpi-num" id="stqKpi">—</div><div class="kpi-foot">Site Technical Query</div></div></div><div class="kpi tq"><div class="kpi-icon">TQ</div><div><div class="kpi-label">TQ</div><div class="kpi-num" id="tqKpi">—</div><div class="kpi-foot">Technical Query</div></div></div></section>
  <div class="section-line"><h2>Distribution Analysis <span style="color:#9aa8b7;font-weight:400;font-size:11px"> / ANALYTICS</span></h2><span>Live updates based on filters</span></div>
  <section class="ret-charts-layout"><div class="ret-status-stack"><article class="panel"><div class="panel-title"><h3>SENT BY RET</h3><small id="statusSubtitle">Exact FROM = RET</small></div><div class="status-body"><div class="donut" id="donut"><div class="donut-center"><strong id="donutCount">—</strong><small>records</small></div></div><div id="statusLegend" class="legend"></div></div></article><article class="panel"><div class="panel-title"><h3>AWAITING RESPONSE FROM RET</h3><small id="statusSubtitleTo">Exact TO = RET</small></div><div class="status-body"><div class="donut" id="donutTo"><div class="donut-center"><strong id="donutCountTo">—</strong><small>records</small></div></div><div id="statusLegendTo" class="legend"></div></div></article></div><div class="ret-discipline-column"><article class="panel"><div class="panel-title"><h3>Discipline Distribution</h3><small id="disciplineSubtitle">All log records · Top 10 disciplines</small></div><div class="bars" id="disciplineBars"></div></article></div></section>
  <section class="panel" style="margin-top:15px"><div class="panel-title" style="margin-bottom:15px"><h3>Project Distribution</h3><small>Project status breakdown</small></div><div id="projectBars" class="project-block"></div></section>
  <div class="section-line"><h2>Document List <span style="color:#9aa8b7;font-weight:400;font-size:11px"> / DOCUMENT REGISTER</span></h2><span>Click headers to sort</span></div>
  <section class="panel"><div class="table-top"><div class="left"><h3>STQ / TQ Register</h3><small id="rowCount"></small></div><div class="table-tools"><input class="search" id="search" type="search" placeholder="Belge no, konu, proje veya gönderen ara…" aria-label="Belge listesinde ara"><button class="btn primary" type="button" id="export">↓ Export XLSX</button></div></div><div class="table-wrap"><table><thead><tr><th data-sort="type">Type</th><th data-sort="number">Document No ↕</th><th data-sort="subject">Subject ↕</th><th data-sort="project">Project ↕</th><th data-sort="discipline">Discipline ↕</th><th data-sort="from">FROM ↕</th><th data-sort="to">TO ↕</th><th data-sort="status">Status ↕</th><th data-sort="issued">Issued Date ↕</th></tr></thead><tbody id="rows"></tbody></table></div><div class="pager"><span id="rangeInfo">—</span><div class="pager-actions"><button class="btn" id="prev" type="button">‹ Previous</button><span id="pageInfo">1 / 1</span><button class="btn" id="next" type="button">Next ›</button></div></div></section>
  </div>
  <section id="kpiDetail" class="panel" style="display:none;margin-top:16px;padding:20px">
    <div class="table-top"><div class="left"><button class="btn primary" type="button" id="backHome">← Back to Dashboard</button><h3 id="detailTitle" style="margin-top:12px">Records</h3><small id="detailCount"></small></div></div>
    <div class="table-wrap"><table><thead><tr><th>Type</th><th>Document No</th><th>Subject</th><th>Project</th><th>Discipline</th><th>FROM</th><th>TO</th><th>Status</th><th>Issued Date</th></tr></thead><tbody id="detailRows"></tbody></table></div>
    <div class="pager"><span id="detailRange"></span><div class="pager-actions"><button class="btn" type="button" id="detailPrev">‹ Previous</button><span id="detailPage"></span><button class="btn" type="button" id="detailNext">Next ›</button></div></div>
  </section>
  <div class="footer">Çevrimdışı kullanılabilir • Veriler bu HTML dosyasının içinde tutulur • Excel değiştiğinde Python dosyasını çalıştırarak yenileyin.</div>
</div>
<script id="dashboard-data" type="application/json">__DATA__</script>
<script>
  document.addEventListener('DOMContentLoaded',()=>{
    const button=document.getElementById('toggleFilters');
    const panel=document.getElementById('filterPanel');
    button.addEventListener('click',()=>{
      panel.hidden=!panel.hidden;
      button.setAttribute('aria-expanded',String(!panel.hidden));
      button.textContent=panel.hidden?'Show filters ▼':'Hide filters ▲';
    });
  });
(function () {
  'use strict';
  const source = JSON.parse(document.getElementById('dashboard-data').textContent);
  const keys = ['project','discipline','status','from','to','type'];
  const elem = id => document.getElementById(id);
  const escapeText = value => String(value == null ? '' : value).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const countFmt = new Intl.NumberFormat('en-US');
  let filtered = source, page = 1, sortBy = 'issued', descending = true;
  const PAGE_SIZE = 15;
  const statuses = ['Replied Without Delay','Replied With Delay','NOT ANSWERED','Not Replied Yet And Overdue'];
  const statusColors = {'Replied Without Delay':'#21a486','Replied With Delay':'#efb454','NOT ANSWERED':'#d45d7b','Not Replied Yet And Overdue':'#8169c4'};
  const getCounts = (rows,key) => {const obj = new Map(); rows.forEach(row => obj.set(row[key] || 'Unspecified',(obj.get(row[key]||'Unspecified')||0)+1)); return [...obj.entries()].sort((a,b)=>b[1]-a[1] || String(a[0]).localeCompare(String(b[0]),'en'));};
  const number = n => countFmt.format(n);
  const isRetGroup = v => ['RET','BNI','BNL'].includes(String(v||'').trim().toUpperCase());
  const scopedRows = () => elem('kpiScope').value === 'ret' ? filtered.filter(r=>isRetGroup(r.from)||isRetGroup(r.to)) : filtered;
  function populate(key) {
    const select = elem(key);
    const options = [...new Set(source.map(r=>r[key]).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'en',{numeric:true}));
    for (const value of options){const option=document.createElement('option');option.value=value;option.textContent=value;select.appendChild(option);}
  }
  keys.forEach(key=>{populate(key);elem(key).addEventListener('change',update);});
  const safeStr = value => String(value||'').toLocaleLowerCase('en-US');
  function update() {
    const text = safeStr(elem('search').value.trim());
    filtered = source.filter(row => keys.every(key => !elem(key).value || row[key]===elem(key).value)
      && (!text || ['number','subject','project','discipline','status','from','to','type','rev'].some(key=>safeStr(row[key]).includes(text))));
    page = 1;
    elem('activeFilters').textContent = keys.filter(key=>elem(key).value).length + (text?1:0) > 0 ? 'Active filters: '+(keys.filter(key=>elem(key).value).length+(text?1:0)) : 'All records displayed';
    elem('filterNotice').textContent = `${number(filtered.length)} / ${number(source.length)} records displayed`;
    const kpiRows=scopedRows();
    elem('totalKpi').textContent=number(kpiRows.length);
    elem('stqKpi').textContent=number(kpiRows.filter(row=>row.type==='STQ').length);
    elem('tqKpi').textContent=number(kpiRows.filter(row=>row.type==='TQ').length);
    elem('donutCount').textContent=number(kpiRows.length);
    elem('statusSubtitle').textContent=elem('kpiScope').value==='ret'?'FROM = RET / BNI / BNL':'All log records';
    elem('statusSubtitleTo').textContent=elem('kpiScope').value==='ret'?'TO = RET / BNI / BNL':'All log records';
    elem('disciplineSubtitle').textContent=elem('kpiScope').value==='ret'?'RET / BNI / BNL · Top 10 disciplines':'All log records · Top 10 disciplines';
    drawStatus(); drawDisciplines(); drawProjects(); drawTable();
  }
  function drawStatus() {
    function render(side,suffix) {
      const rows=elem('kpiScope').value==='ret' ? scopedRows().filter(row=>isRetGroup(row[side])) : scopedRows();
      const ctr=new Map(getCounts(rows,'status'));
      const seen=statuses.filter(status=>ctr.has(status));
      for(const status of ctr.keys()) if(!seen.includes(status)) seen.push(status);
      const total=rows.length;
      let current=0;
      const stops=seen.map(status=>{const start=current;current+=total?ctr.get(status)/total*100:0;return `${statusColors[status]||'#92a6b5'} ${start}% ${current}%`;});
      elem('donut'+suffix).style.background=total?`conic-gradient(${stops.join(',')})`:'#e8edf4';
      elem('donutCount'+suffix).textContent=number(total);
      elem('statusLegend'+suffix).innerHTML=seen.length?seen.map(status=>`<div class="legend-item"><i class="dot" style="background:${statusColors[status]||'#92a6b5'}"></i><span class="name">${escapeText(status==='Not Replied Yet And Overdue'?'Withdrawn':status)}</span><strong>${number(ctr.get(status))}</strong></div>`).join(''):'<span style="color:#9aa8b7">No matching records</span>';
    }
    render('from','');
    render('to','To');
  }
  function drawDisciplines() {
    const retRows=scopedRows();
    const entries=getCounts(retRows,'discipline').slice(0,10); const max=entries[0]?.[1]||1;
    const unansweredStatuses=new Set(['NOT ANSWERED']);
    const unansweredByDiscipline=new Map();
    retRows.forEach(row=>{
      if(unansweredStatuses.has(String(row.status||'').trim())) {
        const name=row.discipline||'Unspecified';
        unansweredByDiscipline.set(name,(unansweredByDiscipline.get(name)||0)+1);
      }
    });
    elem('disciplineBars').innerHTML=entries.length?entries.map(([name,value])=>{
      const unanswered=unansweredByDiscipline.get(name)||0;
      const redWidth=unanswered/value*100;
      return `<div><div class="bar-title"><span class="name" title="${escapeText(name)}">${escapeText(name)}</span><span class="value">${number(value)}${unanswered?` <span class="unanswered-count" title="Unanswered: ${number(unanswered)}">· ${number(unanswered)} unanswered</span>`:''}</span></div><div class="track"><div class="fill discipline-total" style="width:${value/max*100}%" title="Total: ${number(value)} | Unanswered: ${number(unanswered)}"><span class="discipline-unanswered" style="width:${redWidth}%"></span></div></div></div>`;
    }).join(''):'<div class="empty">No matching disciplines.</div>';
  }
  function drawProjects() {
    const rows=scopedRows();
    const entries=getCounts(rows,'project');
    const projectPalettes={
      'Ceyhan PDH-PP Plant - RET':['#21a486','#efb454','#d45d7b','#8169c4'],
      'Ceyhan Terminal Facility - RET':['#3274b7','#67b7d1','#e58b50','#a18bd5']
    };
    const statusOrder=['Replied Without Delay','Replied With Delay','NOT ANSWERED','Not Replied Yet And Overdue'];
    const projectColor=(project,status)=>{
      const palette=projectPalettes[project]||['#3288bd','#66c2a5','#fc8d62','#8da0cb'];
      const index=statusOrder.indexOf(status);
      return index<0?'#92a6b5':palette[index];
    };
    elem('projectBars').innerHTML=entries.length?entries.map(([name,value])=>{
      const counts=new Map(getCounts(rows.filter(r=>(r.project||'Unspecified')===name),'status'));
      const seen=statuses.filter(status=>counts.has(status));
      for(const status of counts.keys())if(!seen.includes(status))seen.push(status);
      let current=0;
      const stops=seen.map(status=>{const start=current;current+=counts.get(status)/value*100;return `${projectColor(name,status)} ${start}% ${current}%`;});
      const gradient=stops.length?`conic-gradient(${stops.join(',')})`:'#e8edf4';
      const legend=seen.map(status=>`<div class="legend-item"><i class="dot" style="background:${projectColor(name,status)}"></i><span class="name">${escapeText(status==='Not Replied Yet And Overdue'?'Withdrawn':status)}</span><strong>${number(counts.get(status))}</strong></div>`).join('');
      return `<article class="project-card"><h4>${escapeText(name)}</h4><div class="status-body"><div class="donut" style="background:${gradient}"><div class="donut-center"><strong>${number(value)}</strong><small>records</small></div></div><div class="legend">${legend}</div></div></article>`;
    }).join(''):'<div class="empty">No matching projects.</div>';
  }
  function statusClass(s){if(s==='Replied With Delay')return 'late';if(s==='NOT ANSWERED'||s==='Not Replied Yet And Overdue')return 'open';if(s==='Replied Without Delay')return '';return 'unknown';}
  function ordered(){return scopedRows().slice().sort((a,b)=>{let x=a[sortBy]||'',y=b[sortBy]||'';return (descending?-1:1)*String(x).localeCompare(String(y),'en',{numeric:true});});}
  function drawTable() {
    const rows=ordered();const pages=Math.max(1,Math.ceil(rows.length/PAGE_SIZE));page=Math.max(1,Math.min(page,pages)); const start=(page-1)*PAGE_SIZE;
    elem('rows').innerHTML=rows.length?rows.slice(start,start+PAGE_SIZE).map(row=>`<tr><td><span class="pill ${escapeText(row.type.toLowerCase())}">${escapeText(row.type)}</span></td><td><span class="mono">${escapeText(row.number)}</span><span style="font-size:9px;color:#9aa8b7"> · R${escapeText(row.rev)}</span></td><td class="subject clip" title="${escapeText(row.subject)}">${escapeText(row.subject)}</td><td><div class="project-text clip" title="${escapeText(row.project)}">${escapeText(row.project)}</div></td><td><div class="discipline-text clip" title="${escapeText(row.discipline)}">${escapeText(row.discipline)}</div></td><td class="route">${escapeText(row.from)}</td><td class="route">${escapeText(row.to)}</td><td><span class="status-pill ${statusClass(row.status)}">${escapeText(row.status)}</span></td><td class="date">${escapeText(row.issued)}</td></tr>`).join(''):'<tr><td colspan="9"><div class="empty">No matching records.</div></td></tr>';
    elem('rowCount').textContent=`${number(rows.length)} records`;
    elem('rangeInfo').textContent=rows.length?`${number(start+1)}–${number(Math.min(start+PAGE_SIZE,rows.length))} / ${number(rows.length)} records`:'0 records';
    elem('pageInfo').textContent=`${page} / ${pages}`;elem('prev').disabled=page<=1;elem('next').disabled=page>=pages;
    elem('prev').style.opacity=page<=1?'.4':'1';elem('next').style.opacity=page>=pages?'.4':'1';
  }
  // KPI drill-down stays in the same browser tab and preserves dashboard state.
  let detailData=[], detailPage=1;
  function renderDetail(){
    const pages=Math.max(1,Math.ceil(detailData.length/PAGE_SIZE));
    detailPage=Math.max(1,Math.min(detailPage,pages));
    const start=(detailPage-1)*PAGE_SIZE;
    elem('detailRows').innerHTML=detailData.slice(start,start+PAGE_SIZE).map(row=>`<tr><td>${escapeText(row.type)}</td><td class="mono">${escapeText(row.number)}</td><td>${escapeText(row.subject)}</td><td>${escapeText(row.project)}</td><td>${escapeText(row.discipline)}</td><td>${escapeText(row.from)}</td><td>${escapeText(row.to)}</td><td>${escapeText(row.status)}</td><td>${escapeText(row.issued)}</td></tr>`).join('') || '<tr><td colspan="9">No matching records.</td></tr>';
    elem('detailCount').textContent=number(detailData.length)+' records';
    elem('detailRange').textContent=detailData.length?`${number(start+1)}–${number(Math.min(start+PAGE_SIZE,detailData.length))} / ${number(detailData.length)}`:'0 records';
    elem('detailPage').textContent=`${detailPage} / ${pages}`;
    elem('detailPrev').disabled=detailPage===1;
    elem('detailNext').disabled=detailPage===pages;
  }
  function showHome(){elem('kpiDetail').style.display='none';elem('homeView').style.display='';window.scrollTo(0,0);}
  document.querySelectorAll('.kpi-grid .kpi').forEach((card,index)=>{
    card.setAttribute('role','button');card.setAttribute('tabindex','0');
    card.setAttribute('aria-label','View '+['all','STQ','TQ'][index]+' records');
    const open=()=>{
      const scope=elem('kpiScope').value;
      detailData=scopedRows().filter(row=>(true)&&(index===0||row.type===(index===1?'STQ':'TQ')));
      detailPage=1;elem('detailTitle').textContent=['Total Records','STQ Records','TQ Records'][index]+' · '+(scope==='ret'?'RET Only':'All Log Records');
      elem('homeView').style.display='none';elem('kpiDetail').style.display='block';renderDetail();window.scrollTo(0,0);
    };
    card.addEventListener('click',open);
    card.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();open();}});
  });
  elem('backHome').addEventListener('click',showHome);
  elem('detailPrev').addEventListener('click',()=>{detailPage--;renderDetail();});
  elem('detailNext').addEventListener('click',()=>{detailPage++;renderDetail();});
  elem('kpiScope').addEventListener('change',update);
  elem('search').addEventListener('input',update);
  elem('reset').addEventListener('click',()=>{keys.forEach(k=>elem(k).value='');elem('search').value='';update();});
  elem('prev').addEventListener('click',()=>{page--;drawTable();});
  elem('next').addEventListener('click',()=>{page++;drawTable();});
  document.querySelectorAll('th[data-sort]').forEach(th=>th.addEventListener('click',()=>{const next=th.dataset.sort;if(sortBy===next)descending=!descending;else{sortBy=next;descending=false;}page=1;drawTable();}));
  // Small standalone XLSX exporter: no CDN, Excel installation or Python packages required.
  function zipFiles(files) {
    const encoder=new TextEncoder(), chunks=[], directory=[];
    let offset=0;
    const crcTable=new Uint32Array(256);
    for(let n=0;n<256;n++){let c=n;for(let j=0;j<8;j++)c=(c&1)?(0xedb88320^(c>>>1)):(c>>>1);crcTable[n]=c>>>0;}
    const crc32=data=>{let c=0xffffffff;for(const b of data)c=crcTable[(c^b)&255]^(c>>>8);return (c^0xffffffff)>>>0;};
    const pack=(size,fill)=>{const buf=new ArrayBuffer(size),v=new DataView(buf);fill(v);return new Uint8Array(buf);};
    for(const [name,text] of files){
      const fname=encoder.encode(name), data=encoder.encode(text), crc=crc32(data);
      const local=pack(30,v=>{v.setUint32(0,0x04034b50,true);v.setUint16(4,20,true);v.setUint16(6,0x0800,true);v.setUint16(8,0,true);v.setUint32(14,crc,true);v.setUint32(18,data.length,true);v.setUint32(22,data.length,true);v.setUint16(26,fname.length,true);});
      chunks.push(local,fname,data);
      const central=pack(46,v=>{v.setUint32(0,0x02014b50,true);v.setUint16(4,20,true);v.setUint16(6,20,true);v.setUint16(8,0x0800,true);v.setUint32(16,crc,true);v.setUint32(20,data.length,true);v.setUint32(24,data.length,true);v.setUint16(28,fname.length,true);v.setUint32(42,offset,true);});
      directory.push(central,fname);offset+=local.length+fname.length+data.length;
    }
    const centralSize=directory.reduce((n,x)=>n+x.length,0);
    const end=pack(22,v=>{v.setUint32(0,0x06054b50,true);v.setUint16(8,files.length,true);v.setUint16(10,files.length,true);v.setUint32(12,centralSize,true);v.setUint32(16,offset,true);});
    return new Blob([...chunks,...directory,end],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  }
  function exportXlsx(){
    const cols=['type','number','rev','subject','project','discipline','from','to','status','issued','replied','due','pending'];
    const headers=['Type','Document No','Rev','Subject','Project','Discipline','FROM','TO','Status','Issued Date','Reply Date','Reply Required Date','Pending Day'];
    const xmlEscape=v=>String(v??'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&apos;');
    const colName=n=>{let t='';while(n){n--;t=String.fromCharCode(65+n%26)+t;n=Math.floor(n/26);}return t;};
    const all=[headers,...ordered().map(r=>cols.map(c=>r[c]??''))];
    const rowXml=all.map((row,i)=>'<row r="'+(i+1)+'">'+row.map((value,j)=>{
      const address=colName(j+1)+(i+1), text=String(value??'');
      // Keep document identifiers and dates as literal text, preserving leading zeros.
      return '<c r="'+address+'" t="inlineStr"'+(i===0?' s="1"':'')+'><is><t xml:space="preserve">'+xmlEscape(text)+'</t></is></c>';
    }).join('')+'</row>').join('');
    const sheet='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>'+[15,29,10,54,23,28,18,18,30,18,18,22,15].map((w,i)=>'<col min="'+(i+1)+'" max="'+(i+1)+'" width="'+w+'" customWidth="1"/>').join('')+'</cols><sheetData>'+rowXml+'</sheetData><autoFilter ref="A1:M'+all.length+'"/></worksheet>';
    const files=[
      ['[Content_Types].xml','<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'],
      ['_rels/.rels','<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
      ['xl/workbook.xml','<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Filtered Register" sheetId="1" r:id="rId1"/></sheets></workbook>'],
      ['xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
      ['xl/styles.xml','<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF173B64"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs></styleSheet>'],
      ['xl/worksheets/sheet1.xml',sheet]
    ];
    const blob=zipFiles(files),url=URL.createObjectURL(blob),a=document.createElement('a');
    a.href=url;a.download='STQ_TQ_Filtered_Register.xlsx';document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1000);
  }
  elem('export').addEventListener('click',exportXlsx);

  update();
  // Exported for local QA and programmatic embedding, not required for use.
  window.STQ_TQ_DASHBOARD={source, getFiltered:()=>filtered, update};
})();
</script>
</body>
</html>
'''


_cache = {'html': b'', 'fingerprint': None}

def build_dashboard():
    if not SOURCE.is_file():
        raise FileNotFoundError(f"Excel file not found: {SOURCE}")
    data = records_from_excel(SOURCE)
    html = HTML_TEMPLATE.replace('__DATA__', json.dumps(data, ensure_ascii=False, separators=(',', ':')).replace('<', '\\u003c'))
    _cache['html'] = html.encode('utf-8')
    counts = Counter(row['type'] for row in data)
    print(f"Dashboard refreshed in memory: STQ={counts['STQ']} TQ={counts['TQ']} total={len(data)}", flush=True)


def fingerprint(path):
    try:
        st=path.stat()
        return (st.st_mtime_ns,st.st_size)
    except OSError:
        return None


class DashboardHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        if self.path.split('?')[0] not in ('/', '/dashboard'):
            self.send_error(404)
            return
        data=_cache['html']
        self.send_response(200)
        self.send_header('Content-Type','text/html; charset=utf-8')
        self.send_header('Content-Length',str(len(data)))
        self.send_header('Cache-Control','no-store, no-cache, must-revalidate')
        self.end_headers()
        self.wfile.write(data)
    def log_message(self, fmt, *args):
        pass


def monitor():
    previous=(fingerprint(SOURCE),fingerprint(Path(__file__).resolve()))
    while True:
        time.sleep(2)
        current=(fingerprint(SOURCE),fingerprint(Path(__file__).resolve()))
        if current == previous:
            continue
        try:
            if current[1] != previous[1]:
                print('Python changed: restarting.', flush=True)
                os.execv(sys.executable,[sys.executable,str(Path(__file__).resolve()),*sys.argv[1:]])
            build_dashboard()
            previous=current
        except Exception as error:
            print(f'Waiting for Excel: {error}', flush=True)


def main():
    build_dashboard()
    server=ThreadingHTTPServer(('127.0.0.1',0),DashboardHandler)
    url=f'http://127.0.0.1:{server.server_port}/'
    threading.Thread(target=monitor,daemon=True).start()
    print(f'Dashboard: {url} (no HTML file is created)',flush=True)
    # Explorer resolves URLs via Windows default browser; it cannot render dashboards itself.
    if '--open' in sys.argv:
        if sys.platform=='win32':
            os.startfile(url)
        else:
            webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__=='__main__':
    main()
